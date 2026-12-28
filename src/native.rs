//! Optional C ABI bridge to the user's FFmpeg libraries (native/preview.c).
//! Only loaded for video selections and only from package or explicitly configured absolute paths.
use super::{Frame, ensure_preview_active};
use crate::diagnostics::{self, debug_log};
use anyhow::{Context, Result, ensure};
use image::codecs::jpeg::JpegEncoder;
use libloading::Library;
use std::{
    env,
    ffi::{CString, c_char, c_int, c_void},
    path::{Path, PathBuf},
    ptr::NonNull,
    sync::{
        OnceLock,
        atomic::{AtomicBool, Ordering},
    },
};

type Interrupted = extern "C" fn(*const c_void) -> c_int;
type Open =
    unsafe extern "C" fn(*const c_char, Interrupted, *const c_void, *mut f64) -> *mut c_void;
type Read =
    unsafe extern "C" fn(*mut c_void, f64, f64, *mut u8, usize, *mut c_int, *mut c_int) -> c_int;
type Close = unsafe extern "C" fn(*mut c_void);

struct Api {
    open: Open,
    read: Read,
    close: Close,
    _bridge: Library,
    _deps: Vec<Library>,
}

fn load(path: &Path) -> Result<Library> {
    ensure!(path.is_absolute(), "Use an absolute library path");
    // SAFETY: these are package or user-configured native libraries, never paths from media.
    #[cfg(windows)]
    unsafe {
        use libloading::os::windows::{
            LOAD_LIBRARY_SEARCH_DLL_LOAD_DIR, LOAD_LIBRARY_SEARCH_SYSTEM32, Library as WinLib,
        };
        Ok(WinLib::load_with_flags(
            path,
            LOAD_LIBRARY_SEARCH_DLL_LOAD_DIR | LOAD_LIBRARY_SEARCH_SYSTEM32,
        )?
        .into())
    }
    #[cfg(not(windows))]
    unsafe {
        use libloading::os::unix::{Library as UnixLib, RTLD_LOCAL, RTLD_NOW};
        // Resolve dependencies now so an incompatible bridge can be skipped.
        Ok(UnixLib::open(Some(path), RTLD_LOCAL | RTLD_NOW)?.into())
    }
}

impl Api {
    fn load(path: &Path, _dir: Option<&Path>) -> Result<Self> {
        #[cfg(windows)]
        let deps = if let Some(dir) = _dir {
            vec![
                load(&dir.join("avformat-62.dll"))?,
                load(&dir.join("swscale-9.dll"))?,
            ]
        } else {
            Vec::new()
        };
        #[cfg(not(windows))]
        let deps = Vec::new();
        let bridge = load(path)?;
        // SAFETY: versioned exports match native/preview.c. The libraries are
        // retained for the entire lifetime of these function pointers.
        unsafe {
            let compatible = bridge.get::<unsafe extern "C" fn() -> c_int>(b"fi_compatible_v1")?;
            ensure!(compatible() == 1, "Incompatible FFmpeg library versions");
            // Set logging once before publishing the API to other workers.
            let set_debug = bridge.get::<unsafe extern "C" fn(c_int)>(b"fi_set_debug_v1")?;
            set_debug(i32::from(diagnostics::enabled()));
            Ok(Self {
                open: *bridge.get(b"fi_open_v1")?,
                read: *bridge.get(b"fi_read_v1")?,
                close: *bridge.get(b"fi_close_v1")?,
                _bridge: bridge,
                _deps: deps,
            })
        }
    }
}

// Only probe package paths and known installation directories. Never search
// the current directory, PATH, or a selected video's parent for native code.
#[cfg(windows)]
fn windows_dirs(app: &Path, programs: Option<&Path>) -> Vec<PathBuf> {
    let mut dirs = vec![app.to_owned(), app.join("tools/ffmpeg"), app.join("ffmpeg")];
    if let Some(programs) = programs.filter(|p| p.is_absolute()) {
        dirs.push(programs.join("FFmpeg/bin"));
        let blender = programs.join("Blender Foundation");
        if let Ok(entries) = blender.read_dir() {
            let mut installed: Vec<_> = entries
                .flatten()
                .filter(|entry| entry.file_name().to_string_lossy().starts_with("Blender "))
                .map(|entry| entry.path().join("blender.shared"))
                .collect();
            installed.sort();
            dirs.extend(installed.into_iter().rev());
        }
    }
    dirs
}

#[cfg(windows)]
fn candidates(custom: Option<PathBuf>) -> Vec<(PathBuf, Option<PathBuf>)> {
    let Some(bridge) = custom.or_else(|| {
        Some(
            env::current_exe()
                .ok()?
                .with_file_name("file-indexer-av.dll"),
        )
    }) else {
        return Vec::new();
    };
    if !bridge.is_absolute() || !bridge.is_file() {
        return Vec::new();
    }
    let Some(app) = bridge.parent() else {
        return Vec::new();
    };
    let dirs = if let Some(dir) = env::var_os("FILE_INDEXER_AV_DIR") {
        vec![PathBuf::from(dir)]
    } else {
        let programs = env::var_os("ProgramFiles").map(PathBuf::from);
        windows_dirs(app, programs.as_deref())
    };
    dirs.into_iter()
        .filter(|dir| {
            dir.is_absolute()
                && [
                    "avformat-62.dll",
                    "avcodec-62.dll",
                    "avutil-60.dll",
                    "swscale-9.dll",
                ]
                .iter()
                .all(|file| dir.join(file).is_file())
        })
        .map(|dir| (bridge.clone(), Some(dir)))
        .collect()
}

#[cfg(not(windows))]
fn candidates(custom: Option<PathBuf>) -> Vec<(PathBuf, Option<PathBuf>)> {
    if let Some(path) = custom {
        return vec![(path, None)];
    }
    #[cfg(target_os = "linux")]
    return [62, 61, 60, 58]
        .into_iter()
        .map(|major| {
            (
                PathBuf::from(format!("/usr/lib/file-indexer/preview-{major}.so")),
                None,
            )
        })
        .collect();
    #[cfg(not(target_os = "linux"))]
    Vec::new()
}

fn discover() -> Option<Api> {
    let custom = env::var_os("FILE_INDEXER_PREVIEW_LIB").map(PathBuf::from);
    if custom.as_deref() == Some(Path::new("off")) {
        debug_log!("native previews disabled, using CLI");
        return None;
    }
    for (bridge, dir) in candidates(custom) {
        match Api::load(&bridge, dir.as_deref()) {
            Ok(api) => {
                debug_log!(
                    "native FFmpeg bridge loaded: {}, libraries: {}",
                    bridge.display(),
                    dir.as_deref().unwrap_or(Path::new("system")).display()
                );
                return Some(api);
            }
            Err(err) => debug_log!("Skipping {}: {err}", bridge.display()),
        }
    }
    debug_log!("no compatible native bridge found, using CLI if available");
    None
}

fn api() -> Option<&'static Api> {
    static API: OnceLock<Option<Api>> = OnceLock::new();
    API.get_or_init(discover).as_ref()
}

#[cfg(test)]
mod tests {
    use super::*;
    #[test]
    fn reject_relative_bridge() {
        assert!(load(Path::new("untrusted-library")).is_err());
    }
    #[cfg(windows)]
    #[test]
    fn package_directories_are_first() {
        let app = Path::new(r"C:\Apps\File Indexer");
        let dirs = windows_dirs(app, Some(Path::new("relative")));
        assert_eq!(
            dirs,
            vec![app.to_owned(), app.join("tools/ffmpeg"), app.join("ffmpeg")]
        );
        assert!(candidates(Some(PathBuf::from("relative.dll"))).is_empty());
    }
    #[cfg(target_os = "linux")]
    #[test]
    fn linux_uses_versioned_package_bridges() {
        let paths = candidates(None);
        assert_eq!(
            paths.first().unwrap().0,
            Path::new("/usr/lib/file-indexer/preview-62.so")
        );
        assert_eq!(
            paths.last().unwrap().0,
            Path::new("/usr/lib/file-indexer/preview-58.so")
        );
        assert!(
            paths
                .iter()
                .all(|(path, dir)| path.is_absolute() && dir.is_none())
        );
    }
}

pub(super) fn enabled() -> bool {
    api().is_some()
}

extern "C" fn interrupted(token: *const c_void) -> c_int {
    // SAFETY: the reference is held by Session through fi_close_v1.
    i32::from(unsafe { &*token.cast::<AtomicBool>() }.load(Ordering::Relaxed))
}

pub(super) struct Session<'a> {
    api: &'static Api,
    handle: NonNull<c_void>,
    cancel: &'a AtomicBool,
    pub(super) duration: f64,
}

impl<'a> Session<'a> {
    pub(super) fn open(path: &str, cancel: &'a AtomicBool) -> Result<Self> {
        ensure_preview_active(cancel)?;
        let api = api().context("Native backend disabled")?;
        let path = CString::new(path)?;
        let mut duration = 0.;
        // SAFETY: the bridge opens the path synchronously, retains only the
        // cancellation token, and returns either NULL or an owned session.
        let ptr = unsafe {
            (api.open)(
                path.as_ptr(),
                interrupted,
                std::ptr::from_ref(cancel).cast(),
                &mut duration,
            )
        };
        let handle = NonNull::new(ptr).context("Unsupported video or decoder")?;
        debug_log!("native video session opened, duration={duration:.3}s");
        Ok(Self {
            api,
            handle,
            cancel,
            duration,
        })
    }

    pub(super) fn read(&mut self, seconds: f64, tolerance: f64) -> Result<Frame> {
        ensure_preview_active(self.cancel)?;
        let mut rgb = vec![0u8; 440 * 440 * 3 + 64];
        let (mut width, mut height) = (0, 0);
        // SAFETY: the session is exclusive, and the bridge receives the full
        // writable buffer size, including padding for the scaler.
        let ok = unsafe {
            (self.api.read)(
                self.handle.as_ptr(),
                seconds,
                tolerance,
                rgb.as_mut_ptr(),
                rgb.len(),
                &mut width,
                &mut height,
            )
        };
        ensure_preview_active(self.cancel)?;
        ensure!(
            ok == 1 && (1..=440).contains(&width) && (1..=440).contains(&height),
            "Could not decode frame"
        );
        let mut bytes = Vec::new();
        JpegEncoder::new_with_quality(&mut bytes, 86).encode(
            &rgb[..(width * height * 3) as usize],
            width as u32,
            height as u32,
            image::ExtendedColorType::Rgb8,
        )?;
        Frame::decode(bytes)
    }
}

impl Drop for Session<'_> {
    fn drop(&mut self) {
        // SAFETY: exactly one owner, and no pending calls after read returns.
        unsafe { (self.api.close)(self.handle.as_ptr()) }
    }
}
