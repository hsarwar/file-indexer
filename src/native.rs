//! Optional C ABI bridge to the user's FFmpeg libraries (native/preview.c).
//! Only loaded for video selections and only from an explicit absolute path.
use super::{Frame, ensure_preview_active};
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
    // SAFETY: these are user-configured native libraries, never paths from media.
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
        Ok(Library::new(path)?)
    }
}

impl Api {
    fn load(path: &Path) -> Result<Self> {
        #[cfg(windows)]
        let deps = if let Some(dir) = env::var_os("FILE_INDEXER_AV_DIR") {
            let dir = PathBuf::from(dir);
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

fn api() -> Option<&'static Api> {
    static API: OnceLock<Option<Api>> = OnceLock::new();
    API.get_or_init(|| {
        let path = PathBuf::from(env::var_os("FILE_INDEXER_PREVIEW_LIB")?);
        Api::load(&path)
            .map_err(|e| eprintln!("Optional video backend unavailable: {e}"))
            .ok()
    })
    .as_ref()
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
