//! Optional, demand-driven video work. No dependency from scanning or search.
#[path = "native.rs"]
mod native;
use super::{CardPreviewPixels, ensure_preview_active, preview_cache_root};
use crate::diagnostics::{self, debug_log};
use anyhow::{Context, Result, bail, ensure};
use serde::{Deserialize, Serialize};
#[cfg(windows)]
use std::os::windows::process::CommandExt;
use std::{
    env, fs,
    hash::{DefaultHasher, Hash, Hasher},
    io::Read,
    path::{Path, PathBuf},
    process::{Command, Stdio},
    sync::{
        OnceLock,
        atomic::{AtomicBool, AtomicU64, Ordering},
    },
    thread,
    time::{Duration, Instant},
};

struct Tool {
    name: &'static str,
    path: OnceLock<Option<PathBuf>>,
    unavailable: AtomicBool,
}
static PROBE: Tool = Tool::new("ffprobe");
static FFMPEG: Tool = Tool::new("ffmpeg");

impl Tool {
    const fn new(name: &'static str) -> Self {
        Self {
            name,
            path: OnceLock::new(),
            unavailable: AtomicBool::new(false),
        }
    }
    fn find(&self) -> Option<&Path> {
        if self.unavailable.load(Ordering::Relaxed) {
            return None;
        }
        self.path
            .get_or_init(|| {
                #[cfg(windows)]
                if let Some(path) = super::media_tool_candidates(self.name)
                    .into_iter()
                    .find(|p| p.is_file())
                {
                    return Some(path);
                }
                let name = format!("{}{}", self.name, env::consts::EXE_SUFFIX);
                env::split_paths(&env::var_os("PATH")?)
                    .filter(|p| p.is_absolute())
                    .map(|dir| dir.join(&name))
                    .find(|path| path.is_file())
            })
            .as_deref()
    }

    fn run(&self, args: &[&str], cancel: &AtomicBool) -> Result<Vec<u8>> {
        ensure_preview_active(cancel)?;
        let path = self
            .find()
            .with_context(|| format!("{} is unavailable", self.name))?;
        let mut cmd = Command::new(path);
        #[cfg(windows)]
        cmd.creation_flags(crate::CREATE_NO_WINDOW);
        debug_log!("{} process starting", self.name);
        let mut child = cmd
            .args(args)
            .stdin(Stdio::null())
            .stderr(diagnostics::child_stderr())
            .stdout(Stdio::piped())
            .spawn()
            .inspect_err(|err| {
                if matches!(
                    err.kind(),
                    std::io::ErrorKind::NotFound | std::io::ErrorKind::PermissionDenied
                ) {
                    self.unavailable.store(true, Ordering::Relaxed);
                }
            })?;
        // Drain the pipe concurrently so large images cannot block the child.
        let stdout = child.stdout.take().unwrap();
        let reader = thread::spawn(move || {
            let mut buf = Vec::new();
            stdout.take(4 * 1024 * 1024).read_to_end(&mut buf)?;
            Ok::<_, std::io::Error>(buf)
        });
        let start = Instant::now();
        let result = (|| -> Result<()> {
            loop {
                ensure_preview_active(cancel)?;
                if start.elapsed() >= Duration::from_secs(6) {
                    return Err(std::io::Error::new(
                        std::io::ErrorKind::TimedOut,
                        format!("{} timed out", self.name),
                    )
                    .into());
                }
                if let Some(status) = child.try_wait()? {
                    ensure!(status.success(), "{} could not read this video", self.name);
                    return Ok(());
                }
                thread::sleep(Duration::from_millis(8));
            }
        })();
        debug_log!(
            "{} finished in {}ms, result={result:?}",
            self.name,
            start.elapsed().as_millis()
        );
        if result.is_err() {
            let _ = child.kill();
            let _ = child.wait();
        }
        let output = reader
            .join()
            .map_err(|_| anyhow::anyhow!("Media reader stopped"))?;
        result?;
        Ok(output?)
    }
}

#[derive(Default, Serialize, Deserialize)]
struct Info {
    duration: Option<f64>,
    cover: Option<u64>,
}

fn parse_probe(bytes: &[u8]) -> Result<Info> {
    let root: serde_json::Value = serde_json::from_slice(bytes)?;
    let mut info = Info::default();
    let duration = |v: &serde_json::Value| {
        v["duration"]
            .as_str()?
            .parse::<f64>()
            .ok()
            .filter(|v| v.is_finite() && *v > 0.)
    };
    for stream in root["streams"]
        .as_array()
        .context("Missing video metadata")?
    {
        if stream["disposition"]["attached_pic"] == 1 {
            info.cover = info.cover.or_else(|| stream["index"].as_u64());
        } else if info.duration.is_none() {
            info.duration = duration(stream);
        }
    }
    info.duration = info.duration.or_else(|| duration(&root["format"]));
    Ok(info)
}

struct Video<'a> {
    path: &'a str,
    cancel: &'a AtomicBool,
    dir: PathBuf,
    info: Info,
    native_cache: bool,
}
static NEXT: AtomicU64 = AtomicU64::new(0);

impl<'a> Video<'a> {
    fn prepare(path: &'a str, cancel: &'a AtomicBool) -> Result<Self> {
        ensure_preview_active(cancel)?;
        let meta = fs::metadata(path)?;
        let mut hash = DefaultHasher::new();
        (path, meta.len(), meta.modified().ok()).hash(&mut hash);
        let dir = preview_cache_root().join(format!("v8_{:016x}", hash.finish()));
        Ok(Self {
            path,
            cancel,
            dir,
            info: Info::default(),
            native_cache: false,
        })
    }

    fn for_panel(mut self, ready: Instant) -> Result<(Self, Option<native::Session<'a>>)> {
        if !self.dir.exists() {
            wait_for_selection(ready, self.cancel)?;
        }
        if native::enabled() {
            let dir = self.dir.join("native-v1");
            // Read completed frames immediately. A partial cache can also
            // supply the first frames before we open a decoder for the rest.
            if let Some(duration) = fs::read_to_string(dir.join("duration"))
                .ok()
                .and_then(|s| s.parse::<f64>().ok())
                .filter(|d| d.is_finite() && *d > 0.)
            {
                self.dir = dir;
                self.native_cache = true;
                self.info.duration = Some(duration);
                return Ok((self, None));
            }
            wait_for_selection(ready, self.cancel)?;
            if let Ok(session) = native::Session::open(self.path, self.cancel) {
                self.dir = dir;
                self.native_cache = true;
                self.info.duration = Some(session.duration);
                self.store("duration", session.duration.to_string().as_bytes());
                return Ok((self, Some(session)));
            }
            debug_log!("native session unavailable, trying CLI");
            ensure_preview_active(self.cancel)?;
        }
        Ok((self.load_info(ready)?, None))
    }

    fn open(path: &'a str, cancel: &'a AtomicBool) -> Result<Self> {
        Self::prepare(path, cancel)?.load_info(Instant::now())
    }

    fn load_info(self, ready: Instant) -> Result<Self> {
        let mut v = self;
        let path = v.path;
        let cancel = v.cancel;
        let file = v.dir.join("info.json");
        if let Some(info) = fs::read(file)
            .ok()
            .and_then(|bytes| serde_json::from_slice(&bytes).ok())
        {
            debug_log!("metadata disk cache hit");
            v.info = info;
        } else {
            wait_for_selection(ready, cancel)?;
            if let Ok(info) = PROBE
                .run(
                    &[
                        "-v",
                        "error",
                        "-select_streams",
                        "v",
                        "-show_entries",
                        "stream=index,duration:stream_disposition=attached_pic:format=duration",
                        "-of",
                        "json",
                        "-i",
                        path,
                    ],
                    cancel,
                )
                .and_then(|raw| parse_probe(&raw))
            {
                if let Ok(bytes) = serde_json::to_vec(&info) {
                    v.store("info.json", &bytes);
                }
                v.info = info;
            }
        }
        ensure_preview_active(cancel)?;
        #[cfg(windows)]
        if v.info.duration.is_none() {
            wait_for_selection(ready, cancel)?;
            v.info.duration = super::load_media_duration_seconds(path)
                .filter(|n| *n > 0)
                .map(|d| d as f64);
        }
        Ok(v)
    }

    // A cancelled job may leave finished frames for reuse, never a partial file.
    fn store(&self, name: &str, bytes: &[u8]) {
        if self.cancel.load(Ordering::Relaxed) || fs::create_dir_all(&self.dir).is_err() {
            return;
        }
        let tmp = self.dir.join(format!(
            "{}.{}.tmp",
            std::process::id(),
            NEXT.fetch_add(1, Ordering::Relaxed)
        ));
        if fs::write(&tmp, bytes).is_err()
            || self.cancel.load(Ordering::Relaxed)
            || fs::rename(&tmp, self.dir.join(name)).is_err()
        {
            let _ = fs::remove_file(tmp);
        }
    }

    fn extract(&self, target: Target) -> Result<Frame> {
        let mut args = vec!["-nostdin", "-v", "error", "-threads", "1"];
        let time;
        let stream;
        match target {
            Target::Art(index) => stream = format!("0:{index}"),
            Target::Time(seconds, fast) => {
                time = format!("{seconds:.6}");
                args.extend(["-ss", &time]);
                if fast {
                    args.push("-noaccurate_seek");
                }
                stream = "0:V:0".to_owned();
            }
        }
        args.extend(["-i", self.path, "-map", &stream]);
        args.extend_from_slice(JPEG_ARGS);
        args.extend(["-f", "image2pipe", "pipe:1"]);
        Frame::decode(FFMPEG.run(&args, self.cancel)?)
    }

    fn cached(&self, name: &str) -> Option<Frame> {
        let file = self.dir.join(name);
        let frame = fs::metadata(&file)
            .ok()
            .filter(|meta| meta.len() <= 4 * 1024 * 1024)
            .and_then(|_| fs::read(file).ok())
            .and_then(|data| Frame::decode(data).ok());
        debug_log!(
            "preview disk cache {} {name}",
            if frame.is_some() { "hit" } else { "miss" }
        );
        frame
    }

    fn art(&self) -> Option<Frame> {
        let index = self.info.cover?;
        if let Some(frame) = self.cached("cover.jpg") {
            return Some(frame);
        }
        let frame = self.extract(Target::Art(index)).ok()?;
        if frame.quality == 0 {
            return None;
        }
        self.store("cover.jpg", &frame.bytes);
        Some(frame)
    }

    fn frame(&self, slot: Slot, previous: Option<u64>) -> Result<Frame> {
        ensure_preview_active(self.cancel)?;
        let name = slot.name();
        if let Some(frame) = self.cached(&name) {
            return Ok(frame);
        }
        self.resolve(slot, previous, None, None)
    }

    fn resolve(
        &self,
        slot: Slot,
        previous: Option<u64>,
        mut candidate: Option<Frame>,
        mut session: Option<&mut native::Session<'_>>,
    ) -> Result<Frame> {
        let name = slot.name();
        ensure!(
            session.is_some() || FFMPEG.find().is_some(),
            "Install FFmpeg for video previews"
        );
        let mut best = None;
        // A coarse input seek avoids decoding the whole GOP. Use an accurate
        // seek on short sections and retry a repeated keyframe within its section.
        let fast = slot.fast();
        // Bound retries even for long black introductions. The second
        // seek is accurate and stays inside this section.
        let retry = if slot.width > 0. {
            slot.center + slot.width * 0.31
        } else {
            0.
        };
        let mut attempts = vec![(slot.center, fast), (retry, false)];
        if slot.width > 0. && slot.width < 1. {
            attempts.push(((slot.center - slot.width * 0.5).max(0.), false));
        }
        if slot.width == 0. {
            attempts.push((10., false));
        }
        for (time, quick) in attempts {
            ensure_preview_active(self.cancel)?;
            let frame = match candidate.take().map(Ok).unwrap_or_else(|| {
                if let Some(decoder) = session.as_deref_mut() {
                    if let Ok(frame) =
                        decoder.read(time, if quick { slot.width * 0.5 } else { 0.0 })
                    {
                        return Ok(frame);
                    }
                    debug_log!("native frame unavailable, trying CLI");
                    ensure_preview_active(self.cancel)?;
                }
                self.extract(Target::Time(time, quick))
            }) {
                Ok(f) => f,
                Err(e) if e.downcast_ref::<std::io::Error>().is_some() => {
                    return Err(e);
                }
                Err(_) => continue,
            };
            let score = frame.quality;
            if quick && previous == Some(frame.id) {
                continue;
            }
            if best.as_ref().is_none_or(|f: &Frame| score > f.quality) {
                best = Some(frame);
            }
            if score == 2 {
                break;
            }
        }
        ensure_preview_active(self.cancel)?;
        let frame = best.context("No readable video frame")?;
        self.store(&name, &frame.bytes);
        Ok(frame)
    }
}

// A single FFmpeg process can seek several inputs independently. Each output
// is published by rename, so consumers never see a partially written JPEG.
const BATCH_SIZE: usize = 10;

struct Batch {
    dir: PathBuf,
    child: Option<std::process::Child>,
    started: Instant,
}

impl Batch {
    fn start(video: &Video<'_>, missing: &[(usize, Slot)]) -> Result<Self> {
        ensure_preview_active(video.cancel)?;
        let exe = FFMPEG.find().context("FFmpeg unavailable")?;
        let dir = video.dir.join(format!(
            "job-{}-{}",
            std::process::id(),
            NEXT.fetch_add(1, Ordering::Relaxed)
        ));
        fs::create_dir_all(&video.dir)?;
        fs::create_dir(&dir)?;
        let mut job = Self {
            dir,
            child: None,
            started: Instant::now(),
        };
        let mut cmd = Command::new(exe);
        #[cfg(windows)]
        cmd.creation_flags(crate::CREATE_NO_WINDOW);
        cmd.args(["-nostdin", "-v", "error", "-filter_threads", "1"]);
        for (_, slot) in missing {
            cmd.args(["-threads", "1", "-ss", &format!("{:.6}", slot.center)]);
            if slot.fast() {
                cmd.arg("-noaccurate_seek");
            }
            cmd.args(["-i", video.path]);
        }
        for (stream, (index, _)) in missing.iter().enumerate() {
            cmd.args(["-map", &format!("{stream}:V:0")])
                .args(JPEG_ARGS)
                .args(["-f", "image2", "-update", "1", "-atomic_writing", "1"])
                .arg(job.dir.join(format!("{index}.jpg")));
        }
        debug_log!("ffmpeg batch starting, frames={}", missing.len());
        job.child = Some(
            cmd.stdin(Stdio::null())
                .stderr(diagnostics::child_stderr())
                .stdout(Stdio::null())
                .spawn()?,
        );
        Ok(job)
    }

    fn take(&mut self, index: usize, cancel: &AtomicBool) -> Result<Option<Frame>> {
        let file = self.dir.join(format!("{index}.jpg"));
        while let Some(child) = self.child.as_mut() {
            ensure_preview_active(cancel)?;
            if let Some(status) = child.try_wait()? {
                debug_log!(
                    "ffmpeg batch finished in {}ms, {status}",
                    self.started.elapsed().as_millis()
                );
                self.child = None;
                break;
            }
            if file.is_file() {
                break;
            }
            ensure!(
                self.started.elapsed() < Duration::from_secs(20),
                "Video preview timed out"
            );
            thread::sleep(Duration::from_millis(8));
        }
        // Missing or corrupt output can still use the single-frame fallback.
        Ok(fs::read(file)
            .ok()
            .and_then(|bytes| Frame::decode(bytes).ok()))
    }
}

impl Drop for Batch {
    fn drop(&mut self) {
        if let Some(mut child) = self.child.take() {
            let _ = child.kill();
            let _ = child.wait();
        }
        let _ = fs::remove_dir_all(&self.dir);
    }
}

const JPEG_ARGS: &[&str] = &[
    "-an",
    "-sn",
    "-dn",
    "-frames:v",
    "1",
    "-vf",
    "scale=440:440:force_original_aspect_ratio=decrease",
    "-threads",
    "1",
    "-q:v",
    "4",
    "-c:v",
    "mjpeg",
];

impl Slot {
    fn name(self) -> String {
        format!("frame_{:.6}_{:.6}.jpg", self.center, self.width)
    }
    fn fast(self) -> bool {
        self.width >= 8.
    }
}

enum Target {
    Art(u64),
    Time(f64, bool),
}

struct Frame {
    bytes: Vec<u8>,
    pixels: CardPreviewPixels,
    quality: u8,
    id: u64,
}
impl Frame {
    fn decode(bytes: Vec<u8>) -> Result<Self> {
        ensure!(bytes.ends_with(&[0xff, 0xd9]), "Incomplete JPEG");
        let mut reader =
            image::ImageReader::with_format(std::io::Cursor::new(&bytes), image::ImageFormat::Jpeg);
        let mut limits = image::Limits::default();
        limits.max_image_width = Some(440);
        limits.max_image_height = Some(440);
        reader.limits(limits);
        let rgba = reader.decode()?.into_rgba8();
        let pixels = CardPreviewPixels {
            size: [rgba.width() as usize, rgba.height() as usize],
            rgba: rgba.into_raw(),
        };
        let mut hasher = DefaultHasher::new();
        bytes.hash(&mut hasher);
        Ok(Self {
            bytes,
            quality: quality(&pixels.rgba),
            pixels,
            id: hasher.finish(),
        })
    }
}

// Ignore alpha. Keep visible highlights in night scenes, but try another
// time for flat fades and nearly black images. 0 = black, 1 = dim, 2 = usable.
fn quality(rgba: &[u8]) -> u8 {
    let mut lit = 0;
    let (mut low, mut high) = (255, 0);
    let mut total = 0usize;
    let mut count = 0usize;
    for p in rgba.chunks_exact(4).step_by((rgba.len() / 4 / 6000).max(1)) {
        let value = p[0].max(p[1]).max(p[2]);
        low = low.min(value);
        high = high.max(value);
        lit += usize::from(value > 24);
        total += value as usize;
        count += 1;
    }
    if count == 0 || lit * 100 < count {
        0
    } else if total < 36 * count && high - low < 24 {
        1
    } else {
        2
    }
}

#[derive(Clone, Copy)]
struct Slot {
    center: f64,
    width: f64,
}
fn slots(duration: Option<f64>, max: usize) -> Vec<Slot> {
    let Some(d) = duration.filter(|d| d.is_finite() && *d > 0.) else {
        return vec![Slot {
            center: 1.,
            width: 0.,
        }];
    };
    let n = max.clamp(1, 60).min((d.ceil() as usize).max(1));
    let width = d / n as f64;
    (0..n)
        .map(|i| Slot {
            center: (i as f64 + 0.5) * width,
            width,
        })
        .collect()
}

// Combine the existing path/size/mtime fingerprint with the sample count.
// Backend choice is fixed for the lifetime of the process.
#[derive(Clone, Debug, PartialEq, Eq)]
pub(super) struct CacheKey(pub(super) PathBuf, pub(super) usize);

fn wait_for_selection(ready: Instant, cancel: &AtomicBool) -> Result<()> {
    ensure_preview_active(cancel)?;
    if let Some(wait) = ready.checked_duration_since(Instant::now()) {
        thread::sleep(wait);
    }
    ensure_preview_active(cancel)
}

pub(super) fn selected(
    path: &str,
    max: usize,
    cancel: &AtomicBool,
    recent: &[CacheKey],
    emit: impl FnMut(CardPreviewPixels) -> Result<()>,
) -> Result<CacheKey> {
    let ready = Instant::now() + Duration::from_millis(120);
    let video = Video::prepare(path, cancel)?;
    let key = CacheKey(video.dir.clone(), max);
    ensure_preview_active(cancel)?;
    if recent.contains(&key) {
        debug_log!("preview memory cache hit");
    } else {
        debug_log!("preview memory cache miss, max={max}");
        render_panel(video, max, ready, emit)?;
    }
    Ok(key)
}

fn render_panel(
    video: Video<'_>,
    max: usize,
    ready: Instant,
    mut emit: impl FnMut(CardPreviewPixels) -> Result<()>,
) -> Result<()> {
    let path = video.path;
    let cancel = video.cancel;
    let (video, mut session) = video.for_panel(ready)?;
    let mut previous = None;
    let mut count = 0;
    // Bound decoder memory and the command line for large custom frame counts.
    for group in slots(video.info.duration, max).chunks(BATCH_SIZE) {
        let mut batch = None;
        for (index, &slot) in group.iter().enumerate() {
            ensure_preview_active(cancel)?;
            let cached = video.cached(&slot.name());
            let result = if let Some(frame) = cached {
                Ok(frame)
            } else {
                // Debounce only the missing work, never reads of existing frames.
                wait_for_selection(ready, cancel)?;
                if video.native_cache && session.is_none() && batch.is_none() {
                    session = native::Session::open(path, cancel).ok();
                    ensure_preview_active(cancel)?;
                }
                if session.is_none() && batch.is_none() && index + 1 < group.len() {
                    let missing: Vec<_> = group
                        .iter()
                        .copied()
                        .enumerate()
                        .skip(index)
                        .filter(|(i, s)| *i == index || !video.dir.join(s.name()).is_file())
                        .collect();
                    if missing.len() > 1 {
                        // A read-only cache or unsupported process layout must
                        // not prevent the ordinary in-memory preview path.
                        batch = Batch::start(&video, &missing).ok();
                    }
                }
                let candidate = match &mut batch {
                    Some(job) => job.take(index, cancel)?,
                    None => None,
                };
                video.resolve(slot, previous, candidate, session.as_mut())
            };
            match result {
                Ok(frame) => {
                    previous = Some(frame.id);
                    if frame.quality == 0 {
                        continue;
                    }
                    emit(frame.pixels)?;
                    count += 1;
                }
                Err(err) => {
                    ensure_preview_active(cancel)?;
                    if count == 0
                        && let Some(cover) = video.art()
                    {
                        emit(cover.pixels)?;
                        return Ok(());
                    }
                    return Err(err);
                }
            }
        }
    }
    if count == 0 {
        if let Some(cover) = video.art() {
            emit(cover.pixels)?;
        } else {
            bail!("No visible frames found");
        }
    }
    Ok(())
}

pub(super) fn card(
    path: &str,
    max: usize,
    cancel: &AtomicBool,
    duration: &mut Option<u64>,
) -> Result<CardPreviewPixels> {
    #[cfg(windows)]
    {
        let native = super::render_video_preview_pixels(path);
        ensure_preview_active(cancel)?;
        *duration = super::load_media_duration_seconds(path);
        if let Ok(pixels) = native
            && quality(&pixels.rgba) > 0
        {
            if duration.is_none() && PROBE.find().is_some() {
                *duration = Video::open(path, cancel)?
                    .info
                    .duration
                    .map(|s| s.ceil() as u64);
            }
            return Ok(pixels);
        }
    }
    let video = Video::open(path, cancel)?;
    *duration = video.info.duration.map(|s| s.ceil() as u64);
    if let Some(cover) = video.art() {
        return Ok(cover.pixels);
    }
    let times = slots(video.info.duration, max);
    let frame = video.frame(times[0], None)?;
    if frame.quality > 0 {
        return Ok(frame.pixels);
    }
    if times.len() > 1 {
        let middle = video.frame(times[times.len() / 2], None)?;
        if middle.quality > 0 {
            return Ok(middle.pixels);
        }
    }
    bail!("No visible thumbnail found")
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn sample_midpoints_stay_inside_video() {
        let times = slots(Some(7200.), 10);
        assert_eq!(times.len(), 10);
        assert_eq!(times[0].center, 360.);
        assert_eq!(times[9].center, 6840.);
        assert_eq!(slots(Some(0.4), 10)[0].center, 0.2);
        assert_eq!(slots(Some(1.), 10).len(), 1);
        assert_eq!(slots(Some(30.), 1)[0].center, 15.);
        assert_eq!(slots(None, 10).len(), 1);
        assert_eq!(slots(Some(7200.), 100).len(), 60);
    }

    #[test]
    fn distinguish_black_fades_and_night_scenes() {
        let mut rgba = [8, 8, 8, 255].repeat(1000);
        rgba[0] = 255;
        assert_eq!(quality(&rgba), 0);
        for p in rgba.chunks_exact_mut(4).take(20) {
            p[1] = 40;
        }
        assert_eq!(quality(&rgba), 2);
        assert_eq!(quality(&[30, 30, 30, 255].repeat(500)), 1);
    }

    #[test]
    fn attached_picture_is_not_the_video_stream() {
        let probe=br#"{"streams":[{"index":0,"duration":"100","disposition":{"attached_pic":1}},{"index":2,"duration":"0.25"}],"format":{"duration":"101"}}"#;
        let info = parse_probe(probe).unwrap();
        assert_eq!(info.duration, Some(0.25));
        assert_eq!(info.cover, Some(0));
        assert!(parse_probe(b"{}").is_err());
    }

    #[test]
    fn reject_truncated_cache_and_cancel_before_io() {
        assert!(Frame::decode(vec![255, 216, 255, 1]).is_err());
        assert!(Frame::decode(vec![255, 216, 255, 217]).is_err());
        let cancel = AtomicBool::new(true);
        assert!(
            selected("absent", 10, &cancel, &[], |_| panic!())
                .unwrap_err()
                .to_string()
                .contains("cancelled")
        );
    }

    #[test]
    fn indexing_and_search_need_no_video_decoder() -> Result<()> {
        use crate::{
            config::{SortDirection, SortField},
            index::IndexStore,
            scanner,
        };
        let temp = env::temp_dir().join(format!(
            "file-indexer-isolation-{}-{}",
            std::process::id(),
            NEXT.fetch_add(1, Ordering::Relaxed)
        ));
        fs::create_dir(&temp)?;
        let input = temp.join("files");
        fs::create_dir(&input)?;
        fs::write(input.join("example.mp4"), b"deliberately not a movie")?;
        let roots = vec![input.to_string_lossy().into_owned()];
        let scan = scanner::scan_roots(
            &roots,
            &scanner::ScanFilter {
                extensions: Default::default(),
                min_size_bytes: 0,
            },
            &AtomicBool::new(false),
            |_, _, _, _| {},
        );
        let db = IndexStore::new(temp.join("test.db"))?;
        assert_eq!(db.load_ffmpeg_preview_settings()?.thumbnail_count, 10);
        db.apply_scan(&scan, &roots, &AtomicBool::new(false), |_| {})?;
        let page = db.search("example", 10, 0, &SortField::Name, &SortDirection::Desc)?;
        assert_eq!(page.total_matches, 1);
        assert_eq!(
            db.export_playlist_paths("example", &SortField::Name, &SortDirection::Desc)?
                .len(),
            1
        );
        drop(db);
        fs::remove_dir_all(temp)?;
        Ok(())
    }

    #[test]
    #[ignore = "requires FFmpeg with lavfi and MPEG-4 encoding"]
    fn batch_publishes_only_complete_frames_and_cleans_up() -> Result<()> {
        let Some(exe) = FFMPEG.find() else {
            return Ok(());
        };
        let dir = env::temp_dir().join(format!(
            "file-indexer-video-{}-{}",
            std::process::id(),
            NEXT.fetch_add(1, Ordering::Relaxed)
        ));
        fs::create_dir(&dir)?;
        let input = dir.join("sample clip.avi");
        let mut cmd = Command::new(exe);
        #[cfg(windows)]
        cmd.creation_flags(crate::CREATE_NO_WINDOW);
        let status = cmd
            .args([
                "-nostdin",
                "-v",
                "error",
                "-f",
                "lavfi",
                "-i",
                "testsrc2=s=96x64:r=4:d=4",
                "-c:v",
                "mpeg4",
            ])
            .arg(&input)
            .status()?;
        ensure!(status.success(), "Could not generate test video");
        let cancel = AtomicBool::new(false);
        let video = Video {
            path: input.to_str().unwrap(),
            dir: dir.clone(),
            cancel: &cancel,
            info: Info::default(),
            native_cache: false,
        };
        let targets: Vec<_> = slots(Some(4.), 3).into_iter().enumerate().collect();
        let mut batch = Batch::start(&video, &targets)?;
        let work = batch.dir.clone();
        for i in 0..3 {
            assert!(batch.take(i, &cancel)?.unwrap().quality > 0);
        }
        drop(batch);
        assert!(!work.exists());
        let mut batch = Batch::start(&video, &targets)?;
        let work = batch.dir.clone();
        cancel.store(true, Ordering::Relaxed);
        assert!(batch.take(0, &cancel).is_err());
        drop(batch);
        assert!(!work.exists());
        fs::remove_dir_all(dir)?;
        Ok(())
    }

    #[test]
    #[ignore = "requires a compatible native bridge and FFmpeg with lavfi"]
    fn native_seeks_both_directions_and_cancels() -> Result<()> {
        let dir = env::temp_dir().join(format!(
            "file-indexer-native-{}-{}",
            std::process::id(),
            NEXT.fetch_add(1, Ordering::Relaxed)
        ));
        fs::create_dir(&dir)?;
        let input = dir.join("red then blue.mp4");
        let mut cmd = Command::new(FFMPEG.find().context("FFmpeg required to create sample")?);
        #[cfg(windows)]
        cmd.creation_flags(crate::CREATE_NO_WINDOW);
        let status=cmd.args(["-nostdin","-v","error","-f","lavfi","-i",
            "color=red:s=160x90:r=10:d=2[r];color=blue:s=160x90:r=10:d=2[b];[r][b]concat=n=2:v=1:a=0",
            "-c:v","mpeg4","-g","10"]).arg(&input).status()?;
        ensure!(status.success(), "Failed to generate test clip");
        let cancel = AtomicBool::new(false);
        let mut session = native::Session::open(input.to_str().unwrap(), &cancel)?;
        assert!((session.duration - 4.).abs() < 0.1);
        for (t, c) in [(3.2, 2), (0.4, 0), (2.1, 2)] {
            let frame = session.read(t, 0.)?;
            assert!(frame.pixels.rgba[c] > 200);
            assert_eq!(frame.pixels.size, [440, 248]);
            // Check the last row too so a leaked scaler stride cannot pass.
            assert!(frame.pixels.rgba[4 * (440 * 248 - 1) + c] > 200);
        }
        cancel.store(true, Ordering::Relaxed);
        assert!(session.read(1., 0.).is_err());
        drop(session);
        fs::remove_dir_all(dir)?;
        Ok(())
    }

    #[test]
    fn memory_hit_skips_extraction_and_changed_source_gets_a_new_key() -> Result<()> {
        let path = env::temp_dir().join(format!(
            "file-indexer-stamp-{}-{}",
            std::process::id(),
            NEXT.fetch_add(1, Ordering::Relaxed)
        ));
        fs::write(&path, b"first")?;
        let cancel = AtomicBool::new(false);
        let name = path.to_str().unwrap();
        let key = CacheKey(Video::prepare(name, &cancel)?.dir, 10);
        let hit = selected(name, 10, &cancel, std::slice::from_ref(&key), |_| {
            panic!("decoded a memory hit")
        })?;
        assert_eq!(key, hit);
        fs::write(&path, b"different file size")?;
        assert_ne!(Video::prepare(name, &cancel)?.dir, key.0);
        fs::remove_file(path)?;
        Ok(())
    }
}
