#![cfg_attr(all(windows, not(debug_assertions)), windows_subsystem = "windows")]

mod config;
mod header;
use header::{HeaderIcons, Icon};
mod index;
mod scanner;
mod video;
#[cfg(not(windows))]
mod linux;
#[cfg(not(windows))]
use linux::*;

use std::{
    collections::{HashMap, VecDeque},
    env, fs,
    path::{Path, PathBuf},
    sync::{
        Arc,
        atomic::{AtomicBool, Ordering},
        mpsc::{self, Receiver, Sender},
    },
    thread,
    time::{Duration, Instant},
};

#[cfg(windows)]
use std::process::Command;
use anyhow::Result;
use chrono::{DateTime, Local, Utc};
use config::{
    AppConfig, FavoriteSearch, SortDirection, SortField, available_roots, config_path,
    database_path, default_indexed_extensions,
};
use eframe::egui::{self, CornerRadius, RichText, Vec2};
use image::{DynamicImage, GenericImageView, ImageReader};
use walkdir::WalkDir;
use index::{
    FfmpegPreviewSettings, IndexStore, PreviewExtensionSettings, RootScanInfo, SearchResult,
};
#[cfg(windows)]
use std::{ffi::c_void, mem::size_of, os::windows::ffi::OsStrExt};
#[cfg(windows)]
use windows::{
    core::{GUID, PCWSTR},
    Win32::{
        Foundation::{PROPERTYKEY, SIZE},
        Graphics::Gdi::{
            BI_RGB, BITMAP, BITMAPINFO, BITMAPINFOHEADER, CreateCompatibleDC, DIB_RGB_COLORS,
            DeleteDC, DeleteObject, GetDIBits, GetObjectW, HBITMAP, ReleaseDC,
        },
        System::{
            Com::{COINIT_APARTMENTTHREADED, CoInitializeEx, CoUninitialize},
            Diagnostics::Debug::MessageBeep,
        },
        UI::{
            Shell::{
                IShellItem2, IShellItemImageFactory, SHCreateItemFromParsingName, SIIGBF_BIGGERSIZEOK,
                SIIGBF_RESIZETOFIT, SIIGBF_THUMBNAILONLY,
            },
            WindowsAndMessaging::MB_ICONASTERISK,
        },
    },
};
use scanner::ScanStats;
use scanner::ScanFilter;

const PAGE_SIZE: usize = 100;
const H1_SIZE: f32 = 28.0;
const H2_SIZE: f32 = 21.0;
const H3_SIZE: f32 = 18.0;
const BODY_SIZE: f32 = 16.0;
const SMALL_SIZE: f32 = 14.0;
const MIN_WINDOW_WIDTH: f32 = 1280.0;
const MIN_WINDOW_HEIGHT: f32 = 800.0;
const DEFAULT_WINDOW_WIDTH: f32 = 1440.0;
const DEFAULT_WINDOW_HEIGHT: f32 = 900.0;
const DEFAULT_FFMPEG_PREVIEW_FRAME_COUNT: usize = 10;
#[cfg(windows)]
const CREATE_NO_WINDOW: u32 = 0x08000000;
#[cfg(windows)]
const PKEY_MEDIA_DURATION: PROPERTYKEY = PROPERTYKEY {
    fmtid: GUID::from_u128(0x64440490_4c8b_11d1_8b70_080036b11a03),
    pid: 3,
};
const LOCATIONS_LABEL: &str = if cfg!(windows) { "Drives" } else { "Folders" };
const CARD_PREVIEW_WIDTH: f32 = 220.0;
const CARD_PREVIEW_HEIGHT: f32 = 124.0;
const RESULT_CARD_ROW_HEIGHT: f32 = 168.0;
const MAX_CONCURRENT_CARD_PREVIEW_LOADS: usize = 2;
const MAX_CARD_PREVIEW_UPLOADS_PER_FRAME: usize = 1;

fn main() -> Result<()> {
    const TITLE: &str = concat!("File Indexer ", env!("CARGO_PKG_VERSION"));
    if env::args_os().nth(1).is_some_and(|arg| arg == "--version") {
        println!("{TITLE}");
        return Ok(());
    }
    let viewport = egui::ViewportBuilder::default()
        .with_icon(header::window_icon()?)
        .with_min_inner_size([MIN_WINDOW_WIDTH, MIN_WINDOW_HEIGHT])
        .with_inner_size([DEFAULT_WINDOW_WIDTH, DEFAULT_WINDOW_HEIGHT]);

    let native_options = eframe::NativeOptions {
        viewport,
        ..Default::default()
    };
    eframe::run_native(
        "File Indexer",
        native_options,
        Box::new(|cc| Ok(Box::new(FileIndexerApp::new(cc)?))),
    )
    .map_err(|err| anyhow::anyhow!(err.to_string()))
}

struct FileIndexerApp {
    icons: HeaderIcons,
    config: AppConfig,
    available_roots: Vec<String>,
    #[cfg(not(windows))]
    folder_input: String,
    #[cfg(not(windows))]
    folder_error: Option<String>,
    tabs: Vec<SearchTab>,
    active_tab: usize,
    next_tab_id: usize,
    last_tab_click: Option<(usize, f64)>,
    db: IndexStore,
    db_path: PathBuf,
    storage_usage: StorageUsage,
    storage_usage_sender: Sender<StorageUsage>,
    storage_usage_receiver: Receiver<StorageUsage>,
    storage_usage_in_flight: bool,
    storage_usage_last_refresh: Instant,
    clear_index_confirmation_open: bool,
    status: String,
    scan_state: Option<ScanState>,
    index_is_partial: bool,
    total_files: i64,
    last_scan_label: String,
    db_path_label: String,
    root_scan_info: HashMap<String, RootScanInfo>,
    favorites_popup_open: bool,
    favorites_filter: String,
    drives_popup_open: bool,
    options_popup_open: bool,
    ffmpeg_preview_settings: FfmpegPreviewSettings,
    ffmpeg_thumbnail_count_input: String,
    preview_extension_settings: PreviewExtensionSettings,
    preview_image_extensions_input: String,
    preview_video_extensions_input: String,
    preview_image_extensions: std::collections::HashSet<String>,
    preview_video_extensions: std::collections::HashSet<String>,
    index_all_extensions: bool,
    indexed_extensions_input: String,
    min_index_size_bytes_input: String,
    startup_maximize_delay_frames: u8,
    selected_preview: SelectedPreviewState,
    card_previews: CardPreviewState,
}

#[derive(Clone, Copy, Default)]
struct StorageUsage {
    database_bytes: u64,
    preview_bytes: u64,
}

impl StorageUsage {
    fn total_bytes(self) -> u64 {
        self.database_bytes.saturating_add(self.preview_bytes)
    }
}

struct SearchTab {
    id: usize,
    title: String,
    query: String,
    results: Vec<SearchResult>,
    page: usize,
    total_matches: i64,
    sort_field: SortField,
    sort_direction: SortDirection,
}

struct ScanState {
    receiver: Receiver<ScanMessage>,
    cancel: Arc<AtomicBool>,
    indexed_files: usize,
    examined_entries: usize,
    completed_roots: usize,
    total_roots: usize,
    saving: Option<(usize, usize)>,
}

#[derive(Clone)]
struct PreviewTexture {
    texture: egui::TextureHandle,
}

enum PreviewEvent {
    Frame(CardPreviewPixels),
    Finished(Result<Option<video::CacheKey>>),
}

// TextureHandle::clone retains the existing texture without copying pixels.
#[derive(Default)]
struct RecentPreviews {
    entries: VecDeque<(video::CacheKey, Vec<PreviewTexture>, usize)>,
    bytes: usize,
}

impl RecentPreviews {
    const LIMIT: usize = 32 * 1024 * 1024;

    fn keys(&self) -> Vec<video::CacheKey> {
        self.entries.iter().map(|entry| entry.0.clone()).collect()
    }

    // Called only for a successful, still-selected video. A hit comes back
    // from the worker with a verified key and no newly decoded frames.
    fn finish(&mut self, key: video::CacheKey, textures: &mut Vec<PreviewTexture>) {
        if let Some(index) = self.entries.iter().position(|entry| entry.0 == key) {
            let hit = self.entries.remove(index).unwrap();
            textures.clone_from(&hit.1);
            self.entries.push_back(hit);
            return;
        }
        let bytes = textures.iter().map(|item| {
            let [w, h] = item.texture.size();
            w * h * 4
        }).sum::<usize>();
        if bytes == 0 || bytes > Self::LIMIT {
            return;
        }
        while self.bytes + bytes > Self::LIMIT || self.entries.len() >= 16 {
            let (_, _, freed) = self.entries.pop_front().unwrap();
            self.bytes -= freed;
        }
        self.entries.push_back((key, textures.clone(), bytes));
        self.bytes += bytes;
    }
}

#[derive(Default)]
struct SelectedPreviewState {
    recent: RecentPreviews,
    selected_path: Option<String>,
    selected_extension: String,
    textures: Vec<PreviewTexture>,
    error: Option<String>,
    loading: bool,
    receiver: Option<Receiver<PreviewEvent>>,
    cancel: Option<Arc<AtomicBool>>,
    workers: Vec<thread::JoinHandle<()>>,
}

struct CardPreviewLoadResult {
    path: String,
    pixels: Result<CardPreviewPixels>,
    cancel: Arc<AtomicBool>,
    duration_seconds: Option<u64>,
}

struct CardPreviewPixels {
    size: [usize; 2],
    rgba: Vec<u8>,
}

#[derive(Default)]
struct CardPreviewEntry {
    texture: Option<egui::TextureHandle>,
    error: Option<String>,
    loading: bool,
    visible: bool,
    ready: Option<Instant>,
    duration_seconds: Option<u64>,
    cancel: Arc<AtomicBool>,
}

struct CardPreviewState {
    workers: Vec<thread::JoinHandle<()>>,
    entries: HashMap<String, CardPreviewEntry>,
    pending_paths: VecDeque<(String, String)>,
    in_flight: usize,
    sender: Sender<CardPreviewLoadResult>,
    receiver: Receiver<CardPreviewLoadResult>,
}

enum ScanMessage {
    Progress {
        root: String,
        indexed_files: usize,
        examined_entries: usize,
        completed_roots: usize,
    },
    Saving { saved_files: usize, total_files: usize },
    Completed {
        stats: ScanStats,
        saved_files: usize,
        partial: bool,
    },
    Failed { message: String },
}

impl FileIndexerApp {
    fn new(cc: &eframe::CreationContext<'_>) -> Result<Self> {
        configure_theme(&cc.egui_ctx);
        let legacy_config = config_path()
            .ok()
            .filter(|path| path.exists())
            .and_then(|path| AppConfig::load(&path).ok());
        let db_path = database_path()?;
        let db_path_label = db_path.display().to_string();
        let db = IndexStore::new(db_path.clone())?;
        let (storage_usage_sender, storage_usage_receiver) = mpsc::channel();
        let config = db.load_app_config(legacy_config.as_ref())?;
        let mut roots = available_roots();
        for root in &config.selected_roots {
            if !roots.contains(root) {
                roots.push(root.clone());
            }
        }
        let ffmpeg_preview_settings = db
            .load_ffmpeg_preview_settings()
            .unwrap_or(FfmpegPreviewSettings {
                thumbnail_count: DEFAULT_FFMPEG_PREVIEW_FRAME_COUNT,
            });
        let preview_extension_settings = db
            .load_preview_extension_settings()
            .unwrap_or(PreviewExtensionSettings {
                image_extensions: "png jpg jpeg bmp gif webp tif tiff".to_string(),
                video_extensions: "mp4 mkv avi mov webm wmv m4v mpg mpeg".to_string(),
            });
        let index_all_extensions = config.index_all_extensions;
        let indexed_extensions_input = config.indexed_extensions.clone();
        let min_index_size_bytes_input = config.min_index_size_bytes.to_string();
        let total_files = db.total_files().unwrap_or_default();
        let index_is_partial = db.index_is_partial().unwrap_or(false);
        let last_scan_label = format_last_scan(db.last_scan_unix_secs().ok().flatten());
        let root_scan_info = map_root_scan_info(db.root_scan_info().unwrap_or_default());
        let (card_preview_sender, card_preview_receiver) = mpsc::channel();

        Ok(Self {
            icons: HeaderIcons::load(&cc.egui_ctx)?,
            config,
            available_roots: roots,
            #[cfg(not(windows))]
            folder_input: String::new(),
            #[cfg(not(windows))]
            folder_error: None,
            tabs: vec![SearchTab::new(1)],
            active_tab: 0,
            next_tab_id: 2,
            last_tab_click: None,
            db,
            db_path,
            storage_usage: StorageUsage::default(),
            storage_usage_sender,
            storage_usage_receiver,
            storage_usage_in_flight: false,
            storage_usage_last_refresh: Instant::now() - Duration::from_secs(10),
            clear_index_confirmation_open: false,
            status: "Ready".to_string(),
            scan_state: None,
            index_is_partial,
            total_files,
            last_scan_label,
            db_path_label,
            root_scan_info,
            favorites_popup_open: false,
            favorites_filter: String::new(),
            drives_popup_open: false,
            options_popup_open: false,
            ffmpeg_thumbnail_count_input: ffmpeg_preview_settings.thumbnail_count.to_string(),
            preview_image_extensions_input: preview_extension_settings.image_extensions.clone(),
            preview_video_extensions_input: preview_extension_settings.video_extensions.clone(),
            preview_image_extensions: parse_extension_filter(
                &preview_extension_settings.image_extensions,
            ),
            preview_video_extensions: parse_extension_filter(
                &preview_extension_settings.video_extensions,
            ),
            index_all_extensions,
            indexed_extensions_input,
            min_index_size_bytes_input,
            ffmpeg_preview_settings,
            preview_extension_settings,
            startup_maximize_delay_frames: 8,
            selected_preview: SelectedPreviewState::default(),
            card_previews: CardPreviewState {
                workers: Vec::new(),
                entries: HashMap::new(),
                pending_paths: VecDeque::new(),
                in_flight: 0,
                sender: card_preview_sender,
                receiver: card_preview_receiver,
            },
        })
    }

    fn active_tab(&self) -> &SearchTab {
        &self.tabs[self.active_tab]
    }

    fn active_tab_mut(&mut self) -> &mut SearchTab {
        &mut self.tabs[self.active_tab]
    }

    fn move_result_selection(&mut self, ctx: &egui::Context, step: isize) {
        let results = self.active_tab().results.clone();
        if results.is_empty() {
            return;
        }

        let selected_index = self
            .selected_preview
            .selected_path
            .as_deref()
            .and_then(|selected_path| {
                results
                    .iter()
                    .position(|result| result.full_path.as_str() == selected_path)
            });

        let next_index = match selected_index {
            Some(index) => {
                let shifted = index as isize + step;
                shifted.clamp(0, results.len().saturating_sub(1) as isize) as usize
            }
            None if step >= 0 => 0,
            None => results.len().saturating_sub(1),
        };

        self.set_preview_target(ctx, &results[next_index]);
    }

    fn set_preview_target(&mut self, ctx: &egui::Context, result: &SearchResult) {
        if self.selected_preview.selected_path.as_deref() == Some(&result.full_path) {
            return;
        }
        self.cancel_selection();
        let path = result.full_path.clone();
        let extension = result.extension.to_lowercase();
        let image = self.is_image_extension(&extension);
        let video = self.is_video_extension(&extension);
        let max = self.ffmpeg_preview_settings.thumbnail_count;
        let recent = self.selected_preview.recent.keys();
        let (sender, receiver) = mpsc::sync_channel(12);
        let cancel = Arc::new(AtomicBool::new(false));
        let state = &mut self.selected_preview;
        state.selected_path = Some(path.clone());
        state.selected_extension = extension.clone();
        state.loading = true;
        state.receiver = Some(receiver);
        state.cancel = Some(cancel.clone());
        let repaint = ctx.clone();
        state.workers.push(thread::spawn(move || {
            let send = |event| -> Result<()> {
                ensure_preview_active(&cancel)?;
                sender.send(event).map_err(|_| anyhow::anyhow!("Selection changed"))?;
                repaint.request_repaint();
                Ok(())
            };
            let emit = |pixels| send(PreviewEvent::Frame(pixels));
            let result = if image {
                render_image_preview(&path).and_then(emit).map(|_| None)
            } else if video {
                video::selected(&path, max, &cancel, &recent, emit).map(Some)
            } else {
                Err(anyhow::anyhow!("Unsupported preview type"))
            };
            let _ = send(PreviewEvent::Finished(result));
        }));
    }

    fn cancel_selection(&mut self) {
        let state = &mut self.selected_preview;
        if let Some(cancel) = state.cancel.take() {
            cancel.store(true, Ordering::Relaxed);
        }
        state.receiver = None;
        state.loading = false;
        state.selected_path = None;
        state.selected_extension.clear();
        state.error = None;
        state.textures.clear();
    }

    fn reap_selected_preview_workers(&mut self) {
        let mut running = Vec::new();
        for worker in self.selected_preview.workers.drain(..) {
            if worker.is_finished() {
                let _ = worker.join();
            } else {
                running.push(worker);
            }
        }
        self.selected_preview.workers = running;
    }

    fn stop_selected_preview_workers(&mut self) {
        self.cancel_selection();
        for worker in self.selected_preview.workers.drain(..) {
            let _ = worker.join();
        }
    }

    fn refresh_storage_usage(&mut self) {
        if let Ok(usage) = self.storage_usage_receiver.try_recv() {
            self.storage_usage = usage;
            self.storage_usage_in_flight = false;
        }
        if self.storage_usage_in_flight
            || self.storage_usage_last_refresh.elapsed() < Duration::from_secs(5)
        {
            return;
        }
        self.storage_usage_in_flight = true;
        self.storage_usage_last_refresh = Instant::now();
        let db_path = self.db_path.clone();
        let sender = self.storage_usage_sender.clone();
        thread::spawn(move || {
            let _ = sender.send(measure_storage_usage(&db_path));
        });
    }

    fn clear_preview_cache(&mut self) {
        self.selected_preview.recent = RecentPreviews::default();
        self.cancel_selection();
        self.clear_card_previews();
        match fs::remove_dir_all(preview_cache_root()) {
            Ok(()) => {
                self.storage_usage.preview_bytes = 0;
                self.status = "Video preview cache cleared".to_string();
            }
            Err(err) if err.kind() == std::io::ErrorKind::NotFound => {
                self.storage_usage.preview_bytes = 0;
                self.status = "Video preview cache is already empty".to_string();
            }
            Err(err) => self.status = format!("Could not clear preview cache: {err}"),
        }
        self.storage_usage_last_refresh = Instant::now() - Duration::from_secs(5);
    }

    fn clear_index_data(&mut self) {
        if self.scan_state.is_some() {
            self.status = "Wait for the current scan before clearing the index".to_string();
            return;
        }
        match self.db.clear_index() {
            Ok(()) => {
                self.total_files = 0;
                self.index_is_partial = false;
                self.last_scan_label = "Never".to_string();
                self.root_scan_info.clear();
                for tab in &mut self.tabs {
                    tab.results.clear();
                    tab.total_matches = 0;
                    tab.page = 0;
                }
                self.cancel_selection();
                self.clear_card_previews();
                self.status = "Index cleared; settings and favorites retained".to_string();
                self.storage_usage.database_bytes = fs::metadata(&self.db_path)
                    .map(|metadata| metadata.len())
                    .unwrap_or(0);
            }
            Err(err) => self.status = format!("Could not clear index: {err}"),
        }
        self.storage_usage_last_refresh = Instant::now() - Duration::from_secs(5);
    }

    fn rerender_selected_preview(&mut self, ctx: &egui::Context) {
        let Some(path) = self.selected_preview.selected_path.clone() else {
            return;
        };
        if self.selected_preview.selected_extension.is_empty() {
            return;
        }

        let preview_result = SearchResult {
            full_path: path.clone(),
            filename: std::path::Path::new(&path)
                .file_name()
                .and_then(|name| name.to_str())
                .unwrap_or(&path)
                .to_string(),
            extension: self.selected_preview.selected_extension.clone(),
            root: String::new(),
            size_bytes: 0,
            modified_unix_secs: 0,
            score: 0,
        };

        self.cancel_selection();
        self.set_preview_target(ctx, &preview_result);
    }

    fn poll_selected_preview_loaded(&mut self, ctx: &egui::Context) {
        let state = &mut self.selected_preview;
        let Some(receiver) = &state.receiver else { return };
        // Drain already-decoded frames together, but yield on large sets.
        let started = Instant::now();
        for _ in 0..12 {
            match receiver.try_recv() {
                Ok(PreviewEvent::Frame(pixels)) => {
                    let image = egui::ColorImage::from_rgba_unmultiplied(pixels.size, &pixels.rgba);
                    let texture = ctx.load_texture("preview", image, Default::default());
                    state.textures.push(PreviewTexture { texture });
                    if started.elapsed() >= Duration::from_millis(4) {
                        break;
                    }
                }
                Ok(PreviewEvent::Finished(result)) => {
                    state.loading = false;
                    state.receiver = None;
                    match result {
                        Ok(Some(key)) => state.recent.finish(key, &mut state.textures),
                        Ok(None) => {}
                        Err(err) => state.error = Some(err.to_string()),
                    }
                    return;
                }
                Err(mpsc::TryRecvError::Empty) => return,
                Err(mpsc::TryRecvError::Disconnected) => {
                    state.loading = false;
                    state.receiver = None;
                    state.error = Some("Preview unavailable".into());
                    return;
                }
            }
        }
        ctx.request_repaint();
    }

    fn poll_card_previews_loaded(&mut self, ctx: &egui::Context) {
        let cards = &mut self.card_previews;
        for _ in 0..MAX_CARD_PREVIEW_UPLOADS_PER_FRAME {
            let Ok(result) = cards.receiver.try_recv() else { break };
            cards.in_flight = cards.in_flight.saturating_sub(1);
            ctx.request_repaint();
            if result.cancel.load(Ordering::Relaxed) { continue; }
            let Some(entry) = cards.entries.get_mut(&result.path) else { continue };
            entry.loading = false;
            entry.duration_seconds = result.duration_seconds;
            match result.pixels {
                Ok(pixels) => {
                    let image = egui::ColorImage::from_rgba_unmultiplied(pixels.size, &pixels.rgba);
                    entry.texture = Some(ctx.load_texture("card-preview", image, Default::default()));
                }
                Err(err) => entry.error = Some(err.to_string()),
            }
        }
        for entry in cards.entries.values_mut() {
            entry.visible = false;
        }
    }

    fn ensure_card_preview_requested(&mut self, result: &SearchResult) {
        let image = self.is_image_extension(&result.extension);
        let cards = &mut self.card_previews;
        if let Some(entry) = cards.entries.get_mut(&result.full_path) {
            entry.visible = true;
            return;
        }
        let delay = if image { Duration::ZERO } else { Duration::from_millis(85) };
        cards.entries.insert(result.full_path.clone(), CardPreviewEntry {
            visible: true,
            ready: Some(Instant::now() + delay),
            loading: true,
            ..Default::default()
        });
        cards.pending_paths.push_back((result.full_path.clone(), result.extension.to_lowercase()));
    }

    // Called after show_rows has marked the current viewport. Old jobs still
    // count towards the limit until they report back, even across searches.
    fn pump_card_preview_queue(&mut self, ctx: &egui::Context) {
        let cards = &mut self.card_previews;
        let trim = cards.entries.len() > 64;
        cards.entries.retain(|_, entry| {
            if !entry.visible && (entry.loading || trim) {
                entry.cancel.store(true, Ordering::Relaxed);
                return false;
            }
            true
        });
        cards.pending_paths.retain(|(path, _)| cards.entries.contains_key(path));
        let max = self.ffmpeg_preview_settings.thumbnail_count;
        while cards.in_flight < MAX_CONCURRENT_CARD_PREVIEW_LOADS {
            let Some((path, extension)) = cards.pending_paths.front() else { break };
            let entry = &cards.entries[path];
            if let Some(wait) = entry.ready.and_then(|at| at.checked_duration_since(Instant::now())) {
                ctx.request_repaint_after(wait);
                break;
            }
            let image = self.preview_image_extensions.contains(extension);
            let cancel = entry.cancel.clone();
            let (path, extension) = cards.pending_paths.pop_front().unwrap();
            let sender = cards.sender.clone();
            let repaint = ctx.clone();
            cards.in_flight += 1;
            cards.workers.retain(|worker| !worker.is_finished());
            cards.workers.push(thread::spawn(move || {
                let mut duration_seconds = None;
                let pixels = if cancel.load(Ordering::Relaxed) {
                    Err(anyhow::anyhow!("preview cancelled"))
                } else if image {
                    render_image_preview_pixels(&path, &extension)
                } else {
                    video::card(&path, max, &cancel, &mut duration_seconds)
                };
                let _ = sender.send(CardPreviewLoadResult {
                    path, pixels, duration_seconds, cancel,
                });
                repaint.request_repaint();
            }));
        }
    }

    fn clear_card_previews(&mut self) {
        for entry in self.card_previews.entries.values() {
            entry.cancel.store(true, Ordering::Relaxed);
        }
        self.card_previews.entries.clear();
        self.card_previews.pending_paths.clear();
    }

    fn refresh_active_search(&mut self) {
        self.cancel_selection();
        let (query, page, sort_field, sort_direction) = {
            let tab = self.active_tab();
            (
                tab.query.trim().to_string(),
                tab.page,
                tab.sort_field.clone(),
                tab.sort_direction.clone(),
            )
        };

        if query.is_empty() {
            let tab = self.active_tab_mut();
            tab.results.clear();
            tab.total_matches = 0;
            tab.title = tab_title(tab.id, &tab.query);
            self.clear_card_previews();
            self.status = "Ready".to_string();
            return;
        }

        match self.db.search(
            &query,
            PAGE_SIZE,
            page * PAGE_SIZE,
            &sort_field,
            &sort_direction,
        ) {
            Ok(page_data) => {
                let total_matches = page_data.total_matches;
                {
                    let tab = self.active_tab_mut();
                    tab.results = page_data.results;
                    tab.total_matches = total_matches;
                    tab.title = tab_title(tab.id, &tab.query);
                }
                self.clear_card_previews();

                if total_matches == 0 {
                    self.status = "No matches found".to_string();
                } else {
                    self.status = "Ready".to_string();
                }
            }
            Err(err) => {
                let tab = self.active_tab_mut();
                tab.results.clear();
                tab.total_matches = 0;
                self.clear_card_previews();
                self.status = format!("Search failed: {err}");
            }
        }
    }

    fn export_active_search_m3u(&mut self) {
        let (query, sort_field, sort_direction) = {
            let tab = self.active_tab();
            (
                tab.query.trim().to_string(),
                tab.sort_field.clone(),
                tab.sort_direction.clone(),
            )
        };

        if query.is_empty() {
            self.status = "Enter a search query before exporting".to_string();
            return;
        }

        let paths = match self
            .db
            .export_playlist_paths(&query, &sort_field, &sort_direction)
        {
            Ok(paths) => paths,
            Err(err) => {
                self.status = format!("Export failed: {err}");
                return;
            }
        };

        if paths.is_empty() {
            self.status = "No search results to export".to_string();
            return;
        }

        #[cfg(not(windows))]
        let export_dir = dirs::download_dir().or_else(dirs::home_dir)
            .unwrap_or_else(env::temp_dir).join("file-indexer-exports");
        #[cfg(windows)]
        let export_dir = match env::current_dir() {
            Ok(dir) => dir.join("exports"),
            Err(err) => {
                self.status = format!("Export failed: {err}");
                return;
            }
        };
        if let Err(err) = fs::create_dir_all(&export_dir) {
            self.status = format!("Export failed: {err}");
            return;
        }

        let timestamp = Local::now().format("%Y%m%d-%H%M%S");
        let file_name = format!("{}-{timestamp}.m3u", sanitize_export_name(&query));
        let export_path = export_dir.join(file_name);

        let mut playlist = String::from("#EXTM3U\n");
        for path in &paths {
            playlist.push_str(path);
            playlist.push('\n');
        }

        match fs::write(&export_path, playlist) {
            Ok(()) => {
                self.status = format!(
                    "Exported {} paths to {}",
                    paths.len(),
                    export_path.display()
                );
            }
            Err(err) => {
                self.status = format!("Export failed: {err}");
            }
        }
    }

    fn save_config(&mut self) {
        match self.db.save_app_config(&self.config) {
            Ok(()) => {}
            Err(err) => self.status = format!("Failed to save settings: {err}"),
        }
    }

    fn commit_scan_filters(&mut self) {
        let extensions = normalized_extension_filter_text(&self.indexed_extensions_input);
        let Ok(min_size_bytes) = self.min_index_size_bytes_input.trim().parse::<u64>() else {
            return;
        };

        self.config.index_all_extensions = self.index_all_extensions;
        self.config.indexed_extensions = if extensions.is_empty() {
            default_indexed_extensions()
        } else {
            extensions
        };
        self.config.min_index_size_bytes = min_size_bytes;
        self.indexed_extensions_input = self.config.indexed_extensions.clone();
        self.min_index_size_bytes_input = self.config.min_index_size_bytes.to_string();
        self.save_config();
    }

    fn commit_ffmpeg_preview_settings(&mut self, ctx: &egui::Context) {
        let Ok(thumbnail_count) = self.ffmpeg_thumbnail_count_input.trim().parse::<usize>() else {
            self.ffmpeg_thumbnail_count_input = self.ffmpeg_preview_settings.thumbnail_count.to_string();
            return;
        };
        let requested = FfmpegPreviewSettings { thumbnail_count };
        let Ok(normalized) = self.db.save_ffmpeg_preview_settings(requested) else {
            self.status = "Failed to save FFmpeg preview settings".to_string();
            return;
        };

        let changed = normalized.thumbnail_count != self.ffmpeg_preview_settings.thumbnail_count;
        self.ffmpeg_preview_settings = normalized;
        self.ffmpeg_thumbnail_count_input = normalized.thumbnail_count.to_string();
        if changed { self.clear_card_previews(); }
        if changed && self.is_video_extension(&self.selected_preview.selected_extension) {
            self.rerender_selected_preview(ctx);
        }
    }

    fn commit_preview_extension_settings(&mut self, ctx: &egui::Context) {
        let requested = PreviewExtensionSettings {
            image_extensions: self.preview_image_extensions_input.clone(),
            video_extensions: self.preview_video_extensions_input.clone(),
        };
        let Ok(normalized) = self.db.save_preview_extension_settings(&requested) else {
            self.status = "Failed to save preview extension settings".to_string();
            return;
        };

        let changed = normalized.image_extensions != self.preview_extension_settings.image_extensions
            || normalized.video_extensions != self.preview_extension_settings.video_extensions;
        self.preview_image_extensions_input = normalized.image_extensions.clone();
        self.preview_video_extensions_input = normalized.video_extensions.clone();
        self.preview_image_extensions = parse_extension_filter(&normalized.image_extensions);
        self.preview_video_extensions = parse_extension_filter(&normalized.video_extensions);
        self.preview_extension_settings = normalized;

        if changed {
            if self.selected_preview.selected_path.is_some() {
                if self.supports_preview(&self.selected_preview.selected_extension) {
                    self.rerender_selected_preview(ctx);
                } else {
                    self.cancel_selection();
                    self.selected_preview.error =
                        Some("Preview is disabled for this extension in Options".to_string());
                }
            }
            self.clear_card_previews();
        }
    }

    fn is_image_extension(&self, extension: &str) -> bool {
        self.preview_image_extensions.contains(&extension.to_ascii_lowercase())
    }

    fn is_video_extension(&self, extension: &str) -> bool {
        self.preview_video_extensions.contains(&extension.to_ascii_lowercase())
    }

    fn supports_preview(&self, extension: &str) -> bool {
        self.is_image_extension(extension) || self.is_video_extension(extension)
    }

    fn reload_index_stats(&mut self) {
        self.total_files = self.db.total_files().unwrap_or_default();
        self.index_is_partial = self.db.index_is_partial().unwrap_or(false);
        self.last_scan_label = format_last_scan(self.db.last_scan_unix_secs().ok().flatten());
        self.root_scan_info = map_root_scan_info(self.db.root_scan_info().unwrap_or_default());
    }

    fn set_active_page(&mut self, page: usize) {
        self.active_tab_mut().page = page;
        self.refresh_active_search();
    }

    fn add_tab(&mut self) {
        let id = self.next_tab_id;
        self.next_tab_id += 1;
        self.tabs.push(SearchTab::new(id));
        self.active_tab = self.tabs.len() - 1;
        self.status = "New search tab created".to_string();
    }

    fn open_favorite(&mut self, favorite: &FavoriteSearch) {
        let id = self.next_tab_id;
        self.next_tab_id += 1;
        self.tabs.push(SearchTab::from_favorite(id, favorite));
        self.active_tab = self.tabs.len() - 1;
        self.refresh_active_search();
        self.status = format!("Opened favorite '{}'", favorite.name);
        self.favorites_popup_open = false;
    }

    fn favorite_index(&self, tab: &SearchTab) -> Option<usize> {
        self.config.favorites.iter().position(|item| {
            item.query == tab.query
                && item.sort_field == tab.sort_field
                && item.sort_direction == tab.sort_direction
        })
    }

    fn toggle_active_favorite(&mut self) {
        let tab = self.active_tab();
        if tab.query.trim().is_empty() {
            return;
        }
        if let Some(index) = self.favorite_index(tab) {
            let removed = self.config.favorites.remove(index);
            self.status = format!("Removed favorite '{}'", removed.name);
        } else {
            let favorite = FavoriteSearch {
                name: tab.query.trim().to_string(),
                query: tab.query.clone(),
                sort_field: tab.sort_field.clone(),
                sort_direction: tab.sort_direction.clone(),
            };
            self.status = format!("Saved favorite '{}'", favorite.name);
            self.config.favorites.push(favorite);
            self.config.favorites.sort_by_key(|item| item.name.to_lowercase());
        }
        self.save_config();
    }

    fn close_tab(&mut self, index: usize) {
        if self.tabs.len() == 1 {
            return;
        }

        self.tabs.remove(index);
        if self.active_tab >= self.tabs.len() {
            self.active_tab = self.tabs.len() - 1;
        } else if index < self.active_tab {
            self.active_tab -= 1;
        }
        self.status = "Search tab closed".to_string();
    }

    fn start_scan(&mut self) {
        if self.scan_state.is_some() {
            return;
        }

        self.commit_scan_filters();
        let selected_roots = self.config.selected_roots.clone();
        if selected_roots.is_empty() {
            self.status = "Select at least one location before scanning".to_string();
            return;
        }
        #[cfg(not(windows))]
        if let Some(root) = selected_roots.iter().find(|root| fs::read_dir(root).is_err()) {
            self.status = format!("Cannot access {root}. Mount it or deselect it in Folders.");
            return;
        }
        let scan_filter = ScanFilter {
            extensions: if self.config.index_all_extensions {
                Default::default()
            } else {
                parse_extension_filter(&self.config.indexed_extensions)
            },
            min_size_bytes: self.config.min_index_size_bytes,
        };

        self.save_config();
        let db_path = match database_path() {
            Ok(path) => path,
            Err(err) => {
                self.status = format!("Failed to resolve database path: {err}");
                return;
            }
        };

        let (sender, receiver) = mpsc::channel();
        let cancel = Arc::new(AtomicBool::new(false));
        self.status = "Starting scan...".to_string();
        self.scan_state = Some(ScanState {
            receiver,
            cancel: Arc::clone(&cancel),
            indexed_files: 0,
            examined_entries: 0,
            completed_roots: 0,
            total_roots: selected_roots.len(),
            saving: None,
        });

        thread::spawn(move || {
            let result = (|| -> Result<(ScanStats, usize, bool)> {
                let scan = scanner::scan_roots(
                    &selected_roots,
                    &scan_filter,
                    &cancel,
                    |root, indexed_files, examined_entries, completed_roots| {
                        let _ = sender.send(ScanMessage::Progress {
                            root: root.to_string(),
                            indexed_files,
                            examined_entries,
                            completed_roots,
                        });
                    },
                );

                let db = IndexStore::new(db_path)?;
                let total_files = scan.records.len();
                let save_cancel = if scan.cancelled { None } else { Some(cancel.as_ref()) };
                let (saved_files, partial) = db.replace_all(
                    &scan.visited_roots,
                    &scan.records,
                    save_cancel,
                    scan.cancelled,
                    |saved_files| {
                        let _ = sender.send(ScanMessage::Saving { saved_files, total_files });
                    },
                )?;
                Ok((scan.stats, saved_files, partial))
            })();

            match result {
                Ok((stats, saved_files, partial)) => {
                    let _ = sender.send(ScanMessage::Completed { stats, saved_files, partial });
                }
                Err(err) => {
                    let _ = sender.send(ScanMessage::Failed {
                        message: err.to_string(),
                    });
                }
            }
        });
    }

    fn poll_scan(&mut self) {
        let mut clear_scan = false;
        let mut refresh_search = false;
        let mut reload_index_stats = false;

        if let Some(scan_state) = &mut self.scan_state {
            while let Ok(message) = scan_state.receiver.try_recv() {
                match message {
                    ScanMessage::Progress {
                        root,
                        indexed_files,
                        examined_entries,
                        completed_roots,
                    } => {
                        scan_state.indexed_files = indexed_files;
                        scan_state.examined_entries = examined_entries;
                        scan_state.completed_roots = completed_roots;
                        self.status = format!(
                            "Scanning {root} ({examined_entries} entries examined, {indexed_files} files found)"
                        );
                    }
                    ScanMessage::Saving { saved_files, total_files } => {
                        scan_state.saving = Some((saved_files, total_files));
                        self.status = format!("Saving index: {saved_files} of {total_files} files");
                    }
                    ScanMessage::Completed { stats, saved_files, partial } => {
                        reload_index_stats = true;
                        if partial {
                            self.status = format!(
                                "Warning: indexing cancelled. Partial index saved ({saved_files} files). Rebuild to finish."
                            );
                        } else {
                            self.status = format!(
                                "Scan complete: {} files indexed, {} skipped",
                                stats.indexed_files, stats.skipped_entries
                            );
                            #[cfg(windows)]
                            let _ = unsafe { MessageBeep(MB_ICONASTERISK) };
                        }
                        refresh_search = true;
                        clear_scan = true;
                    }
                    ScanMessage::Failed { message } => {
                        self.status = format!("Scan failed: {message}");
                        clear_scan = true;
                    }
                }
            }
        }

        if clear_scan {
            self.scan_state = None;
        }

        if reload_index_stats {
            self.reload_index_stats();
        }

        if refresh_search {
            self.refresh_active_search();
        }
    }

    fn cancel_scan(&mut self) {
        if let Some(scan) = &self.scan_state {
            scan.cancel.store(true, Ordering::Relaxed);
            self.status = "Cancelling scan and saving the partial index...".to_string();
        }
    }

    fn show_scan_progress(&mut self, ui: &mut egui::Ui) {
        if let Some(scan) = &self.scan_state {
            ui.add_space(8.0);
            let cancelling = scan.cancel.load(Ordering::Relaxed);
            if let Some((saved, total)) = scan.saving {
                let fraction = if total == 0 {
                    1.0
                } else {
                    saved as f32 / total as f32
                };
                ui.add(egui::ProgressBar::new(fraction).text(format!(
                    "Saving index: {saved} / {total} files ({}%)", (fraction * 100.0) as usize
                )));
            } else {
                let fraction = scan.completed_roots as f32 / scan.total_roots as f32;
                ui.add(egui::ProgressBar::new(fraction).animate(true).text(format!(
                    "Scanning: {} / {} complete; {} entries examined, {} files found",
                    scan.completed_roots, scan.total_roots, scan.examined_entries, scan.indexed_files
                )));
            }
            if ui.add_enabled(!cancelling, egui::Button::new("Cancel indexing")).clicked() {
                self.cancel_scan();
            }
            if cancelling {
                ui.label("Cancelling and saving partial results...");
            }
        }
    }
}

impl eframe::App for FileIndexerApp {
    fn update(&mut self, ctx: &egui::Context, _frame: &mut eframe::Frame) {
        self.reap_selected_preview_workers();
        self.refresh_storage_usage();
        if self.startup_maximize_delay_frames > 0 {
            self.startup_maximize_delay_frames -= 1;
            if self.startup_maximize_delay_frames == 0 {
                ctx.send_viewport_cmd(egui::ViewportCommand::Maximized(true));
            }
        }

        self.poll_scan();
        ctx.request_repaint_after(std::time::Duration::from_millis(250));

        let previous_tab = self.active_tab().id;
        self.show_header(ctx);

        self.poll_selected_preview_loaded(ctx);
        self.poll_card_previews_loaded(ctx);


        egui::SidePanel::right("preview_panel")
            .resizable(false)
            .exact_width(395.0)
            .frame(
                egui::Frame::new()
                    .fill(ctx.style().visuals.panel_fill)
                    .inner_margin(egui::Margin::same(12)),
            )
            .show(ctx, |ui| {
                ui.label(
                    RichText::new("Preview")
                        .size(H2_SIZE)
                        .strong(),
                );
                ui.add_space(6.0);

                if self.selected_preview.selected_path.is_some() {
                    ui.add_space(2.0);

                    if self.selected_preview.loading && self.selected_preview.textures.is_empty() {
                        ui.horizontal(|ui| {
                            ui.spinner();
                            ui.label(
                                RichText::new("Generating preview...")
                                    .size(BODY_SIZE),
                            );
                        });
                    } else if let Some(error) = self.selected_preview.error.as_deref().filter(|_| self.selected_preview.textures.is_empty()) {
                        ui.label(
                            RichText::new(error)
                                .size(BODY_SIZE)
                                .color(ui.visuals().error_fg_color),
                        );
                        ui.small(
                            RichText::new(
                                "Video previews use optional FFmpeg. Image previews are built in.",
                            )
                            .size(SMALL_SIZE),
                        );
                    } else if self.selected_preview.textures.is_empty() {
                        ui.label(
                            RichText::new("Select an image or video result to render a preview")
                                .size(BODY_SIZE),
                        );
                    } else {
                        egui::ScrollArea::vertical().show(ui, |ui| {
                            for item in &self.selected_preview.textures {
                                let texture_size = item.texture.size_vec2();
                                let width = ui.available_width();
                                let height = if texture_size.x > 0.0 {
                                    width * (texture_size.y / texture_size.x)
                                } else {
                                    texture_size.y
                                };
                                ui.add(
                                    egui::Image::from_texture(&item.texture)
                                        .fit_to_exact_size(egui::vec2(width, height))
                                        .corner_radius(CornerRadius::same(8)),
                                );
                                ui.add_space(10.0);
                            }
                            if self.selected_preview.loading { ui.spinner(); }
                            if let Some(error) = &self.selected_preview.error { ui.small(error); }
                        });
                    }
                } else {
                    ui.label(
                        RichText::new(
                            "Click a result card to preview supported image and video files here.",
                        )
                        .size(BODY_SIZE),
                    );
                }
            });

        egui::CentralPanel::default()
            .frame(
                egui::Frame::new()
                    .fill(ctx.style().visuals.panel_fill)
                    .inner_margin(egui::Margin::same(12)),
            )
            .show(ctx, |ui| {
                ui.spacing_mut().item_spacing.y = 12.0;
                self.show_search_tabs(ui);
                ui.spacing_mut().item_spacing.y = 10.0;

                let active_index = self.active_tab;
                let mut search_changed = false;

                egui::Frame::new()
                    .fill(ui.visuals().faint_bg_color)
                    .corner_radius(CornerRadius::same(12))
                    .stroke(ui.visuals().widgets.noninteractive.bg_stroke)
                    .inner_margin(egui::Margin::same(12))
                    .show(ui, |ui| {
                        ui.scope(|ui| {
                            let sort_block_width = 324.0;
                            let block_spacing = 16.0;
                            let item_spacing = ui.spacing().item_spacing.x;
                            let search_label_width = 56.0;
                            let search_block_width =
                                (ui.available_width() - sort_block_width - block_spacing).max(220.0);
                            let (control_row_rect, _) = ui.allocate_exact_size(
                                egui::vec2(ui.available_width(), 32.0),
                                egui::Sense::hover(),
                            );

                            let search_label_rect = egui::Rect::from_min_size(
                                control_row_rect.min,
                                egui::vec2(search_label_width, 32.0),
                            );
                            let search_input_rect = egui::Rect::from_min_size(
                                egui::pos2(search_label_rect.max.x + item_spacing, control_row_rect.min.y),
                                egui::vec2(
                                    (search_block_width - search_label_width - item_spacing).max(120.0),
                                    32.0,
                                ),
                            );
                            let sort_label_rect = egui::Rect::from_min_size(
                                egui::pos2(search_input_rect.max.x + block_spacing, control_row_rect.min.y),
                                egui::vec2(44.0, 32.0),
                            );
                            let sort_field_rect = egui::Rect::from_min_size(
                                egui::pos2(sort_label_rect.max.x + item_spacing, control_row_rect.min.y),
                                egui::vec2(132.0, 32.0),
                            );
                            let sort_direction_rect = egui::Rect::from_min_size(
                                egui::pos2(sort_field_rect.max.x + item_spacing, control_row_rect.min.y),
                                egui::vec2(124.0, 32.0),
                            );

                            ui.scope_builder(
                                egui::UiBuilder::new()
                                    .max_rect(search_label_rect)
                                    .layout(egui::Layout::centered_and_justified(
                                        egui::Direction::LeftToRight,
                                    )),
                                |ui| {
                                    ui.label(
                                        RichText::new("Search")
                                            .strong(),
                                    );
                                },
                            );

                            let response = ui
                                .scope_builder(
                                    egui::UiBuilder::new().max_rect(search_input_rect),
                                    |ui| {
                                        ui.add_sized(
                                            [search_input_rect.width(), 32.0],
                                            egui::TextEdit::singleline(
                                                &mut self.tabs[active_index].query,
                                            )
                                            .vertical_align(egui::Align::Center)
                                            .hint_text("Name or folder search: mp4 && ytd_ || trailer"),
                                        )
                                    },
                                )
                                .inner;
                            if response.changed() {
                                self.tabs[active_index].page = 0;
                                self.tabs[active_index].title = tab_title(
                                    self.tabs[active_index].id,
                                    &self.tabs[active_index].query,
                                );
                                search_changed = true;
                            }

                            let mut sort_field =
                                self.tabs[active_index].sort_field.clone();
                            let mut sort_direction =
                                self.tabs[active_index].sort_direction.clone();

                            ui.scope_builder(
                                egui::UiBuilder::new()
                                    .max_rect(sort_label_rect)
                                    .layout(egui::Layout::centered_and_justified(
                                        egui::Direction::LeftToRight,
                                    )),
                                |ui| {
                                    ui.label(
                                        RichText::new("Sort")
                                            .strong(),
                                    );
                                },
                            );

                            ui.scope_builder(
                                egui::UiBuilder::new().max_rect(sort_field_rect),
                                |ui| {
                                    egui::ComboBox::from_id_salt("sort_field")
                                        .width(132.0)
                                        .selected_text(
                                            sort_field_label(&sort_field),
                                        )
                                        .show_ui(ui, |ui| {
                                            ui.selectable_value(
                                                &mut sort_field,
                                                SortField::Name,
                                                "Name",
                                            );
                                            ui.selectable_value(
                                                &mut sort_field,
                                                SortField::Modified,
                                                "Date",
                                            );
                                            ui.selectable_value(
                                                &mut sort_field,
                                                SortField::Size,
                                                "Size",
                                            );
                                        });
                                },
                            );

                            ui.scope_builder(
                                egui::UiBuilder::new().max_rect(sort_direction_rect),
                                |ui| {
                                    egui::ComboBox::from_id_salt("sort_direction")
                                        .width(124.0)
                                        .selected_text(
                                            sort_direction_label(&sort_direction),
                                        )
                                        .show_ui(ui, |ui| {
                                            ui.selectable_value(
                                                &mut sort_direction,
                                                SortDirection::Asc,
                                                "Ascending",
                                            );
                                            ui.selectable_value(
                                                &mut sort_direction,
                                                SortDirection::Desc,
                                                "Descending",
                                            );
                                        });
                                },
                            );

                            if sort_field != self.tabs[active_index].sort_field
                                || sort_direction != self.tabs[active_index].sort_direction
                            {
                                self.tabs[active_index].sort_field = sort_field;
                                self.tabs[active_index].sort_direction = sort_direction;
                                self.tabs[active_index].page = 0;
                                search_changed = true;
                            }
                        });
                    });

                if search_changed {
                    self.refresh_active_search();
                }

                let mut keyboard_selection_changed = false;
                if !ctx.wants_keyboard_input() {
                    let move_down = ctx.input(|input| input.key_pressed(egui::Key::ArrowDown));
                    let move_up = ctx.input(|input| input.key_pressed(egui::Key::ArrowUp));
                    if move_down {
                        self.move_result_selection(ctx, 1);
                        keyboard_selection_changed = true;
                    } else if move_up {
                        self.move_result_selection(ctx, -1);
                        keyboard_selection_changed = true;
                    }
                }

                ui.add_space(8.0);

                let total_matches = self.active_tab().total_matches;
                ui.horizontal(|ui| {
                    ui.label(
                        RichText::new("Results")
                            .strong()
                            .size(H2_SIZE),
                    );

                    if !self.active_tab().query.trim().is_empty() {
                        let total_pages = page_count(total_matches, PAGE_SIZE);
                        ui.with_layout(
                            egui::Layout::right_to_left(egui::Align::Center),
                            |ui| {
                                let next_enabled = self.active_tab().page + 1 < total_pages;
                                let next_button = egui::Button::new("Next");
                                if ui.add_enabled(next_enabled, next_button).clicked() {
                                    self.set_active_page(self.active_tab().page + 1);
                                }

                                ui.label(
                                    format!("{} total matches", total_matches),
                                );
                                ui.label(
                                    format!(
                                        "Page {} of {}",
                                        self.active_tab().page + 1,
                                        total_pages.max(1)
                                    ),
                                );

                                let previous_enabled = self.active_tab().page > 0;
                                let previous_button = egui::Button::new("Previous");
                                if ui.add_enabled(previous_enabled, previous_button).clicked() {
                                    self.set_active_page(self.active_tab().page.saturating_sub(1));
                                }
                            },
                        );
                    }
                });
                ui.separator();

                egui::ScrollArea::vertical().show_rows(
                    ui,
                    RESULT_CARD_ROW_HEIGHT,
                    self.active_tab().results.len(),
                    |ui, row_range| {
                    let mut pending_preview: Option<SearchResult> = None;
                    let results = self.active_tab().results.clone();
                    for row_index in row_range {
                        let Some(result) = results.get(row_index) else {
                            continue;
                        };
                        let preview_selected = self.selected_preview.selected_path.as_deref()
                            == Some(result.full_path.as_str());
                        let preview_supported = self.supports_preview(&result.extension);
                        let duration_label = self
                            .card_previews
                            .entries
                            .get(&result.full_path)
                            .and_then(|entry| entry.duration_seconds)
                            .map(format_duration_seconds);
                        let card_fill = if preview_selected {
                            ui.visuals().selection.bg_fill
                        } else {
                            ui.visuals().faint_bg_color
                        };
                        let card_stroke = if preview_selected {
                            ui.visuals().selection.stroke
                        } else {
                            ui.visuals().widgets.noninteractive.bg_stroke
                        };
                        let card = ui.scope_builder(
                            egui::UiBuilder::new().sense(egui::Sense::click()),
                            |ui| {
                                egui::Frame::new()
                                    .fill(card_fill)
                                    .corner_radius(CornerRadius::same(12))
                                    .stroke(card_stroke)
                                    .inner_margin(egui::Margin::same(12))
                                    .show(ui, |ui| {
                                        ui.set_min_width(ui.available_width());
                                        ui.with_layout(
                                            egui::Layout::right_to_left(egui::Align::TOP),
                                            |ui| {
                                                ui.allocate_ui_with_layout(
                                                    egui::vec2(CARD_PREVIEW_WIDTH, CARD_PREVIEW_HEIGHT),
                                                    egui::Layout::top_down(egui::Align::Center),
                                                    |ui| {
                                                        draw_card_preview(
                                                            ui,
                                                            self.card_previews
                                                                .entries
                                                                .get(&result.full_path),
                                                            preview_supported,
                                                        );
                                                    },
                                                );

                                                ui.add_space(12.0);
                                                ui.allocate_ui_with_layout(
                                                    egui::vec2(ui.available_width(), 0.0),
                                                    egui::Layout::top_down(egui::Align::Min),
                                                    |ui| {
                                                if ui
                                                    .link(
                                                        RichText::new(&result.filename)
                                                            .size(H3_SIZE)
                                                            .strong(),
                                                    )
                                                    .clicked()
                                                {
                                                    let _ = open_with_registered_app(&result.full_path);
                                                }
                                                ui.small(
                                                    RichText::new(result.full_path.as_str())
                                                        .size(SMALL_SIZE),
                                                );
                                                ui.small(
                                                    RichText::new(format!(
                                                        "{} | {} bytes | {}{}",
                                                        result.root,
                                                        format_number(result.size_bytes),
                                                        format_unix_secs(result.modified_unix_secs),
                                                        duration_label
                                                            .as_deref()
                                                            .map(|value| format!(" | {value}"))
                                                            .unwrap_or_default()
                                                    ))
                                                    .size(SMALL_SIZE),
                                                );
                                                ui.add_space(6.0);
                                                ui.horizontal(|ui| {
                                                    if ui.add(self.icons.button(Icon::Open, "Open File")).clicked() {
                                                        let _ = open_with_registered_app(&result.full_path);
                                                    }
                                                    let label = if cfg!(windows) { "Reveal in Explorer" } else { "Open Folder" };
                                                    if ui.add(self.icons.button(Icon::Reveal, label)).clicked() {
                                                        let _ = open_containing_folder(&result.full_path);
                                                    }
                                                });
                                                    },
                                                );
                                            },
                                        );
                                    });
                            },
                        );
                        let card_response = card.response;
                        if preview_supported {
                            self.ensure_card_preview_requested(result);
                        }
                        if preview_selected && keyboard_selection_changed {
                            card_response.scroll_to_me(Some(egui::Align::Center));
                        }
                        if card_response.clicked() && preview_supported {
                            pending_preview = Some(result.clone());
                        }
                        ui.add_space(8.0);
                    }

                    if let Some(result) = pending_preview {
                        self.set_preview_target(ctx, &result);
                    }

                    if !self.active_tab().query.is_empty() && self.active_tab().results.is_empty() {
                        ui.label("No matches found");
                    }
                    },
                );
            });

        if previous_tab != self.active_tab().id {
            self.cancel_selection();
        }
        self.pump_card_preview_queue(ctx);

        if self.drives_popup_open {
            let mut popup_open = self.drives_popup_open;
            egui::Window::new(LOCATIONS_LABEL)
                .open(&mut popup_open)
                .collapsible(false)
                .resizable(true)
                .default_width(460.0)
                .frame(
                    egui::Frame::new()
                        .fill(ctx.style().visuals.window_fill)
                        .corner_radius(CornerRadius::same(12))
                        .stroke(ctx.style().visuals.window_stroke)
                        .inner_margin(egui::Margin::same(12)),
                )
                .show(ctx, |ui| {
                    ui.scope(|ui| {
                        ui.label(
                            RichText::new(LOCATIONS_LABEL)
                                .strong()
                                .size(H2_SIZE),
                        );
                        ui.add_space(4.0);
                        ui.label(
                            RichText::new("Choose where to scan, then rebuild when needed.")
                                .size(BODY_SIZE),
                        );
                        ui.add_space(8.0);

                        let mut extensions_response = None;
                        let mut min_size_response = None;
                        if ui
                            .checkbox(
                                &mut self.index_all_extensions,
                                "All extensions",
                            )
                            .changed()
                        {
                            self.commit_scan_filters();
                        }
                        ui.add_space(6.0);
                        egui::Grid::new("drives_filter_grid")
                            .num_columns(2)
                            .spacing(egui::vec2(12.0, 8.0))
                            .show(ui, |ui| {
                                ui.label(
                                    RichText::new("Extensions")
                                        .size(SMALL_SIZE),
                                );
                                extensions_response = Some(ui.add_enabled(
                                    !self.index_all_extensions,
                                    egui::TextEdit::singleline(&mut self.indexed_extensions_input)
                                        .hint_text("mp4 jpg png webm ..."),
                                ));
                                ui.end_row();

                                ui.label(
                                    RichText::new("Min size (bytes)")
                                        .size(SMALL_SIZE),
                                );
                                min_size_response = Some(ui.add_sized(
                                    [140.0, 24.0],
                                    egui::TextEdit::singleline(
                                        &mut self.min_index_size_bytes_input,
                                    ),
                                ));
                                ui.end_row();
                            });

                        if let (Some(extensions_response), Some(min_size_response)) =
                            (extensions_response, min_size_response)
                        {
                            let enter_pressed =
                                ui.input(|input| input.key_pressed(egui::Key::Enter));
                            let commit_requested = extensions_response.lost_focus()
                                || min_size_response.lost_focus()
                                || (enter_pressed
                                    && (extensions_response.has_focus()
                                        || min_size_response.has_focus()));
                            if commit_requested {
                                self.commit_scan_filters();
                            }
                        }

                        ui.small(
                            RichText::new("Space-separated multimedia extensions. Turn on 'All extensions' to index everything.")
                                .size(SMALL_SIZE - 1.0),
                        );
                        ui.add_space(8.0);

                        #[cfg(not(windows))]
                        self.show_folder_input(ui);
                        egui::ScrollArea::vertical()
                            .max_height(if cfg!(windows) { 320.0 } else { 230.0 })
                            .show(ui, |ui| {
                                let available_roots = self.available_roots.clone();
                                for root in &available_roots {
                                    let root_info = self.root_scan_info.get(root);
                                    let scan_label = scan_label_for_root(root_info);
                                    let file_count_label = file_count_label_for_root(root_info);

                                    egui::Frame::new()
                                        .fill(ui.visuals().faint_bg_color)
                                        .corner_radius(CornerRadius::same(10))
                                        .stroke(ui.visuals().widgets.noninteractive.bg_stroke)
                                        .inner_margin(egui::Margin::same(10))
                                        .show(ui, |ui| {
                                            ui.set_width(ui.available_width());
                                            let mut selected = self.config.selected_roots.contains(root);
                                            if ui
                                                .checkbox(
                                                    &mut selected,
                                                    root.as_str(),
                                                )
                                                .changed()
                                            {
                                                if selected {
                                                    if !self.config.selected_roots.contains(root) {
                                                        self.config.selected_roots.push(root.clone());
                                                        self.config.selected_roots.sort();
                                                    }
                                                } else {
                                                    self.config
                                                        .selected_roots
                                                        .retain(|value| value != root);
                                                }
                                                self.save_config();
                                            }

                                            ui.small(
                                                RichText::new(scan_label.clone())
                                                    .size(SMALL_SIZE),
                                            );
                                            ui.small(
                                                RichText::new(file_count_label.clone())
                                                    .size(SMALL_SIZE),
                                            );
                                        });
                                    ui.add_space(6.0);
                                }
                            });

                        ui.add_space(8.0);
                        let button_label = if self.scan_state.is_some() {
                            "Scanning..."
                        } else if self.total_files > 0 {
                            "Rebuild Index"
                        } else {
                            "Build Index"
                        };
                        if ui
                            .add_enabled(
                                self.scan_state.is_none(),
                                egui::Button::new(
                                    RichText::new(button_label)
                                        .size(BODY_SIZE)
                                        .strong(),
                                )
                                .min_size(egui::vec2(140.0, 34.0)),
                            )
                            .clicked()
                        {
                            self.start_scan();
                        }
                        self.show_scan_progress(ui);
                        if self.index_is_partial {
                            ui.add_space(8.0);
                            ui.colored_label(
                                ui.visuals().warn_fg_color,
                                "Warning: this index is partial. Rebuild the index to include all selected files.",
                            );
                        }
                    });
                });
            self.drives_popup_open = popup_open;
        }

        if self.options_popup_open {
            let mut popup_open = self.options_popup_open;
            egui::Window::new("Options")
                .open(&mut popup_open)
                .collapsible(false)
                .resizable(true)
                .default_width(620.0)
                .frame(
                    egui::Frame::new()
                        .fill(ctx.style().visuals.window_fill)
                        .corner_radius(CornerRadius::same(12))
                        .stroke(ctx.style().visuals.window_stroke)
                        .inner_margin(egui::Margin::same(12)),
                )
                .show(ctx, |ui| {
                    ui.scope(|ui| {
                        ui.label(
                            RichText::new("Options")
                                .strong()
                                .size(H2_SIZE),
                        );
                        ui.add_space(4.0);
                        ui.label(
                            RichText::new("Video previews · evenly spaced across the video")
                                .size(BODY_SIZE),
                        );
                        ui.add_space(10.0);

                        let mut thumbs_response = None;
                        let mut image_extensions_response = None;
                        let mut video_extensions_response = None;
                        egui::Grid::new("options_ffmpeg_grid")
                            .num_columns(2)
                            .spacing(egui::vec2(12.0, 8.0))
                            .show(ui, |ui| {
                                ui.label(
                                    RichText::new("Max images (1–60)")
                                        .size(SMALL_SIZE - 1.0),
                                );
                                thumbs_response = Some(ui.add_sized(
                                    [56.0, 20.0],
                                    egui::TextEdit::singleline(
                                        &mut self.ffmpeg_thumbnail_count_input,
                                    ),
                                ));
                                ui.end_row();

                                ui.label(
                                    RichText::new("Image preview extensions")
                                        .size(SMALL_SIZE - 1.0),
                                );
                                image_extensions_response = Some(ui.add_sized(
                                    [280.0, 20.0],
                                    egui::TextEdit::singleline(
                                        &mut self.preview_image_extensions_input,
                                    )
                                    .hint_text("png jpg jpeg bmp gif webp tif tiff"),
                                ));
                                ui.end_row();

                                ui.label(
                                    RichText::new("Video preview extensions")
                                        .size(SMALL_SIZE - 1.0),
                                );
                                video_extensions_response = Some(ui.add_sized(
                                    [280.0, 20.0],
                                    egui::TextEdit::singleline(
                                        &mut self.preview_video_extensions_input,
                                    )
                                    .hint_text("mp4 mkv avi mov webm wmv m4v mpg mpeg"),
                                ));
                                ui.end_row();
                            });

                        if let (
                            Some(thumbs_response),
                            Some(image_extensions_response),
                            Some(video_extensions_response),
                        ) = (
                            thumbs_response,
                            image_extensions_response,
                            video_extensions_response,
                        )
                        {
                            let enter_pressed =
                                ui.input(|input| input.key_pressed(egui::Key::Enter));
                            let commit_requested = thumbs_response.lost_focus()
                                || image_extensions_response.lost_focus()
                                || video_extensions_response.lost_focus()
                                || (enter_pressed
                                    && (thumbs_response.has_focus()
                                        || image_extensions_response.has_focus()
                                        || video_extensions_response.has_focus()));
                            if commit_requested {
                                self.commit_ffmpeg_preview_settings(ctx);
                                self.commit_preview_extension_settings(ctx);
                            }
                        }

                        ui.separator();
                        ui.heading("Storage");
                        ui.label(format!(
                            "Index database: {} (includes SQLite journal files)",
                            format_storage_size(self.storage_usage.database_bytes)
                        ));
                        ui.add(egui::Label::new(self.db_path_label.as_str()).wrap());
                        if ui.button("Copy database path").clicked() {
                            ui.ctx().copy_text(self.db_path_label.clone());
                        }
                        ui.add_space(8.0);
                        let cache_path = preview_cache_root().display().to_string();
                        ui.label(format!(
                            "Video preview cache: {}",
                            format_storage_size(self.storage_usage.preview_bytes)
                        ));
                        ui.add(egui::Label::new(cache_path.as_str()).wrap());
                        if ui.button("Copy cache path").clicked() {
                            ui.ctx().copy_text(cache_path);
                        }
                        ui.add_space(8.0);
                        ui.horizontal(|ui| {
                            if ui.button("Clear preview cache").clicked() {
                                self.clear_preview_cache();
                            }
                            if ui.add_enabled(
                                self.scan_state.is_none(),
                                egui::Button::new("Clear index data…"),
                            ).clicked() {
                                self.clear_index_confirmation_open = true;
                            }
                        });
                        ui.label(self.status.as_str());
                    });
                });
            self.options_popup_open = popup_open;
        }

        if self.clear_index_confirmation_open {
            egui::Window::new("Clear index data?")
                .collapsible(false)
                .resizable(false)
                .show(ctx, |ui| {
                    ui.label("Remove indexed file records? Settings and favorites will remain.");
                    ui.horizontal(|ui| {
                        if ui.button("Cancel").clicked() {
                            self.clear_index_confirmation_open = false;
                        }
                        if ui.add_enabled(
                            self.scan_state.is_none(),
                            egui::Button::new("Clear index data"),
                        ).clicked() {
                            self.clear_index_data();
                            self.clear_index_confirmation_open = false;
                        }
                    });
                });
        }

        if self.favorites_popup_open {
            let mut popup_open = self.favorites_popup_open;
            let filter = self.favorites_filter.to_lowercase();
            let filtered_favorites: Vec<FavoriteSearch> = self
                .config
                .favorites
                .iter()
                .filter(|favorite| {
                    filter.is_empty() || favorite.name.to_lowercase().contains(&filter)
                })
                .cloned()
                .collect();
            let mut favorite_to_open: Option<FavoriteSearch> = None;

            egui::Window::new("Favorite Searches")
                .open(&mut popup_open)
                .collapsible(false)
                .resizable(true)
                .default_width(420.0)
                .frame(
                    egui::Frame::new()
                        .fill(ctx.style().visuals.window_fill)
                        .corner_radius(CornerRadius::same(12))
                        .stroke(ctx.style().visuals.window_stroke)
                        .inner_margin(egui::Margin::same(12)),
                )
                .show(ctx, |ui| {
                    ui.scope(|ui| {
                        ui.label(
                            RichText::new("Favorite Searches")
                                .strong()
                                .size(H2_SIZE),
                        );
                        ui.add_space(4.0);
                        ui.label(
                            RichText::new("Filter favorites by name:")
                                .size(BODY_SIZE),
                        );
                        ui.add(
                            egui::TextEdit::singleline(&mut self.favorites_filter)
                                .hint_text("Start typing a favorite name..."),
                        );
                        ui.add_space(8.0);

                        if filtered_favorites.is_empty() {
                            ui.label(
                                RichText::new(if self.config.favorites.is_empty() {
                                    "Double-click a search tab to save it here."
                                } else {
                                    "No favorites match the current filter"
                                })
                                    .size(BODY_SIZE),
                            );
                        } else {
                            egui::ScrollArea::vertical()
                                .max_height(320.0)
                                .show(ui, |ui| {
                                    for favorite in &filtered_favorites {
                                        let label = format!(
                                            "{} [{} {}]",
                                            favorite.name,
                                            sort_field_label(&favorite.sort_field),
                                            sort_direction_label(&favorite.sort_direction)
                                        );
                                        if ui.add_sized(
                                            [ui.available_width(), 34.0],
                                            egui::Button::new(RichText::new(label).size(BODY_SIZE)),
                                        ).clicked() {
                                            favorite_to_open = Some(favorite.clone());
                                        }
                                    }
                                });
                        }
                    });
                });

            self.favorites_popup_open = popup_open;
            if let Some(favorite) = favorite_to_open {
                self.open_favorite(&favorite);
            }
        }
    }

    fn on_exit(&mut self, _gl: Option<&eframe::glow::Context>) {
        self.clear_card_previews();
        self.stop_selected_preview_workers();
        for worker in self.card_previews.workers.drain(..) {
            let _ = worker.join();
        }
    }
}

impl SearchTab {
    fn new(id: usize) -> Self {
        Self {
            id,
            title: tab_title(id, ""),
            query: String::new(),
            results: Vec::new(),
            page: 0,
            total_matches: 0,
            sort_field: SortField::Size,
            sort_direction: SortDirection::Desc,
        }
    }

    fn from_favorite(id: usize, favorite: &FavoriteSearch) -> Self {
        Self {
            id,
            title: tab_title(id, &favorite.query),
            query: favorite.query.clone(),
            results: Vec::new(),
            page: 0,
            total_matches: 0,
            sort_field: favorite.sort_field.clone(),
            sort_direction: favorite.sort_direction.clone(),
        }
    }
}

fn sanitize_export_name(value: &str) -> String {
    let sanitized: String = value
        .chars()
        .map(|ch| {
            if ch.is_ascii_alphanumeric() {
                ch
            } else {
                '-'
            }
        })
        .collect();
    sanitized
        .trim_matches('-')
        .chars()
        .take(48)
        .collect::<String>()
        .if_empty_then("search-results")
}

trait IfEmptyThen {
    fn if_empty_then(self, fallback: &str) -> String;
}

impl IfEmptyThen for String {
    fn if_empty_then(self, fallback: &str) -> String {
        if self.is_empty() {
            fallback.to_string()
        } else {
            self
        }
    }
}

fn normalized_extension_filter_text(raw: &str) -> String {
    let mut extensions = raw
        .split_whitespace()
        .map(|item| item.trim().trim_start_matches('.').to_ascii_lowercase())
        .filter(|item| !item.is_empty())
        .collect::<Vec<_>>();
    extensions.sort();
    extensions.dedup();
    extensions.join(" ")
}

fn parse_extension_filter(raw: &str) -> std::collections::HashSet<String> {
    raw.split_whitespace()
        .map(|item| item.trim().trim_start_matches('.').to_ascii_lowercase())
        .filter(|item| !item.is_empty())
        .collect()
}

fn tab_title(id: usize, query: &str) -> String {
    let trimmed = query.trim();
    if trimmed.is_empty() {
        format!("Search {id}")
    } else {
        trimmed.chars().take(18).collect()
    }
}

fn sort_field_label(value: &SortField) -> &'static str {
    match value {
        SortField::Name => "Name",
        SortField::Modified => "Date",
        SortField::Size => "Size",
    }
}

fn sort_direction_label(value: &SortDirection) -> &'static str {
    match value {
        SortDirection::Asc => "Asc",
        SortDirection::Desc => "Desc",
    }
}

#[cfg(windows)]
fn open_containing_folder(path: &str) -> Result<()> {
    Command::new("explorer.exe")
        .arg("/select,")
        .arg(path)
        .spawn()?;
    Ok(())
}

#[cfg(windows)]
fn open_with_registered_app(path: &str) -> Result<()> {
    Command::new("rundll32.exe")
        .arg("url.dll,FileProtocolHandler")
        .arg(path)
        .spawn()?;
    Ok(())
}

fn format_last_scan(value: Option<i64>) -> String {
    value
        .map(format_unix_secs)
        .unwrap_or_else(|| "Never".to_string())
}

fn format_unix_secs(value: i64) -> String {
    if value <= 0 {
        return "Unknown".to_string();
    }

    let Some(utc_time) = DateTime::<Utc>::from_timestamp(value, 0) else {
        return "Unknown".to_string();
    };
    let local_time: DateTime<Local> = utc_time.with_timezone(&Local);
    local_time.format("%Y-%m-%d %I:%M %p").to_string()
}

fn format_duration_seconds(value: u64) -> String {
    let hours = value / 3600;
    let minutes = (value % 3600) / 60;
    let seconds = value % 60;
    if hours > 0 {
        format!("{hours}:{minutes:02}:{seconds:02}")
    } else {
        format!("{minutes}:{seconds:02}")
    }
}

fn page_count(total_matches: i64, page_size: usize) -> usize {
    if total_matches <= 0 {
        return 0;
    }

    (total_matches as usize).div_ceil(page_size)
}

fn map_root_scan_info(items: Vec<RootScanInfo>) -> HashMap<String, RootScanInfo> {
    items
        .into_iter()
        .map(|item| (item.root_path.clone(), item))
        .collect()
}

fn scan_label_for_root(info: Option<&RootScanInfo>) -> String {
    info.map(|value| format!("Last scan: {}", format_unix_secs(value.last_scan_unix_secs)))
        .unwrap_or_else(|| "Last scan: Never".to_string())
}

fn file_count_label_for_root(info: Option<&RootScanInfo>) -> String {
    info.map(|value| format!("Indexed files: {}", format_number(value.file_count)))
        .unwrap_or_else(|| "Indexed files: 0".to_string())
}

fn draw_card_preview(
    ui: &mut egui::Ui,
    preview: Option<&CardPreviewEntry>,
    preview_supported: bool,
) {
    egui::Frame::new()
        .fill(ui.visuals().extreme_bg_color)
        .corner_radius(CornerRadius::same(10))
        .stroke(ui.visuals().widgets.noninteractive.bg_stroke)
        .inner_margin(egui::Margin::same(0))
        .show(ui, |ui| {
            ui.set_min_size(egui::vec2(CARD_PREVIEW_WIDTH, CARD_PREVIEW_HEIGHT));

            if !preview_supported {
                ui.centered_and_justified(|ui| {
                    ui.label(
                        RichText::new("No preview")
                            .size(SMALL_SIZE),
                    );
                });
                return;
            }

            let Some(preview) = preview else {
                ui.centered_and_justified(|ui| {
                    ui.spinner();
                });
                return;
            };

            if preview.loading {
                ui.centered_and_justified(|ui| {
                    ui.spinner();
                });
            } else if preview.error.is_some() {
                ui.centered_and_justified(|ui| {
                    ui.label(
                        RichText::new("Preview unavailable")
                            .size(SMALL_SIZE)
                            .color(ui.visuals().error_fg_color),
                    );
                });
            } else if let Some(texture) = &preview.texture {
                ui.centered_and_justified(|ui| {
                    ui.add(
                        egui::Image::from_texture(texture)
                            .max_width(CARD_PREVIEW_WIDTH)
                            .max_height(CARD_PREVIEW_HEIGHT)
                            .corner_radius(CornerRadius::same(10)),
                    );
                });
            }
        });
}

fn render_image_preview(path: &str) -> Result<CardPreviewPixels> {
    let image = ImageReader::open(path)?.decode()?;
    let rgba = if image.width() > 1600 || image.height() > 1600 {
        image.thumbnail(1600, 1600).into_rgba8()
    } else {
        image.into_rgba8()
    };
    Ok(CardPreviewPixels {
        size: [rgba.width() as usize, rgba.height() as usize],
        rgba: rgba.into_raw(),
    })
}

fn render_image_preview_pixels(path: &str, extension: &str) -> Result<CardPreviewPixels> {
    if extension == "bmp" {
        let image = image::load_from_memory(&fs::read(path)?)?.to_rgba8();
        let (width, height) = image.dimensions();
        return Ok(CardPreviewPixels {
            size: [width as usize, height as usize],
            rgba: image.into_raw(),
        });
    }

    let mut image = ImageReader::open(path)?.decode()?;
    let (width, height) = image.dimensions();
    if width > CARD_PREVIEW_WIDTH as u32 * 2 || height > CARD_PREVIEW_HEIGHT as u32 * 2 {
        image = DynamicImage::ImageRgba8(
            image
                .thumbnail(CARD_PREVIEW_WIDTH as u32 * 2, CARD_PREVIEW_HEIGHT as u32 * 2)
                .to_rgba8(),
        );
    }

    let rgba = image.to_rgba8();
    let (width, height) = rgba.dimensions();
    Ok(CardPreviewPixels {
        size: [width as usize, height as usize],
        rgba: rgba.into_raw(),
    })
}

fn ensure_preview_active(cancel: &AtomicBool) -> Result<()> {
    if cancel.load(Ordering::Relaxed) {
        anyhow::bail!("preview cancelled")
    }
    Ok(())
}

#[cfg(windows)]
fn app_temp_root() -> std::path::PathBuf {
    if let Ok(current_exe) = env::current_exe() {
        if let Some(exe_dir) = current_exe.parent() {
            return exe_dir.join(".tmp");
        }
    }

    env::current_dir()
        .unwrap_or_else(|_| std::path::PathBuf::from("."))
        .join(".tmp")
}

fn preview_cache_root() -> std::path::PathBuf {
    app_temp_root().join("file_indexer_previews")
}

fn measure_storage_usage(db_path: &Path) -> StorageUsage {
    let database_bytes = [
        db_path.to_path_buf(),
        PathBuf::from(format!("{}-wal", db_path.display())),
        PathBuf::from(format!("{}-shm", db_path.display())),
    ]
    .into_iter()
    .filter_map(|path| fs::metadata(path).ok().map(|metadata| metadata.len()))
    .fold(0_u64, u64::saturating_add);
    let preview_bytes = WalkDir::new(preview_cache_root())
        .into_iter()
        .filter_map(Result::ok)
        .filter(|entry| entry.file_type().is_file())
        .filter_map(|entry| entry.metadata().ok().map(|metadata| metadata.len()))
        .fold(0_u64, u64::saturating_add);
    StorageUsage { database_bytes, preview_bytes }
}

fn format_storage_size(bytes: u64) -> String {
    if bytes < 1024 {
        format!("{bytes} B")
    } else if bytes < 1024 * 1024 {
        format!("{:.1} KiB", bytes as f64 / 1024.0)
    } else if bytes < 1024 * 1024 * 1024 {
        format!("{:.1} MiB", bytes as f64 / (1024.0 * 1024.0))
    } else {
        format!("{:.1} GiB", bytes as f64 / (1024.0 * 1024.0 * 1024.0))
    }
}

#[cfg(windows)]
fn media_tool_candidates(name: &str) -> Vec<std::path::PathBuf> {
    let exe_name = format!("{name}.exe");
    let mut candidates = Vec::new();

    if let Ok(current_exe) = env::current_exe() {
        if let Some(exe_dir) = current_exe.parent() {
            candidates.push(exe_dir.join(&exe_name));
            candidates.push(exe_dir.join("tools").join("ffmpeg").join(&exe_name));
            candidates.push(exe_dir.join("ffmpeg").join(&exe_name));
            if let Some(parent_dir) = exe_dir.parent() {
                candidates.push(parent_dir.join("tools").join("ffmpeg").join(&exe_name));
            }
        }
    }


    candidates
}

#[cfg(windows)]
fn load_media_duration_seconds(path: &str) -> Option<u64> {
    let mut wide: Vec<u16> = std::ffi::OsStr::new(path).encode_wide().collect();
    wide.push(0);

    unsafe {
        let com_init = CoInitializeEx(None, COINIT_APARTMENTTHREADED).is_ok();
        let result = (|| {
            let shell_item: IShellItem2 =
                SHCreateItemFromParsingName(PCWSTR(wide.as_ptr()), None).ok()?;
            let duration_100ns = shell_item.GetUInt64(&PKEY_MEDIA_DURATION).ok()?;
            (duration_100ns > 0).then(|| duration_100ns.div_ceil(10_000_000))
        })();
        if com_init {
            CoUninitialize();
        }
        result
    }
}

#[cfg(windows)]
fn render_video_preview_pixels(path: &str) -> Result<CardPreviewPixels> {
    let mut wide: Vec<u16> = std::ffi::OsStr::new(path).encode_wide().collect();
    wide.push(0);

    unsafe {
        let com_init = CoInitializeEx(None, COINIT_APARTMENTTHREADED).is_ok();
        let shell_item: IShellItemImageFactory =
            SHCreateItemFromParsingName(PCWSTR(wide.as_ptr()), None)?;
        let bitmap: HBITMAP = shell_item.GetImage(
            SIZE {
                cx: CARD_PREVIEW_WIDTH as i32,
                cy: CARD_PREVIEW_HEIGHT as i32,
            },
            SIIGBF_THUMBNAILONLY | SIIGBF_BIGGERSIZEOK | SIIGBF_RESIZETOFIT,
        )?;

        let result = hbitmap_to_card_preview_pixels(bitmap);
        let _ = DeleteObject(bitmap.into());
        if com_init {
            CoUninitialize();
        }
        result
    }
}

#[cfg(windows)]
fn hbitmap_to_card_preview_pixels(bitmap: HBITMAP) -> Result<CardPreviewPixels> {
    unsafe {
        let mut info = BITMAP::default();
        let object_size = i32::try_from(size_of::<BITMAP>())?;
        if GetObjectW(bitmap.into(), object_size, Some((&mut info as *mut BITMAP).cast::<c_void>())) == 0 {
            anyhow::bail!("GetObjectW failed for Windows preview bitmap")
        }

        let width = info.bmWidth;
        let height = info.bmHeight;
        if width <= 0 || height <= 0 {
            anyhow::bail!("Windows preview returned invalid bitmap dimensions")
        }

        let mut bitmap_info = BITMAPINFO::default();
        bitmap_info.bmiHeader = BITMAPINFOHEADER {
            biSize: u32::try_from(size_of::<BITMAPINFOHEADER>())?,
            biWidth: width,
            biHeight: -height,
            biPlanes: 1,
            biBitCount: 32,
            biCompression: BI_RGB.0,
            ..Default::default()
        };

        let mut bgra = vec![0_u8; usize::try_from(width * height * 4)?];
        let screen_dc = windows::Win32::Graphics::Gdi::GetDC(None);
        let memory_dc = CreateCompatibleDC(Some(screen_dc));
        let scan_lines = GetDIBits(
            memory_dc,
            bitmap,
            0,
            height as u32,
            Some(bgra.as_mut_ptr().cast::<c_void>()),
            &mut bitmap_info,
            DIB_RGB_COLORS,
        );
        let _ = DeleteDC(memory_dc);
        let _ = ReleaseDC(None, screen_dc);
        if scan_lines == 0 {
            anyhow::bail!("GetDIBits failed for Windows preview bitmap")
        }

        let mut rgba = bgra;
        for pixel in rgba.chunks_exact_mut(4) {
            pixel.swap(0, 2);
        }

        Ok(CardPreviewPixels {
            size: [width as usize, height as usize],
            rgba,
        })
    }
}

fn configure_theme(ctx: &egui::Context) {
    ctx.all_styles_mut(|style| {
        style.spacing.item_spacing = Vec2::new(10.0, 10.0);
        style.spacing.button_padding = Vec2::new(12.0, 8.0);
        style.spacing.menu_margin = egui::Margin::same(10);
        style.spacing.indent = 18.0;
        style.text_styles = [
            (
                egui::TextStyle::Heading,
                egui::FontId::new(H1_SIZE, egui::FontFamily::Proportional),
            ),
            (
                egui::TextStyle::Body,
                egui::FontId::new(BODY_SIZE, egui::FontFamily::Proportional),
            ),
            (
                egui::TextStyle::Button,
                egui::FontId::new(BODY_SIZE, egui::FontFamily::Proportional),
            ),
            (
                egui::TextStyle::Small,
                egui::FontId::new(SMALL_SIZE, egui::FontFamily::Proportional),
            ),
            (
                egui::TextStyle::Monospace,
                egui::FontId::new(BODY_SIZE, egui::FontFamily::Monospace),
            ),
        ]
        .into();
        style.visuals.window_corner_radius = CornerRadius::same(14);
        style.visuals.menu_corner_radius = CornerRadius::same(12);
        style.visuals.widgets.inactive.corner_radius = CornerRadius::same(10);
        style.visuals.widgets.hovered.corner_radius = CornerRadius::same(10);
        style.visuals.widgets.active.corner_radius = CornerRadius::same(10);
        style.visuals.widgets.open.corner_radius = CornerRadius::same(10);
    });
}

fn format_number(value: i64) -> String {
    let negative = value < 0;
    let digits = value.abs().to_string();
    let mut out = String::new();
    for (index, ch) in digits.chars().rev().enumerate() {
        if index > 0 && index % 3 == 0 {
            out.push(',');
        }
        out.push(ch);
    }
    let formatted: String = out.chars().rev().collect();
    if negative {
        format!("-{formatted}")
    } else {
        formatted
    }
}

#[cfg(test)]
mod recent_preview_tests {
    use super::*;

    fn key(index: usize, max: usize) -> video::CacheKey {
        video::CacheKey(PathBuf::from(format!("video-{index}")), max)
    }

    #[test]
    fn recent_hits_reuse_textures_and_update_eviction_order() {
        let ctx = egui::Context::default();
        let mut cache = RecentPreviews::default();
        let pixels = egui::ColorImage::new([2, 2], vec![egui::Color32::WHITE; 4]);
        let mut frames = vec![PreviewTexture {
            texture: ctx.load_texture("example", pixels, Default::default()),
        }];
        for index in 0..16 {
            cache.finish(key(index, 10), &mut frames);
        }
        let mut hit = Vec::new();
        cache.finish(key(0, 10), &mut hit);
        assert_eq!(hit[0].texture.id(), frames[0].texture.id());
        cache.finish(key(16, 10), &mut frames);
        assert!(cache.keys().contains(&key(0, 10)));
        assert!(!cache.keys().contains(&key(1, 10)));
        assert!(!cache.keys().contains(&key(0, 5)));
        assert_eq!(cache.bytes, 16 * 2 * 2 * 4);
        let image = egui::ColorImage::new([440, 440], vec![egui::Color32::WHITE; 440 * 440]);
        let texture = ctx.load_texture("large", image, Default::default());
        let mut large = vec![PreviewTexture { texture }; 60];
        cache.finish(key(17, 60), &mut large);
        assert!(!cache.keys().contains(&key(17, 60)));
        large.truncate(30);
        cache.finish(key(18, 30), &mut large);
        cache.finish(key(19, 30), &mut large);
        assert_eq!(cache.keys(), vec![key(19, 30)]);
        assert!(cache.bytes <= RecentPreviews::LIMIT);
    }
}
