# File Indexer

File Indexer is a Windows and Ubuntu desktop app for finding files quickly by name or folder path. It is built for large local file collections where manual folder browsing is slow.

## Why Use It

- Index folders once, then search filenames much faster than browsing folders manually.
- Narrow results with boolean filename search using `&&` and `||`.
- Preview images and videos directly inside the app.
- Move through results with the keyboard and export matching files to `.m3u`.
- Uses a minimum supported window size of `1280x800` to keep the UI usable.

## Features

- Fast local filename indexing
- Boolean filename search
- Folder-path search
- Inline thumbnails on search result cards
- Built-in image previews and optional FFmpeg video previews
- Result-card navigation with `Up` / `Down`
- M3U export for current search results
- Windows executable icon embedded into the app

## Search Syntax

Search matches against filename and folder path.

- `mp4 && unforgiven`
  Matches filenames containing both `mp4` and `unforgiven`
- `ytd_ || trailer`
  Matches filenames containing either `ytd_` or `trailer`

`&&` acts as AND. `||` acts as OR.

## Video previews

Indexing, search, favorites, playlist export and image previews work without FFmpeg or FFprobe. Install the optional tools for full video support. Restart File Indexer after installing them.

**Options → Max images** sets an upper limit from 1 to 60. The default is 10. Existing saved counts are retained. The old interval setting is ignored. File Indexer samples the midpoint of each equal section of the video. For ten images that is 5%, 15%, …, 95%. Short clips use fewer sections. If duration is unavailable, the app tries a single preview near the beginning.

Visible result cards first use a native Windows thumbnail when available, then try embedded cover art and finally a video frame. The preview panel automatically tries to open a video once and seek through it using compatible FFmpeg libraries. When native decoding is unavailable, it uses one FFmpeg process per batch of up to ten uncached frames. Each timestamp uses a separate input seek. Frames appear in order as they become available. Failed or dark frames may require an extra process for a retry. Long sections favor a fast seek to a nearby keyframe. Very dark or repeated keyframes trigger a more precise seek. Sections with no visible image can be skipped.

Scrolling past a card or changing the selection cancels pending video work. File Indexer caches metadata, artwork and individual completed frames so returning to a video can reuse partial results. Cached panel images skip the 120 ms delay used before starting extraction. The panel also keeps textures for up to 16 recent videos within an estimated 32 MiB budget. Reuse depends on the video path, file size, modification time and requested image count. Clearing the preview cache in **Options** removes both saved images and recent textures.

## Troubleshooting

Launch from a terminal with `file-indexer --debug` (Windows PowerShell: `.\file-indexer.exe --debug`). Select an uncached video to see which decoder was used. To force the command-line fallback, set `FILE_INDEXER_PREVIEW_LIB=off` before starting File Indexer. Normal launches suppress preview traces and FFmpeg messages. The debug flag applies to one run and leaves the usual in-app error messages in place.

Diagnostics go to standard error and include scan and preview timings, memory and disk cache activity, and decoder errors. File Indexer does not create log files. Terminal output may include private paths, so review it before sharing.

## Export M3U

Choose **Export M3U…** to export all matches in the active search, in the current sort order. Select a folder with **Browse…** or paste its absolute path. Edit the suggested search-and-date filename if needed, then choose **Save**. The app remembers the last successful destination for this session and asks before replacing a playlist.

## Folders

Choose **Folders** on Windows or Linux. Browse for a directory or paste an absolute path such as `D:\Movies`, `D:\`, `\\NAS\Media` or `/mnt/media`. On Linux the picker uses Zenity or KDialog when installed. Typing a path works independently.

- **Add folder** saves a location without scanning. **Scan** indexes that folder and its subfolders. **Rescan** refreshes it. **Scan all** updates all saved folders. There is no background monitoring.
- An existing path highlights its row. Enter a directory inside an indexed folder to use **Rescan subfolder**. Adding a parent asks before combining its saved children. Their records remain searchable until the parent is scanned.
- **Remove** forgets the folder and its index entries after confirmation. Files on disk are untouched. Use **Scan filters** to change the global extension and size rules for future scans.
- Cancelling before commit preserves the previous index. Unavailable folders retain their existing results. On upgrade, previously selected and indexed locations appear as folders.

## Ubuntu Desktop

The amd64 package targets Ubuntu 22.04 or newer on Intel and AMD PCs. From the folder containing the downloaded package, run

```sh
sudo apt install ./file-indexer_0.1.19-1_amd64.deb
file-indexer --version
file-indexer
```

You can also launch **File Indexer** from Applications. Both methods automatically try the installed bridges in `/usr/lib/file-indexer` for FFmpeg 8, 7, 6 and 4.4. No second launcher is required. The default filters select media files of at least 8192 bytes. To include all files, check **All extensions** and set the minimum size to 0.

The Ubuntu package recommends `ffmpeg`. To omit recommended packages, use `sudo apt install --no-install-recommends ./file-indexer_0.1.19-1_amd64.deb`. The app uses `xdg-open` to open files and folders. Install `ffmpeg` for video thumbnails, duration and previews. The database defaults to `~/.local/share/file-indexer/index.sqlite3` and previews to `~/.cache/file-indexer/file_indexer_previews`.

### Build from source on Ubuntu

With a recent stable Rust toolchain that supports edition 2024, run

```sh
sudo apt install build-essential pkg-config libgl1 libegl1 libxkbcommon-x11-0 libxi6 libxcursor1 libxrandr2 libwayland-client0 xdg-utils
cargo test --locked
cargo build --release --locked
./target/release/file-indexer
```

## Windows build

Debug build:

```powershell
cargo build
```

Release build:

```powershell
cargo build --release
```

Output binaries:

- `target\debug\file-indexer.exe`
- `target\release\file-indexer.exe`

## Run

```powershell
cargo run
```

Or launch the built executable directly.

## Display

The app expects a minimum window resolution of `1280x800`. It is designed to start large on launch so the result cards and controls do not overlap.

The version, indexed count, and last scan appear under File Indexer. Double-click a search tab to add it to Favorites or remove it. A star in the top-left corner of a tab marks a saved search. Use Favorites to reopen a saved search. The sun, moon, and monitor buttons select Light, Dark, and System themes. System follows the desktop theme preference where supported.

## Windows FFmpeg Preview

Extract the Windows ZIP into a trusted folder. Keep `file-indexer-av.dll` beside `file-indexer.exe` and run the EXE. The app looks for FFmpeg 8 shared libraries beside the EXE, under `tools\ffmpeg` or `ffmpeg`, and in supported FFmpeg or Blender installations under Program Files. The ZIP contains the bridge, not the FFmpeg libraries. See [native preview builds](native/README.md) for details.

For thumbnails, metadata and the command-line fallback, put `ffmpeg.exe` and `ffprobe.exe` in one of these locations.

- same folder as the executable
- `tools\ffmpeg\ffmpeg.exe`
- `ffmpeg\ffmpeg.exe`

The app also checks `PATH` for each tool.

Detailed video preview frames are cached in `.tmp\file_indexer_previews` next to the executable and reused across launches. Cache keys include the path, size, modification time and requested sampling position. Frames are saved as JPEGs up to 440 pixels on the long side.

The top bar shows combined storage usage. Options shows the exact database and preview cache paths, their sizes, and controls to clear either one. Clearing index data keeps app settings and favorites.

## Tech Stack

- Rust
- `eframe` / `egui`
- SQLite via `rusqlite`
- Windows shell APIs or Linux desktop utilities
