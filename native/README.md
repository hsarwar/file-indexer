# Automatic single-open previews

Start File Indexer normally. The first selected video triggers discovery on a preview worker. Windows uses the companion DLL beside the executable. Linux tries the packaged bridges in decreasing major version order. The bridge validates the runtime versions of libavformat, libavcodec, libavutil and libswscale before use. A failed load falls through to the next candidate. Use trusted media and libraries because the native decoder runs inside the application process.

Only the selected video panel uses the experiment. A selection opens one demuxer and decoder and seeks within that session for the duration of the job, including retries. Its cached JPEGs are in a separate `native-v1` folder. A fully cached selection needs no decoder. Keyframe samples can be earlier than the midpoint but stay within the intended section on standard timestamped media. Short sections and retries decode to the target. Use `--debug` at launch to enable session and frame diagnostics on standard error. Rebuild older bridges to use runtime log control. The application handles detection directly.

The CLI handles missing libraries, unsupported inputs (including display rotation) and failed native reads when available. Cards retain their existing thumbnail and duration code. Indexing, search and startup require no FFmpeg installation. A missing library is remembered until restart.

## Build on Windows x64

Use a matching FFmpeg 8.1 shared development kit with headers, import libraries and DLLs. From an x64 Visual Studio developer prompt at the repository root, set `FFMPEG_SDK` to the SDK directory and run

```bat
cargo build --locked --release
cl /nologo /std:c11 /O2 /MT /LD /I"%FFMPEG_SDK%\include" native\preview.c /link /out:target\release\file-indexer-av.dll /libpath:"%FFMPEG_SDK%\lib" avformat.lib avcodec.lib avutil.lib swscale.lib
set "FILE_INDEXER_AV_DIR=%FFMPEG_SDK%\bin"
target\release\file-indexer.exe
```

The DLL directory must contain avformat-62, avcodec-62, avutil-60, swscale-9 and their dependencies. For a portable package distribute the EXE and bridge DLL together. Without `FILE_INDEXER_AV_DIR`, discovery checks the bridge directory, its `tools\ffmpeg` and `ffmpeg` subdirectories, then `%ProgramFiles%\FFmpeg\bin` and `%ProgramFiles%\Blender Foundation\Blender *\blender.shared`. An explicit directory overrides discovery.

## Build on Linux

With a compatible FFmpeg development installation and pkg-config, run

```sh
cargo build --locked --release
cc -std=c11 -O2 -fPIC -shared native/preview.c -o target/release/libfile-indexer-av.so $(pkg-config --cflags --libs libavformat libavcodec libavutil libswscale)
export FILE_INDEXER_PREVIEW_LIB="$PWD/target/release/libfile-indexer-av.so"
./target/release/file-indexer
```

For Debian packages install each bridge as `/usr/lib/file-indexer/preview-<major>.so` using the libavformat major number (62, 61, 60 or 58). Build each against its matching headers and libraries. Only `/usr/bin/file-indexer` is needed as an entry point.

The Windows bridge was tested with FFmpeg 8.1. The Ubuntu trial decoded media with libavformat.so.58 before the alignment change. Rebuild the bridge separately from Cargo to pick up changes to the scaler. Its RGB destination uses a 64-byte aligned base and row stride. The bridge copies only visible pixels back to the packed v1 output buffer.

To check the scaler, select a trusted, uncached video with the native bridge enabled. A cache hit bypasses scaling. With `--debug` enabled, look for target and actual timestamps and check for alignment warnings on stderr.

## Verify or disable

With the above variables set and an FFmpeg CLI with lavfi and MPEG-4 encoding on PATH, run `cargo test --release --locked --bin file-indexer -- --include-ignored`. The native integration test generates a two-color clip, seeks forward and backward, and checks cancellation. Normal tests do not require FFmpeg.

Set `FILE_INDEXER_PREVIEW_LIB=off` to disable native decoding. An absolute bridge path overrides automatic selection. Unset it and restart to restore automatic detection. No index rebuild or database migration is required.
