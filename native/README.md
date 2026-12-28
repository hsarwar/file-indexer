# Experimental single-open previews

The default path remains the batched FFmpeg command. To opt in, set `FILE_INDEXER_PREVIEW_LIB` to the absolute path of a trusted build of `preview.c` before starting File Indexer. This loads native code in the application process. Use trusted libraries and test with trusted videos. An invalid decoder can crash the process. Restart after changing libraries.

Only the selected video panel uses the experiment. A selection opens one demuxer and decoder and seeks within that session for the duration of the job, including retries. Its cached JPEGs are in a separate `native-v1` folder. A fully cached selection needs no decoder. Keyframe samples can be earlier than the midpoint but stay within the intended section on standard timestamped media. Short sections and retries decode to the target. Optional `FI_TRACE` at compile time prints library opens and target and actual timestamps to standard error.

The CLI handles missing libraries, unsupported inputs (including display rotation) and failed native reads when available. Cards retain their existing thumbnail and duration code. Indexing, search and startup require no FFmpeg installation. A missing library is remembered until restart.

## Build on Windows x64

Use a matching FFmpeg 8.1 shared development kit with headers, import libraries and DLLs. From an x64 Visual Studio developer prompt at the repository root, set `FFMPEG_SDK` to the SDK directory and run

```bat
cargo build --locked --release
cl /nologo /std:c11 /O2 /MT /LD /I"%FFMPEG_SDK%\include" native\preview.c /link /out:target\release\file-indexer-av.dll /libpath:"%FFMPEG_SDK%\lib" avformat.lib avcodec.lib avutil.lib swscale.lib
set "FILE_INDEXER_PREVIEW_LIB=%CD%\target\release\file-indexer-av.dll"
set "FILE_INDEXER_AV_DIR=%FFMPEG_SDK%\bin"
target\release\file-indexer.exe
```

The DLL directory must contain avformat-62, avcodec-62, avutil-60, swscale-9 and their dependencies. You can omit `FILE_INDEXER_AV_DIR` when these are beside the bridge DLL. Native loading is restricted to explicit paths and their dependencies.

## Build on Linux

With a compatible FFmpeg development installation and pkg-config, run

```sh
cargo build --locked --release
cc -std=c11 -O2 -fPIC -shared native/preview.c -o target/release/libfile-indexer-av.so $(pkg-config --cflags --libs libavformat libavcodec libavutil libswscale)
export FILE_INDEXER_PREVIEW_LIB="$PWD/target/release/libfile-indexer-av.so"
./target/release/file-indexer
```

The Windows bridge was tested with FFmpeg 8.1. The Ubuntu trial decoded media with libavformat.so.58 before the alignment change. Rebuild the bridge separately from Cargo to pick up changes to the scaler. Its RGB destination uses a 64-byte aligned base and row stride. The bridge copies only visible pixels back to the packed v1 output buffer.

To check the scaler, select a trusted, uncached video with the native bridge enabled. A cache hit bypasses scaling. With FI_TRACE enabled, look for target and actual timestamps and check for alignment warnings on stderr.

## Verify or disable

With the above variables set and an FFmpeg CLI with lavfi and MPEG-4 encoding on PATH, run `cargo test --release --locked --bin file-indexer -- --include-ignored`. The native integration test generates a two-color clip, seeks forward and backward, and checks cancellation. Normal tests do not require FFmpeg.

Unset `FILE_INDEXER_PREVIEW_LIB` and restart to restore the default backend. No index rebuild or database migration is required.
