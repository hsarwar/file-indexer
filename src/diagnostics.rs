//! Process-only diagnostic output. Never write files or send messages to stdout.
use std::{
    ffi::OsStr,
    io::{self, Write},
    process::Stdio,
    sync::OnceLock,
    time::Instant,
};

static START: OnceLock<Instant> = OnceLock::new();

fn requested(args: impl IntoIterator<Item = impl AsRef<OsStr>>) -> bool {
    args.into_iter()
        .any(|arg| arg.as_ref() == OsStr::new("--debug"))
}

pub fn init() {
    if !requested(std::env::args_os().skip(1)) {
        return;
    }
    #[cfg(windows)]
    {
        use windows::Win32::System::Console::{ATTACH_PARENT_PROCESS, AttachConsole};
        // GUI builds have no console. Reuse the launching shell if available.
        // SAFETY: no pointers or handles are passed to the OS.
        let _ = unsafe { AttachConsole(ATTACH_PARENT_PROCESS) };
    }
    START.get_or_init(Instant::now);
    write(format_args!(
        "File Indexer {} debug enabled",
        env!("CARGO_PKG_VERSION")
    ));
}

pub fn enabled() -> bool {
    START.get().is_some()
}

pub fn child_stderr() -> Stdio {
    if enabled() {
        Stdio::inherit()
    } else {
        Stdio::null()
    }
}

pub fn write(args: std::fmt::Arguments<'_>) {
    if let Some(start) = START.get() {
        // A closed terminal must not abort a scan or preview.
        let _ = writeln!(
            io::stderr().lock(),
            "[+{}ms {:?}] {args}",
            start.elapsed().as_millis(),
            std::thread::current().id()
        );
    }
}

macro_rules! debug_log{
    ($($arg:tt)*)=>{{
        if crate::diagnostics::enabled(){
            crate::diagnostics::write(format_args!($($arg)*));
        }
    }};
}
pub(crate) use debug_log;

#[cfg(test)]
mod tests {
    use super::*;
    #[test]
    fn debug_requires_explicit_flag() {
        assert!(!requested(std::iter::empty::<&str>()));
        assert!(!requested([
            "--version",
            "debug",
            "--debug=false",
            "test--debug"
        ]));
        assert!(requested(["--debug"]));
    }
}
