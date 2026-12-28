use anyhow::{Context, Result};
use std::{
    env,
    path::{Path, PathBuf},
    process::Command,
    thread,
};

pub(super) fn app_temp_root() -> PathBuf {
    dirs::cache_dir()
        .unwrap_or_else(env::temp_dir)
        .join("file-indexer")
}

pub(super) fn open_containing_folder(path: &str) -> Result<()> {
    open_path(Path::new(path).parent().context("No parent folder")?)
}

pub(super) fn open_with_registered_app(path: &str) -> Result<()> {
    open_path(Path::new(path))
}

fn open_path(path: &Path) -> Result<()> {
    let mut child = Command::new("xdg-open").arg(path).spawn()?;
    thread::spawn(move || {
        let _ = child.wait();
    });
    Ok(())
}
