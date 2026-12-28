use super::FileIndexerApp;
use anyhow::{Context, Result, ensure};
use eframe::egui;
use std::{
    env, fs,
    path::{Path, PathBuf},
    process::Command,
    thread,
};

fn folder_path(input: &str) -> Result<String> {
    let path = Path::new(input);
    ensure!(path.is_absolute(), "Enter an absolute folder path.");
    let path = path.canonicalize().context("Cannot find that folder.")?;
    ensure!(path.parent().is_some(), "Choose a folder inside /.");
    fs::read_dir(&path).context("Cannot read that folder.")?;
    path.into_os_string()
        .into_string()
        .ok()
        .context("Use a UTF-8 folder path.")
}

impl FileIndexerApp {
    pub(super) fn show_folder_input(&mut self, ui: &mut egui::Ui) {
        ui.horizontal(|ui| {
            let response = ui.add(
                egui::TextEdit::singleline(&mut self.folder_input)
                    .hint_text("/home/user/Videos or /mnt/media"),
            );
            if ui.button("Add folder").clicked()
                || (response.lost_focus() && ui.input(|i| i.key_pressed(egui::Key::Enter)))
            {
                match folder_path(&self.folder_input) {
                    Ok(root) => {
                        if !self.available_roots.contains(&root) {
                            self.available_roots.push(root.clone());
                        }
                        if !self.config.selected_roots.contains(&root) {
                            self.config.selected_roots.push(root);
                            self.save_config();
                        }
                        self.folder_input.clear();
                        self.folder_error = None;
                    }
                    Err(error) => self.folder_error = Some(error.to_string()),
                }
            }
        });
        if let Some(message) = &self.folder_error {
            ui.colored_label(ui.visuals().error_fg_color, message);
        }
    }
}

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
