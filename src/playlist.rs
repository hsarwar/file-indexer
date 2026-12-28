use super::*;
use anyhow::{Context, ensure};
use std::io::{BufWriter, Write};

#[derive(Default)]
pub(super) struct Export {
    last_dir: Option<PathBuf>,
    dialog: Option<Dialog>,
}

struct Dialog {
    folder: String,
    name: String,
    paths: Vec<String>,
    picker: Option<Receiver<Result<Option<String>>>>,
    replace: Option<PathBuf>,
    error: String,
}

fn suggested(query: &str) -> String {
    let mut slug = query
        .split(|c: char| !c.is_alphanumeric())
        .filter(|s| !s.is_empty())
        .collect::<Vec<_>>()
        .join("-");
    slug = slug.chars().take(48).collect();
    if slug.is_empty() {
        slug = "search-results".into()
    }
    format!(
        "{}-{}.m3u",
        slug.trim_end_matches('-'),
        Local::now().format("%Y-%m-%d")
    )
}

fn destination(folder: &str, name: &str) -> Result<PathBuf> {
    let dir = Path::new(folder.trim().trim_matches('"'));
    ensure!(
        dir.is_absolute(),
        "Enter an absolute folder path or choose Browse."
    );
    ensure!(dir.is_dir(), "Choose an existing folder.");
    let name = name.trim();
    ensure!(
        !name.trim_matches('.').is_empty() && !name.eq_ignore_ascii_case(".m3u"),
        "Enter a playlist name."
    );
    ensure!(
        !name
            .chars()
            .any(|c| c.is_control() || r#"<>:"/\|?*"#.contains(c)),
        "Enter a filename without path separators or reserved characters."
    );
    let mut file = name.to_owned();
    if !name.to_ascii_lowercase().ends_with(".m3u") {
        file.push_str(".m3u");
    }
    Ok(dir.join(file))
}

fn save(path: &Path, paths: &[String], replace: bool) -> Result<()> {
    // Publish a complete playlist only. A new destination must stay new until
    // the final write, even if another process creates a file mid-export.
    let mut temp = tempfile::NamedTempFile::new_in(path.parent().context("Missing folder")?)?;
    {
        let mut out = BufWriter::new(temp.as_file_mut());
        writeln!(out, "#EXTM3U")?;
        for item in paths {
            ensure!(
                !item.contains(['\r', '\n']),
                "A file path contains a line break and cannot be exported to M3U."
            );
            writeln!(out, "{item}")?;
        }
        out.flush()?;
    }
    if replace {
        temp.persist(path)?;
    } else {
        temp.persist_noclobber(path)?;
    }
    Ok(())
}

impl FileIndexerApp {
    pub(super) fn export_active_search_m3u(&mut self) {
        let tab = self.active_tab();
        let query = tab.query.trim();
        if query.is_empty() {
            return;
        }
        let result = self
            .db
            .export_playlist_paths(query, &tab.sort_field, &tab.sort_direction);
        let (paths, error) = match result {
            Ok(p) if p.is_empty() => (p, "No search results to export.".to_owned()),
            Ok(p) => (p, String::new()),
            Err(e) => (vec![], format!("Export failed: {e}")),
        };
        let folder = self
            .playlist
            .last_dir
            .clone()
            .or_else(dirs::download_dir)
            .filter(|p| p.is_dir())
            .or_else(dirs::home_dir)
            .unwrap_or_default();
        self.playlist.dialog = Some(Dialog {
            folder: folder.display().to_string(),
            name: suggested(query),
            paths,
            error,
            picker: None,
            replace: None,
        });
    }
}

impl Export {
    pub fn is_open(&self) -> bool {
        self.dialog.is_some()
    }
    pub fn show(&mut self, ctx: &egui::Context) {
        let Some(d) = &mut self.dialog else { return };
        if let Some(rx) = &d.picker {
            match rx.try_recv() {
                Ok(result) => {
                    d.picker = None;
                    match result {
                        Ok(Some(folder)) => d.folder = folder,
                        Ok(None) => {}
                        Err(err) => d.error = err.to_string(),
                    }
                }
                Err(mpsc::TryRecvError::Disconnected) => {
                    d.picker = None;
                    d.error = "Folder picker closed.".into();
                }
                Err(mpsc::TryRecvError::Empty) => {}
            }
        }
        let mut close = false;
        let response = egui::Modal::new(egui::Id::new("export_playlist"))
            .frame(egui::Frame::window(&ctx.style()).inner_margin(20))
            .show(ctx, |ui| {
                ui.set_width(510.);
                let count = format_number(d.paths.len() as i64);
                let replacing = d.replace.is_some();
                ui.label(
                    RichText::new(if replacing {
                        "Replace existing playlist?"
                    } else {
                        "Export M3U"
                    })
                    .strong()
                    .size(H2_SIZE),
                );
                if let Some(path) = &d.replace {
                    ui.label("Saving will replace the contents of this file.");
                    ui.add(egui::Label::new(path.display().to_string()).wrap());
                } else if !d.paths.is_empty() {
                    ui.small(format!("{count} matching files · Current sort order"));
                    ui.add_enabled_ui(d.picker.is_none(), |ui| {
                        ui.label("Save in");
                        ui.horizontal(|ui| {
                            ui.add_sized(
                                [ui.available_width() - 112., 33.],
                                egui::TextEdit::singleline(&mut d.folder),
                            );
                            if ui.button("Browse…").clicked() {
                                let (tx, rx) = mpsc::channel();
                                d.picker = Some(rx);
                                d.error.clear();
                                thread::spawn(move || {
                                    let _ = tx.send(folders::browse());
                                });
                            }
                        });
                        ui.label("File name");
                        ui.add_sized(
                            [ui.available_width(), 33.],
                            egui::TextEdit::singleline(&mut d.name),
                        );
                    });
                }
                if !d.error.is_empty() {
                    ui.colored_label(ui.visuals().error_fg_color, &d.error);
                }
                ui.add_space(5.);
                ui.with_layout(egui::Layout::right_to_left(egui::Align::Center), |ui| {
                    let label = if replacing { "Replace" } else { "Save" };
                    if ui
                        .add_enabled(
                            d.picker.is_none() && !d.paths.is_empty(),
                            egui::Button::new(label).selected(true),
                        )
                        .clicked()
                    {
                        d.error.clear();
                        match d.write() {
                            Ok(Some(path)) => {
                                self.last_dir = path.parent().map(Path::to_owned);
                                close = true;
                            }
                            Ok(None) => {}
                            Err(err) => d.error = format!("Could not save playlist. {err}"),
                        }
                    }
                    if ui
                        .button(if replacing { "Back" } else { "Cancel" })
                        .clicked()
                    {
                        if replacing {
                            d.replace = None;
                            d.error.clear();
                        } else {
                            close = true
                        }
                    }
                });
            });
        if close || response.should_close() {
            self.dialog = None
        }
    }
}

impl Dialog {
    fn write(&mut self) -> Result<Option<PathBuf>> {
        ensure!(!self.paths.is_empty(), "No files to export.");
        let path = destination(&self.folder, &self.name)?;
        let confirmed = self.replace.take().as_ref() == Some(&path);
        if path.try_exists()? {
            ensure!(
                path.is_file(),
                "Choose a file name that is not a directory."
            );
            if !confirmed {
                self.replace = Some(path);
                return Ok(None);
            }
        }
        save(&path, &self.paths, confirmed)?;
        Ok(Some(path))
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    #[test]
    fn playlist_name_and_path() -> Result<()> {
        let dir = tempfile::tempdir()?;
        let folder = dir.path().to_str().unwrap();
        assert!(suggested(" Jazz || São / Live ").starts_with("Jazz-São-Live-"));
        assert!(suggested("***").starts_with("search-results-"));
        assert_eq!(destination(folder, "Test")?, dir.path().join("Test.m3u"));
        assert_eq!(
            destination(folder, "Test.M3U")?,
            dir.path().join("Test.M3U")
        );
        for bad in ["", "..", "../outside", "a\\b", ".m3u", "x:y"] {
            assert!(destination(folder, bad).is_err())
        }
        Ok(())
    }
    #[test]
    fn export_respects_order_and_requires_confirmation() -> Result<()> {
        let dir = tempfile::tempdir()?;
        let mut d = Dialog {
            folder: dir.path().display().to_string(),
            name: "album".into(),
            paths: vec!["/music/Z.mp3".into(), "/music/Été.mp3".into()],
            picker: None,
            replace: None,
            error: String::new(),
        };
        let path = d.write()?.unwrap();
        let before = fs::read_to_string(&path)?;
        assert_eq!(before, "#EXTM3U\n/music/Z.mp3\n/music/Été.mp3\n");
        d.paths.reverse();
        assert!(d.write()?.is_none());
        assert_eq!(fs::read_to_string(&path)?, before);
        assert!(save(&path, &d.paths, false).is_err());
        assert!(save(&path, &["bad\npath".into()], true).is_err());
        assert_eq!(fs::read_to_string(&path)?, before);
        assert_eq!(d.write()?, Some(path.clone()));
        assert_eq!(
            fs::read_to_string(path)?,
            "#EXTM3U\n/music/Été.mp3\n/music/Z.mp3\n"
        );
        Ok(())
    }
}
