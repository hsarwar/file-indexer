use super::*;
use anyhow::{Context, ensure};

#[derive(Default)]
pub(super) struct FolderPanel {
    input: String,
    checking: Option<(bool, Receiver<Result<Option<String>>>)>,
    pub notice: String,
    pub confirm: Option<Change>,
}
pub(super) enum Change {
    Remove(String),
    Combine(String, Vec<String>),
}

fn key(path: &str) -> PathBuf {
    #[cfg(windows)]
    return PathBuf::from(path.to_lowercase());
    #[cfg(not(windows))]
    PathBuf::from(path)
}
pub fn same(a: &str, b: &str) -> bool {
    key(a) == key(b)
}
pub fn inside(a: &str, b: &str) -> bool {
    let (a, b) = (key(a), key(b));
    a != b && a.starts_with(b)
}

pub(super) fn restore_folders(db: &IndexStore, config: &mut AppConfig) -> Result<()> {
    // Older versions could deselect a folder without removing its indexed rows.
    let indexed = db.root_scan_info()?;
    let mut saved: Vec<String> = Vec::new();
    for path in config
        .selected_roots
        .iter()
        .chain(indexed.iter().map(|i| &i.root_path))
    {
        if saved.iter().any(|p| same(path, p) || inside(path, p)) {
            continue;
        }
        saved.retain(|p| !inside(p, path));
        saved.push(path.clone());
    }
    if saved != config.selected_roots || indexed.iter().any(|i| !saved.contains(&i.root_path)) {
        db.update_folders(&saved, None)?;
        config.selected_roots = saved;
    }
    Ok(())
}

pub(super) fn checked_subfolder(raw: &str, owners: &[String]) -> Result<String> {
    let owner = owners
        .iter()
        .find(|p| inside(raw, p))
        .context("Folder is outside the index.")?;
    let path = folder_path(raw)?;
    ensure!(inside(&path, owner), "Choose a subfolder within {owner}.");
    Ok(path)
}

fn folder_path(raw: &str) -> Result<String> {
    let path = Path::new(raw.trim().trim_matches('"'));
    ensure!(path.is_absolute(), "Enter an absolute folder path.");
    let canonical = path
        .canonicalize()
        .with_context(|| format!("Cannot find {}", path.display()))?;
    fs::read_dir(&canonical).context("Cannot read this folder.")?;
    let name = canonical
        .to_str()
        .context("This folder path cannot be displayed.")?;
    #[cfg(windows)]
    {
        // Match the regular drive and UNC notation used by existing file rows.
        if let Some(host) = name.strip_prefix(r"\\?\UNC\") {
            return Ok(format!(r"\\{host}"));
        }
        if let Some(local) = name.strip_prefix(r"\\?\") {
            ensure!(
                local.as_bytes().get(1) == Some(&b':'),
                "Choose a local or network folder."
            );
            return Ok(local.to_owned());
        }
    }
    #[cfg(not(windows))]
    ensure!(canonical.parent().is_some(), "Choose a directory inside /.");
    Ok(name.to_owned())
}

#[cfg(windows)]
pub(super) fn browse() -> Result<Option<String>> {
    use windows::Win32::{
        System::Com::{CLSCTX_INPROC_SERVER, CoCreateInstance, CoTaskMemFree},
        UI::Shell::{
            FOS_FORCEFILESYSTEM, FOS_PICKFOLDERS, FileOpenDialog, IFileOpenDialog,
            SIGDN_FILESYSPATH,
        },
    };
    struct Apartment;
    impl Drop for Apartment {
        fn drop(&mut self) {
            unsafe { CoUninitialize() }
        }
    }
    // Dedicated STA thread. Drop the shell interfaces before uninitializing COM.
    unsafe {
        CoInitializeEx(None, COINIT_APARTMENTTHREADED).ok()?;
        let _apt = Apartment;
        let dialog: IFileOpenDialog =
            CoCreateInstance(&FileOpenDialog, None, CLSCTX_INPROC_SERVER)?;
        dialog.SetOptions(dialog.GetOptions()? | FOS_PICKFOLDERS | FOS_FORCEFILESYSTEM)?;
        if let Err(err) = dialog.Show(None) {
            if err.code().0 as u32 == 0x800704c7 {
                return Ok(None);
            }
            return Err(err.into());
        }
        let ptr = dialog.GetResult()?.GetDisplayName(SIGDN_FILESYSPATH)?;
        let text = ptr.to_string();
        CoTaskMemFree(Some(ptr.as_ptr().cast()));
        Ok(Some(text?))
    }
}
#[cfg(not(windows))]
pub(super) fn browse() -> Result<Option<String>> {
    for (tool, args) in [
        (
            "zenity",
            &["--file-selection", "--directory", "--title=Choose folder"][..],
        ),
        ("kdialog", &["--getexistingdirectory", "."][..]),
    ] {
        match std::process::Command::new(tool).args(args).output() {
            Ok(out) if out.status.success() => {
                return Ok(Some(
                    String::from_utf8(out.stdout)?
                        .trim_end_matches('\n')
                        .to_owned(),
                ));
            }
            Ok(out) if out.status.code() == Some(1) => return Ok(None),
            _ => continue,
        }
    }
    anyhow::bail!("Paste a path or install zenity or kdialog to browse.")
}

impl FileIndexerApp {
    fn request_folder(&mut self, picker: bool) {
        let input = self.folders.input.clone();
        let (send, recv) = mpsc::channel();
        self.folders.checking = Some((picker, recv));
        self.folders.notice.clear();
        self.folders.confirm = None;
        thread::spawn(move || {
            let _ = send.send(if picker {
                browse()
            } else {
                folder_path(&input).map(Some)
            });
        });
    }

    pub(super) fn poll_folder_input(&mut self) {
        let Some((picker, rx)) = &self.folders.checking else {
            return;
        };
        let result = match rx.try_recv() {
            Ok(result) => result,
            Err(mpsc::TryRecvError::Empty) => return,
            Err(_) => Err(anyhow::anyhow!("Folder selection stopped.")),
        };
        let picker = *picker;
        self.folders.checking = None;
        match result {
            Err(err) => self.folders.notice = err.to_string(),
            Ok(None) => {}
            Ok(Some(path)) if picker => self.folders.input = path,
            Ok(Some(path)) => {
                self.folders.input = path.clone();
                let roots = &self.config.selected_roots;
                if roots.iter().any(|p| same(&path, p) || inside(&path, p)) {
                    return;
                }
                let kids: Vec<_> = roots.iter().filter(|p| inside(p, &path)).cloned().collect();
                if kids.is_empty() {
                    self.change_folders(Change::Combine(path, kids));
                } else {
                    self.folders.confirm = Some(Change::Combine(path, kids));
                }
            }
        }
    }

    fn change_folders(&mut self, change: Change) {
        let mut next = self.config.selected_roots.clone();
        let remove = match change {
            Change::Remove(path) => {
                next.retain(|p| *p != path);
                Some(path)
            }
            Change::Combine(path, kids) => {
                next.retain(|p| !kids.contains(p));
                next.insert(0, path);
                None
            }
        };
        if let Err(e) = self.db.update_folders(&next, remove.as_deref()) {
            self.folders.notice = format!("Could not update folders: {e}");
            return;
        }
        let needs_refresh = remove.is_some() || next.len() <= self.config.selected_roots.len();
        self.config.selected_roots = next;
        self.folders = FolderPanel::default();
        if needs_refresh {
            self.reload_index_stats();
            self.refresh_folder_results();
        }
    }

    pub(super) fn refresh_folder_results(&mut self) {
        let active = self.active_tab;
        for i in 0..self.tabs.len() {
            self.active_tab = i;
            self.tabs[i].page = 0;
            self.refresh_active_search();
        }
        self.active_tab = active;
    }

    pub(super) fn show_folders(&mut self, ctx: &egui::Context) {
        if !self.folders_popup_open {
            return;
        }
        let mut open = true;
        egui::Window::new("Folders")
            .open(&mut open)
            .collapsible(false)
            .default_width(750.)
            .min_width(600.)
            .resizable(true)
            .show(ctx, |ui| {
                ui.spacing_mut().item_spacing = egui::vec2(8., 6.);
                ui.spacing_mut().button_padding = egui::vec2(9., 7.);
                let busy = self.scan_state.is_some() || self.folders.checking.is_some();
                ui.add_enabled_ui(!busy, |ui| {
                    ui.horizontal(|ui| {
                        ui.set_row_height(33.);
                        let n = self.config.selected_roots.len();
                        ui.label(format!(
                            "{n} {} · {} files indexed",
                            if n == 1 { "folder" } else { "folders" },
                            format_number(self.total_files)
                        ));
                        ui.with_layout(egui::Layout::right_to_left(egui::Align::Center), |ui| {
                            if ui
                                .add_enabled(n > 0, egui::Button::new("Scan all"))
                                .clicked()
                            {
                                self.start_scan(self.config.selected_roots.clone());
                            }
                        });
                    });
                    ui.add_space(6.);
                    self.folder_controls(ui);
                    ui.add_space(8.);
                    ui.collapsing("Scan filters", |ui| self.folder_filters(ui));
                });
                if self.folders.checking.is_some() {
                    ui.label("Waiting for folder…");
                }
                if self.scan_state.is_some() {
                    ui.small(&self.status);
                }
                if !self.folders.notice.is_empty() {
                    ui.label(&self.folders.notice);
                }
                if self.index_is_partial {
                    ui.colored_label(
                        ui.visuals().warn_fg_color,
                        "Previous index incomplete. Use Scan all to finish.",
                    );
                }
                self.show_scan_progress(ui);
            });
        self.folders_popup_open = open;
        if !open {
            self.folders.confirm = None;
        } else if let Some(Change::Remove(path)) = &self.folders.confirm {
            let dialog = egui::Modal::new(egui::Id::new("remove_indexed_folder"))
                .frame(egui::Frame::window(&ctx.style()).inner_margin(20))
                .show(ctx, |ui| {
                    ui.set_width(410.);
                    ui.label(RichText::new("Remove folder from index?").strong().size(H2_SIZE));
                    ui.add_space(4.);
                    ui.horizontal_top(|ui| {
                        ui.add(self.icons.image(Icon::Folders).tint(ui.visuals().hyperlink_color));
                        ui.add(egui::Label::new(RichText::new(path).strong()).wrap());
                    });
                    ui.label("This folder and its entries will be removed from the index. Files on disk will stay untouched.");
                    ui.add_space(8.);
                    ui.with_layout(egui::Layout::right_to_left(egui::Align::Center), |ui| {
                        let remove = ui.button(RichText::new("Remove").color(ui.visuals().error_fg_color)).clicked();
                        if ui.button("Cancel").clicked() {
                            ui.close();
                        }
                        remove
                    }).inner
                });
            if dialog.should_close() {
                self.folders.confirm = None;
            } else if dialog.inner
                && let Some(change) = self.folders.confirm.take()
            {
                self.change_folders(change);
            }
        }
    }

    fn folder_controls(&mut self, ui: &mut egui::Ui) {
        let roots = self.config.selected_roots.clone();
        let mut submit = false;
        ui.horizontal(|ui| {
            let input = ui.add_sized(
                [ui.available_width() - 209., 32.],
                egui::TextEdit::singleline(&mut self.folders.input)
                    .hint_text("Type or paste a folder path"),
            );
            if input.changed() {
                self.folders.notice.clear();
                self.folders.confirm = None;
            }
            let enter = input.lost_focus() && ui.input(|i| i.key_pressed(egui::Key::Enter));
            if ui
                .add_sized([84., 32.], egui::Button::new("Browse…"))
                .clicked()
            {
                self.request_folder(true);
            }
            let path = self.folders.input.trim().trim_matches('"');
            let enabled =
                !path.is_empty() && !roots.iter().any(|p| same(path, p) || inside(path, p));
            submit = ui
                .add_enabled(
                    enabled,
                    egui::Button::new("Add folder")
                        .selected(enabled)
                        .min_size(egui::vec2(102., 32.)),
                )
                .clicked()
                || (enabled && enter);
        });
        if submit {
            self.request_folder(false)
        }
        let input = self.folders.input.trim().trim_matches('"').to_owned();
        let highlight = roots.iter().find(|p| same(&input, p) || inside(&input, p));
        if let Some(owner) = highlight {
            if same(owner, &input) {
                ui.small("Already added. Use the highlighted folder below.");
            } else {
                ui.horizontal_wrapped(|ui| {
                    ui.label(format!("Already included in {owner}"));
                    if self
                        .root_scan_info
                        .get(owner)
                        .is_some_and(|r| r.last_scan_unix_secs > 0)
                        && ui.button("Rescan subfolder").clicked()
                    {
                        self.start_scan(vec![input.clone()]);
                    }
                });
            }
        }
        if let Some(Change::Combine(path, kids)) = &self.folders.confirm {
            let text = format!(
                "Combine {} under {path}? Existing indexed files will be kept.",
                kids.join(", ")
            );
            ui.horizontal_wrapped(|ui| {
                ui.label(text);
                if ui.button("Cancel").clicked() {
                    self.folders.confirm = None;
                }
                if ui.button("Combine folders").clicked()
                    && let Some(c) = self.folders.confirm.take()
                {
                    self.change_folders(c);
                }
            });
        }
        if roots != self.config.selected_roots {
            return;
        }
        ui.separator();
        if roots.is_empty() {
            ui.label("Add a folder, then choose Scan.");
            return;
        }
        let folder_width = ui.available_width() - 435.;
        ui.horizontal(|ui| {
            ui.add_space(8.);
            for (title, width) in [
                ("Folder", folder_width),
                ("Files", 78.),
                ("Last scan", 148.),
            ] {
                ui.allocate_ui_with_layout(
                    egui::vec2(width, 18.),
                    egui::Layout::left_to_right(egui::Align::Center),
                    |ui| {
                        ui.set_min_width(width);
                        ui.small(title);
                    },
                );
            }
        });
        egui::ScrollArea::vertical()
            .max_height(330.)
            .show(ui, |ui| {
                for path in &roots {
                    let info = self.root_scan_info.get(path);
                    let scanned = info.is_some_and(|r| r.last_scan_unix_secs > 0);
                    let count = info.map_or(0, |r| r.file_count);
                    let stamp = match info {
                        Some(i) if scanned => format_unix_secs(i.last_scan_unix_secs),
                        Some(_) if count > 0 => "Partial".into(),
                        _ => "Not scanned".into(),
                    };
                    ui.separator();
                    let fill = if Some(path) == highlight {
                        ui.visuals().selection.bg_fill
                    } else {
                        egui::Color32::TRANSPARENT
                    };
                    egui::Frame::new()
                        .fill(fill)
                        .corner_radius(6)
                        .inner_margin(egui::Margin::symmetric(8, 4))
                        .show(ui, |ui| {
                            ui.horizontal(|ui| {
                                let layout = egui::Layout::left_to_right(egui::Align::Center);
                                ui.allocate_ui_with_layout(
                                    egui::vec2(folder_width, 44.),
                                    layout,
                                    |ui| {
                                        ui.set_min_width(folder_width);
                                        ui.add(
                                            self.icons
                                                .image(Icon::Folders)
                                                .tint(ui.visuals().hyperlink_color),
                                        );
                                        let name = Path::new(path)
                                            .file_name()
                                            .and_then(|n| n.to_str())
                                            .unwrap_or(path);
                                        if name == path {
                                            ui.add(
                                                egui::Label::new(RichText::new(path).strong())
                                                    .truncate(),
                                            )
                                            .on_hover_text(path);
                                            return;
                                        }
                                        ui.vertical(|ui| {
                                            ui.set_width((folder_width - 30.).max(80.));
                                            ui.spacing_mut().item_spacing.y = 2.;
                                            ui.add(
                                                egui::Label::new(RichText::new(name).strong())
                                                    .truncate(),
                                            )
                                            .on_hover_text(path);
                                            ui.add(
                                                egui::Label::new(
                                                    RichText::new(path).small().weak(),
                                                )
                                                .truncate(),
                                            )
                                            .on_hover_text(path);
                                        });
                                    },
                                );
                                ui.allocate_ui_with_layout(egui::vec2(78., 44.), layout, |ui| {
                                    ui.set_min_width(78.);
                                    ui.small(format_number(count));
                                });
                                ui.allocate_ui_with_layout(egui::vec2(148., 44.), layout, |ui| {
                                    ui.set_min_width(148.);
                                    ui.small(stamp);
                                });
                                ui.with_layout(
                                    egui::Layout::right_to_left(egui::Align::Center),
                                    |ui| {
                                        if ui.button("Remove").clicked() {
                                            self.folders.confirm =
                                                Some(Change::Remove(path.clone()));
                                            self.folders.notice.clear();
                                        }
                                        if ui
                                            .button(if scanned { "Rescan" } else { "Scan" })
                                            .clicked()
                                        {
                                            self.start_scan(vec![path.clone()]);
                                        }
                                    },
                                );
                            });
                        });
                }
            });
    }

    fn folder_filters(&mut self, ui: &mut egui::Ui) {
        let mut commit = ui
            .checkbox(&mut self.index_all_extensions, "All extensions")
            .changed();
        ui.horizontal(|ui| {
            ui.label("Extensions");
            let field = ui.add_enabled(
                !self.index_all_extensions,
                egui::TextEdit::singleline(&mut self.indexed_extensions_input)
                    .desired_width(ui.available_width()),
            );
            commit |= field.lost_focus();
        });
        ui.horizontal(|ui| {
            ui.label("Min size (bytes)");
            commit |= ui
                .text_edit_singleline(&mut self.min_index_size_bytes_input)
                .lost_focus();
        });
        if commit {
            self.commit_scan_filters();
        }
        ui.small("Space-separated extensions. Set minimum size to 0 to include small files.");
    }
}
