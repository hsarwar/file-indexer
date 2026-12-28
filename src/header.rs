use super::{BODY_SIZE, FileIndexerApp, LOCATIONS_LABEL, format_number, format_storage_size};
use eframe::egui::{self, Align, Button, Color32, Layout, RichText, ThemePreference, Ui, Vec2};

const APP_ICON: &[u8] = include_bytes!("../assets/icons/app.ico");
const TOOLBAR: &[u8] = include_bytes!("../assets/icons/toolbar.png");
const VERSION: &str = concat!("v", env!("CARGO_PKG_VERSION"));

pub(super) fn window_icon() -> image::ImageResult<egui::IconData> {
    let rgba = image::load_from_memory(APP_ICON)?.into_rgba8();
    Ok(egui::IconData {
        width: rgba.width(),
        height: rgba.height(),
        rgba: rgba.into_raw(),
    })
}

// Order matches the square cells in assets/icons/toolbar.svg.
#[derive(Clone, Copy)]
pub(super) enum Icon {
    NewTab,
    Favorite,
    Export,
    Folders,
    Drives,
    Options,
    Light,
    Dark,
    System,
    Starred,
    Storage,
    Close,
    Open,
    Reveal,
}

pub(super) struct HeaderIcons {
    logo: egui::TextureHandle,
    toolbar: egui::TextureHandle,
}

impl HeaderIcons {
    pub(super) fn load(ctx: &egui::Context) -> image::ImageResult<Self> {
        let texture = |name, bytes| -> image::ImageResult<_> {
            let rgba = image::load_from_memory(bytes)?.into_rgba8();
            let size = [rgba.width() as usize, rgba.height() as usize];
            let image = egui::ColorImage::from_rgba_unmultiplied(size, &rgba);
            Ok(ctx.load_texture(name, image, egui::TextureOptions::LINEAR))
        };
        Ok(Self {
            logo: texture("index-tabs", APP_ICON)?,
            toolbar: texture("toolbar", TOOLBAR)?,
        })
    }

    fn image(&self, icon: Icon) -> egui::Image<'static> {
        let [width, height] = self.toolbar.size();
        let step = height as f32 / width as f32;
        let left = icon as usize as f32 * step;
        egui::Image::from_texture((self.toolbar.id(), Vec2::splat(18.0))).uv(
            egui::Rect::from_min_max(egui::pos2(left, 0.0), egui::pos2(left + step, 1.0)),
        )
    }

    pub(super) fn button(&self, icon: Icon, label: &str) -> Button<'static> {
        Button::image_and_text(self.image(icon), RichText::new(label).size(15.0))
            .image_tint_follows_text_color(true)
            .min_size(egui::vec2(0.0, 33.0))
            .corner_radius(7)
    }

    pub(super) fn icon_button(
        &self,
        ui: &mut Ui,
        icon: Icon,
        label: &str,
        selected: bool,
    ) -> egui::Response {
        let response = ui.add(
            Button::image(self.image(icon))
                .image_tint_follows_text_color(true)
                .frame_when_inactive(selected)
                .selected(selected)
                .min_size(Vec2::splat(30.0))
                .corner_radius(7),
        );
        response.widget_info(|| {
            egui::WidgetInfo::labeled(egui::WidgetType::Button, ui.is_enabled(), label)
        });
        response.on_hover_text(label)
    }
}

impl FileIndexerApp {
    pub(super) fn show_header(&mut self, ctx: &egui::Context) {
        egui::TopBottomPanel::top("top_panel")
            // Reserve both rows before egui measures the header on the first frame.
            .default_height(128.0)
            .frame(
                egui::Frame::new()
                    .fill(ctx.style().visuals.panel_fill)
                    .inner_margin(egui::Margin::symmetric(16, 10)),
            )
            .show(ctx, |ui| {
                ui.spacing_mut().item_spacing = egui::vec2(8.0, 8.0);
                ui.horizontal(|ui| {
                    ui.image((self.icons.logo.id(), Vec2::splat(46.0)));
                    ui.vertical(|ui| {
                        ui.spacing_mut().item_spacing.y = 2.0;
                        ui.label(RichText::new("File Indexer").size(23.0).strong());
                        let info = format!(
                            "{VERSION}   |   {} indexed   |   Last scan {}",
                            format_number(self.total_files),
                            self.last_scan_label
                        );
                        ui.label(RichText::new(info).size(14.0));
                    });
                    if self.index_is_partial {
                        ui.colored_label(ui.visuals().warn_fg_color, "Partial index");
                    }
                    ui.with_layout(Layout::right_to_left(Align::Center), |ui| {
                        ui.spacing_mut().button_padding = Vec2::splat(7.0);
                        ui.spacing_mut().item_spacing.x = 4.0;
                        let current = ctx.options(|opt| opt.theme_preference);
                        for (mode, icon, label) in [
                            (ThemePreference::System, Icon::System, "Use system theme"),
                            (ThemePreference::Dark, Icon::Dark, "Dark theme"),
                            (ThemePreference::Light, Icon::Light, "Light theme"),
                        ] {
                            if self
                                .icons
                                .icon_button(ui, icon, label, mode == current)
                                .clicked()
                            {
                                ctx.set_theme(mode);
                            }
                        }
                    });
                });
                ui.separator();
                ui.horizontal(|ui| {
                    ui.spacing_mut().button_padding = egui::vec2(12.0, 7.0);
                    ui.visuals_mut().widgets.inactive.weak_bg_fill = if ui.visuals().dark_mode {
                        Color32::from_rgb(54, 58, 67)
                    } else {
                        Color32::from_rgb(230, 234, 240)
                    };
                    if ui.add(self.icons.button(Icon::NewTab, "New tab")).clicked() {
                        self.add_tab();
                    }
                    if ui
                        .add(self.icons.button(Icon::Favorite, "Favorites"))
                        .clicked()
                    {
                        self.favorites_popup_open = true;
                    }
                    let has_query = !self.active_tab().query.trim().is_empty();
                    if ui
                        .add_enabled(has_query, self.icons.button(Icon::Export, "Export M3U"))
                        .clicked()
                    {
                        self.export_active_search_m3u();
                    }
                    let locations = if cfg!(windows) {
                        Icon::Drives
                    } else {
                        Icon::Folders
                    };
                    if ui
                        .add(self.icons.button(locations, LOCATIONS_LABEL))
                        .clicked()
                    {
                        self.drives_popup_open = true;
                    }
                    if ui
                        .add(self.icons.button(Icon::Options, "Options"))
                        .clicked()
                    {
                        self.options_popup_open = true;
                    }
                    ui.with_layout(Layout::right_to_left(Align::Center), |ui| {
                        let size = format_storage_size(self.storage_usage.total_bytes());
                        ui.label(RichText::new(format!("Storage: {size}")).size(14.0));
                        ui.add(
                            self.icons
                                .image(Icon::Storage)
                                .tint(ui.visuals().text_color()),
                        );
                    });
                });
                self.show_scan_progress(ui);
            });
    }

    fn search_tab(&self, ui: &mut Ui, index: usize, saved: bool) -> (egui::Response, bool) {
        let tab = &self.tabs[index];
        let mut close = false;
        let title = RichText::new(&tab.title).size(BODY_SIZE).strong();
        let visuals = ui.visuals();
        let inactive = visuals.widgets.inactive;
        let (fill, mut stroke) = if index == self.active_tab {
            (visuals.selection.bg_fill, visuals.selection.stroke)
        } else {
            (inactive.bg_fill, inactive.bg_stroke)
        };
        // Reserve the same border width in both states.
        stroke.width = visuals.selection.stroke.width.max(inactive.bg_stroke.width);
        let builder = egui::UiBuilder::new()
            .id_salt(tab.id)
            .sense(egui::Sense::click());
        let response = ui
            .scope_builder(builder, |ui| {
                egui::Frame::new()
                    .fill(fill)
                    .stroke(stroke)
                    .corner_radius(10)
                    .inner_margin(egui::Margin::symmetric(8, 5))
                    .show(ui, |ui| {
                        ui.horizontal(|ui| {
                            // Keep long titles clear of the corner, even before saving.
                            let inset = 14;
                            egui::Frame::new()
                                .inner_margin(egui::Margin::symmetric(inset, 0))
                                .show(ui, |ui| {
                                    ui.add_sized(
                                        [104.0 - 2.0 * f32::from(inset), 34.0],
                                        egui::Label::new(title).extend().selectable(false),
                                    );
                                });
                            if self.tabs.len() > 1
                                && self
                                    .icons
                                    .icon_button(ui, Icon::Close, "Close tab", false)
                                    .clicked()
                            {
                                close = true;
                            }
                        });
                    });
            })
            .response;
        response.widget_info(|| {
            egui::WidgetInfo::selected(
                egui::WidgetType::Button,
                true,
                index == self.active_tab,
                &tab.title,
            )
        });
        if saved {
            // Paint only: the entire tab keeps its normal double-click target.
            let star = egui::Rect::from_min_size(
                response.rect.min + egui::vec2(6.0, 5.0),
                Vec2::splat(15.0),
            );
            self.icons
                .image(Icon::Starred)
                .tint(ui.visuals().strong_text_color())
                .paint_at(ui, star);
        }
        (response, close)
    }

    pub(super) fn show_search_tabs(&mut self, ui: &mut Ui) {
        let mut close = None;
        let mut clicked = None;
        egui::ScrollArea::horizontal()
            .id_salt("tabs_scroll")
            .auto_shrink([false, true])
            .show(ui, |ui| {
                ui.with_layout(Layout::left_to_right(Align::Min), |ui| {
                    for (index, tab) in self.tabs.iter().enumerate() {
                        let saved = self.favorite_index(tab).is_some();
                        let (response, closing) = self.search_tab(ui, index, saved);
                        if closing {
                            close = Some(index);
                        }
                        if response.clicked() {
                            self.active_tab = index;
                        }
                        if response.clicked_by(egui::PointerButton::Primary) {
                            clicked = Some(tab.id);
                        }
                        if !tab.query.trim().is_empty() {
                            response.on_hover_text(if saved {
                                "Double-click to remove from Favorites"
                            } else {
                                "Double-click to save to Favorites"
                            });
                        }
                    }
                });
            });

        // egui's pointer click count is global. Require two clicks on the same tab.
        if ui.input(|i| i.pointer.any_click()) {
            let previous = self.last_tab_click.take();
            if let Some(id) = clicked {
                let now = ui.input(|i| i.time);
                let delay = ui.ctx().options(|o| o.input_options.max_double_click_delay);
                if previous.is_some_and(|(last, time)| last == id && now - time < delay) {
                    self.toggle_active_favorite();
                } else {
                    self.last_tab_click = Some((id, now));
                }
            }
        }
        if let Some(index) = close {
            self.close_tab(index);
        }
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn embedded_icons_have_expected_dimensions() {
        let app = window_icon().unwrap();
        assert_eq!((app.width, app.height), (256, 256));
        let strip = image::load_from_memory(TOOLBAR).unwrap();
        assert_eq!(strip.width(), (Icon::Reveal as u32 + 1) * strip.height());
    }
}
