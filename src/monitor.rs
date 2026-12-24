use super::*;
use rfd::FileDialog;
use std::{io, path::PathBuf};

fn destination(zip: bool) -> Option<PathBuf> {
    let d = FileDialog::new();
    let d = if zip {
        d.add_filter("ZIP", &["zip"]).set_file_name(format!(
            "analise_can_{}.zip",
            chrono::Local::now().format("%Y-%m-%d_%H-%M-%S")
        ))
    } else {
        d.add_filter("CSV", &["csv"]).add_filter("TXT", &["txt"])
    };
    let mut p = d.save_file()?;
    if zip
        && !p
            .extension()
            .is_some_and(|ext| ext.eq_ignore_ascii_case("zip"))
    {
        p.as_mut_os_string().push(".zip");
    } else if p.extension().is_none() {
        p.set_extension("csv");
    }
    Some(p)
}
impl App {
    fn rebuild(&mut self) {
        self.visible = self
            .hist
            .rows
            .iter()
            .filter(|r| self.paused.is_none_or(|n| r.id <= n) && r.matches(&self.filters))
            .map(|r| r.id)
            .collect();
        self.selected.clear();
        self.anchor = None;
    }
    pub fn add_marker(&mut self) {
        if !self.ready || self.active == [None, None] || self.closing {
            self.status = "Abra um canal para registrar um marco.".into();
            return;
        }
        self.number += 1;
        self.send_cmd(Cmd::Mark(self.number, self.note.trim().into()));
        self.note.clear();
        self.status = format!("Marco M{} · F2 para editar", self.number);
    }
    fn edit(&mut self, id: Option<u64>) {
        let id = id
            .or_else(|| {
                self.selected
                    .iter()
                    .copied()
                    .find(|i| self.hist.get(*i).is_some_and(Row::mark))
            })
            .or(self.hist.last_marker);
        if let Some(r) = id.and_then(|id| self.hist.get(id)) {
            if let Body::Mark(_, label, _) = &r.body {
                self.editing = Some((r.id, label.clone()));
                self.focus_edit = true;
            }
        }
    }
    pub fn rename(&mut self, id: u64, label: String) {
        let Some(first) = self.hist.rows.front() else {
            return;
        };
        let Some(row) = self.hist.rows.get_mut(id.wrapping_sub(first.id) as usize) else {
            self.status = "O marco saiu do buffer.".into();
            return;
        };
        if let Body::Mark(n, s, _) = &mut row.body {
            *s = label.trim().to_owned();
            self.status = format!("M{n} · {s}");
            if let Some(log) = self.recorder.as_mut() {
                if let Err(e) = log.rename(row) {
                    self.status = e.to_string()
                }
            }
        }
    }
    fn export(&mut self, selected: bool) -> io::Result<()> {
        let Some(path) = destination(false) else {
            return Ok(());
        };
        if self.in_use(&path) {
            return Err(io::Error::other("A gravação está usando esse arquivo."));
        }
        crate::storage::atomic_export(&path, |file| {
            let mut log = Log::from_file(path.clone(), self.device_time, file)?;
            for r in &self.hist.rows {
                if !selected || self.selected.contains(&r.id) {
                    log.push(r)?;
                }
            }
            log.finish()
        })?;
        self.status = format!("Salvo em {}", path.display());
        Ok(())
    }
    pub fn in_use(&self, path: &std::path::Path) -> bool {
        self.recorder.as_ref().is_some_and(|l| {
            l.path == path
                || path
                    .canonicalize()
                    .is_ok_and(|p| Some(p) == l.path.canonicalize().ok())
        })
    }
    fn recording(&mut self) -> io::Result<()> {
        if let Some(log) = self.recorder.take() {
            log.finish()?;
            self.status = "Gravação encerrada.".into();
        } else if let Some(path) = destination(false) {
            let log = Log::open(path.clone(), self.device_time)?;
            self.status = format!("Gravando em {}", path.display());
            self.recorder = Some(log);
        }
        Ok(())
    }
    pub fn dialogs(&mut self, ctx: &Context) {
        if let Some((id, mut text)) = self.editing.take() {
            let Some(row) = self.hist.get(id) else { return };
            let Body::Mark(n, ..) = row.body else { return };
            let mut save = false;
            let mut cancel = false;
            Window::new(format!(
                "{} M{n}   ·   {}",
                tr(self.pref.lang, "Marco"),
                row.time()
            ))
            .id(Id::new("rename"))
            .anchor(Align2::CENTER_CENTER, Vec2::ZERO)
            .resizable(false)
            .collapsible(false)
            .show(ctx, |ui| {
                ui.label(tr(self.pref.lang, "Nome do marco"));
                let field = ui.add(
                    TextEdit::singleline(&mut text)
                        .desired_width(360.)
                        .char_limit(500),
                );
                if self.focus_edit {
                    field.request_focus();
                    self.focus_edit = false;
                }
                ui.horizontal(|ui| {
                    cancel = ui.button(tr(self.pref.lang, "Cancelar")).clicked()
                        || ui.input(|i| i.key_pressed(Key::Escape));
                    save = primary(ui, "OK", true) || ui.input(|i| i.key_pressed(Key::Enter));
                });
            });
            if save {
                self.rename(id, text)
            } else if !cancel {
                self.editing = Some((id, text))
            }
        }
        if let Some(mut span) = self.window.take() {
            let mut ok = false;
            let mut cancel = false;
            let lang = self.pref.lang;
            let l = |key: &'static str| tr(lang, key);
            let selected: Vec<_> = self
                .selected
                .iter()
                .copied()
                .filter(|id| self.hist.get(*id).is_some_and(Row::mark))
                .collect();
            Window::new(l("Exportar para IA"))
                .anchor(Align2::CENTER_CENTER, Vec2::ZERO)
                .collapsible(false).resizable(false).default_width(410.)
                .show(ctx, |ui| {
                    ui.strong(l("Experimento (opcional)"));
                    let e=&mut self.experiment;
                    Grid::new("ai_fields").num_columns(2).show(ui,|ui|{
                        for (label,value) in [("Veículo",&mut e.veiculo),("Ano",&mut e.ano),("Objetivo",&mut e.objetivo),("Observações",&mut e.observacoes)]{
                            ui.label(l(label));
                            ui.add(TextEdit::singleline(value).desired_width(275.));
                            ui.end_row();
                        }
                    });
                    ui.separator();
                    if self.hist.last_marker.is_some(){
                        if selected.is_empty(){ ui.strong(l("Todos os marcos")); }else{ui.strong(format!("{} · {}",l("Marcos selecionados"),selected.len()));}
                        ui.horizontal_wrapped(|ui|{
                            for (i,label) in ["Antes do marco","Depois do marco"].iter().enumerate(){
                                ui.label(l(label));
                                ui.add(DragValue::new(&mut span[i]).range(1..=300).suffix(" s"));
                            }
                        });
                    }else{ui.label(l("Sem marcos. O ZIP inclui a captura e as estatísticas."));}
                    ui.separator();
                    ui.add(Label::new(l("O CSV inclui todo o buffer, até as linhas ocultas. Nada é enviado pela internet.")).wrap());
                    ui.horizontal(|ui|{
                        cancel=ui.button(l("Cancelar")).clicked();
                        ok=primary(ui,l("Gerar ZIP"),!self.hist.rows.is_empty() && self.analysis_job.is_none());
                    });
                });
            if ok {
                // The file picker may stay open while incoming frames wait in the queue.
                let end = clock();
                if let Some(path) = destination(true) {
                    if self.in_use(&path) {
                        self.status = "Arquivo em uso.".into();
                        self.window = Some(span);
                        return;
                    }
                    let history = self.hist.clone();
                    let experiment = self.experiment.clone();
                    let simulation = self.sim;
                    self.analysis_job = Some(std::thread::spawn(move || {
                        analysis::export(
                            &path,
                            &history,
                            &selected,
                            span,
                            &experiment,
                            simulation,
                            end,
                        )?;
                        Ok(path)
                    }));
                    self.status = l("Gerando ZIP…").into();
                    return;
                }
            }
            if !cancel {
                self.window = Some(span);
            }
        }
    }
    pub fn monitor(&mut self, ui: &mut Ui) {
        let lang = self.pref.lang;
        let l = |s: &'static str| tr(lang, s);
        ui.horizontal_wrapped(|ui| {
            ui.label(RichText::new(l("Monitor")).size(17.).strong());
            ui.separator();
            if ui
                .button(l(if self.paused.is_some() {
                    "Retomar"
                } else {
                    "Pausar"
                }))
                .clicked()
            {
                self.paused = if self.paused.is_some() {
                    None
                } else {
                    Some(self.hist.last)
                };
                self.rebuild();
            }
            let active = self.filters.iter().filter(|v| !v.is_empty()).count();
            let label = if active > 0 {
                format!("{} ({active})", l("Filtros"))
            } else {
                l("Filtros").to_string()
            };
            ui.toggle_value(&mut self.show_filters, label);
            if ui.button(l("Limpar")).clicked() {
                self.hist.clear();
                self.tx_errors = 0;
                self.rebuild();
            }
            if ui
                .button(l(if self.recorder.is_some() {
                    "Encerrar gravação"
                } else {
                    "Gravar em tempo real"
                }))
                .clicked()
            {
                if let Err(e) = self.recording() {
                    self.status = e.to_string()
                }
            }
            for (sel, label) in [(false, "Salvar buffer"), (true, "Salvar seleção")] {
                if ui
                    .add_enabled(
                        if sel {
                            !self.selected.is_empty()
                        } else {
                            !self.hist.rows.is_empty()
                        },
                        Button::new(l(label)),
                    )
                    .clicked()
                {
                    if let Err(e) = self.export(sel) {
                        self.status = e.to_string()
                    }
                }
            }
            if ui
                .checkbox(&mut self.device_time, l("Tempo ECAN"))
                .changed()
            {
                self.filters[1].clear();
                self.filters[2].clear();
                self.rebuild();
            }
        });
        ui.horizontal_wrapped(|ui| {
            let note = ui.add(
                TextEdit::singleline(&mut self.note)
                    .desired_width((ui.available_width() - 465.).clamp(220., 690.))
                    .margin(Margin::symmetric(8, 6))
                    .char_limit(500)
                    .hint_text(l("Anotação do próximo marco (opcional)")),
            );
            if ui
                .add_enabled(
                    self.ready && self.active != [None, None],
                    Button::new(
                        RichText::new(l("Adicionar marco · F8"))
                            .color(GOLD)
                            .strong(),
                    )
                    .fill(Color32::from_rgb(74, 56, 32)),
                )
                .clicked()
                || (note.lost_focus() && ui.input(|i| i.key_pressed(Key::Enter)))
            {
                self.add_marker()
            }
            if ui
                .add_enabled(
                    self.hist.last_marker.is_some(),
                    Button::new(l("Editar marco · F2")),
                )
                .clicked()
                || ui.input(|i| i.key_pressed(Key::F2))
            {
                self.edit(None)
            }
            if ui
                .add_enabled(
                    !self.hist.rows.is_empty() && self.analysis_job.is_none(),
                    Button::new(l(if self.analysis_job.is_some() {
                        "Gerando ZIP…"
                    } else {
                        "Exportar para IA"
                    })),
                )
                .clicked()
            {
                self.window = Some([5, 5]);
            }
        });
        let cols = [0, if self.device_time { 2 } else { 1 }, 3, 4, 5, 6, 7, 8, 9];
        let widths = [
            64.,
            114.,
            72.,
            113.,
            80.,
            85.,
            82.,
            54.,
            (ui.available_width() - 680.).max(214.),
        ];
        let mut changed = false;
        if self.show_filters {
            ui.horizontal_wrapped(|ui| {
                for &c in &cols[1..] {
                    let w = if c == 9 {
                        125.
                    } else if c == 8 {
                        38.
                    } else if c == 4 {
                        80.
                    } else {
                        70.
                    };
                    changed |= ui
                        .add(
                            TextEdit::singleline(&mut self.filters[c])
                                .desired_width(w)
                                .hint_text(tr(lang, HEAD[c])),
                        )
                        .changed();
                }
                if ui.button(l("Limpar filtros")).clicked() {
                    self.filters = Default::default();
                    changed = true;
                }
            });
        }
        if changed {
            self.rebuild();
        }
        if !ui.ctx().wants_keyboard_input()
            && ui.input(|i| i.events.iter().any(|e| matches!(e, egui::Event::Copy)))
        {
            let text = self
                .selected
                .iter()
                .filter_map(|id| self.hist.get(*id))
                .map(|r| r.values().join("\t"))
                .collect::<Vec<_>>()
                .join("\n");
            ui.ctx().copy_text(text);
        }
        let width = widths.iter().sum::<f32>();
        let mut edit = None;
        ui.spacing_mut().item_spacing.y = 1.;
        ScrollArea::horizontal().show(ui, |ui| {
            let (head, _) = ui.allocate_exact_size(vec2(width, 30.), Sense::hover());
            ui.painter().rect_filled(head, 4., CARD);
            let mut x = head.left() + 6.;
            for (i, c) in cols.iter().enumerate() {
                ui.painter().text(
                    pos2(x, head.center().y),
                    Align2::LEFT_CENTER,
                    tr(lang, HEAD[*c]),
                    FontId::proportional(14.),
                    TEAL,
                );
                x += widths[i];
            }
            if self.visible.is_empty() {
                let empty = if self.hist.rows.is_empty() {
                    "Sem mensagens"
                } else {
                    "Nenhum resultado"
                };
                ui.add_space(22.);
                ui.vertical_centered(|ui| {
                    ui.weak(l(empty));
                });
            }
            ScrollArea::vertical()
                .stick_to_bottom(self.paused.is_none())
                .show_rows(ui, 25., self.visible.len(), |ui, range| {
                    for idx in range {
                        let id = self.visible[idx];
                        let Some(r) = self.hist.get(id) else { continue };
                        let (rect, response) =
                            ui.allocate_exact_size(vec2(width, 25.), Sense::click());
                        let mark = r.mark();
                        let selected = self.selected.contains(&id);
                        let fill = if selected {
                            Color32::from_rgb(39, 91, 108)
                        } else if mark {
                            Color32::from_rgb(78, 56, 25)
                        } else if response.hovered() {
                            Color32::from_rgb(43, 60, 80)
                        } else if idx % 2 == 0 {
                            CARD
                        } else {
                            INK
                        };
                        ui.painter().rect_filled(rect, 1., fill);
                        if mark || selected {
                            ui.painter().rect_filled(
                                Rect::from_min_size(rect.min, vec2(3., 25.)),
                                1.,
                                if mark { GOLD } else { TEAL },
                            );
                        }
                        let mut values = r.values();
                        if mark {
                            values[2] = values[1].clone();
                            values[5] = l("Marco").into();
                        }
                        let mut x = rect.left();
                        for (i, c) in cols.iter().enumerate() {
                            let color = if mark {
                                GOLD
                            } else if *c == 7 && values[7] == "Rx" {
                                TEAL
                            } else if *c == 7 {
                                Color32::from_rgb(148, 194, 255)
                            } else {
                                Color32::from_rgb(222, 231, 244)
                            };
                            let region =
                                Rect::from_min_size(pos2(x, rect.top()), vec2(widths[i], 25.));
                            ui.painter()
                                .with_clip_rect(region.intersect(ui.clip_rect()))
                                .text(
                                    pos2(x + 6., rect.center().y),
                                    Align2::LEFT_CENTER,
                                    &values[*c],
                                    FontId::monospace(13.),
                                    color,
                                );
                            x += widths[i];
                        }
                        if response.clicked() {
                            let mods = ui.input(|i| i.modifiers);
                            if mods.shift {
                                let other = self.anchor.unwrap_or(id);
                                self.selected = self
                                    .visible
                                    .iter()
                                    .copied()
                                    .filter(|a| *a >= other.min(id) && *a <= other.max(id))
                                    .collect();
                            } else {
                                if !mods.command {
                                    self.selected.clear();
                                }
                                if !self.selected.insert(id) {
                                    self.selected.remove(&id);
                                }
                                self.anchor = Some(id);
                            }
                        }
                        if mark && response.double_clicked() {
                            edit = Some(id)
                        }
                        if mark {
                            response.on_hover_text(format!(
                                "{}   ·   {}",
                                l("Editar marco · F2"),
                                values[9]
                            ));
                        }
                    }
                });
        });
        if let Some(id) = edit {
            self.edit(Some(id))
        }
    }
}
