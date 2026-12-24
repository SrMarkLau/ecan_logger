#![cfg_attr(target_os = "windows", windows_subsystem = "windows")]
mod analysis;
mod capture;
mod lang;
mod monitor;
mod ports;
mod protocol;
mod storage;
#[cfg(test)]
mod tests;
mod transmit;
use capture::History;
use capture::*;
use eframe::egui::{self, *};
use lang::tr;
use protocol::Link;
use protocol::*;
use serde::{Deserialize, Serialize};
use std::{
    collections::{BTreeSet, VecDeque},
    time::Duration,
};
const TEAL: Color32 = Color32::from_rgb(116, 228, 206);
const GOLD: Color32 = Color32::from_rgb(255, 211, 125);
const INK: Color32 = Color32::from_rgb(17, 27, 40);
const CARD: Color32 = Color32::from_rgb(29, 43, 61);
fn primary(ui: &mut Ui, label: &str, enabled: bool) -> bool {
    ui.add_enabled(
        enabled,
        Button::new(RichText::new(label).color(INK).strong()).fill(TEAL),
    )
    .clicked()
}
fn card(ui: &mut Ui, f: impl FnOnce(&mut Ui)) {
    egui::Frame::new()
        .fill(CARD)
        .corner_radius(9)
        .inner_margin(15)
        .show(ui, |ui| {
            ui.set_min_width(ui.available_width());
            f(ui);
        });
}
#[derive(Serialize, Deserialize)]
struct Pref {
    port: String,
    baud: u32,
    rates: [usize; 2],
    custom: [[u16; 3]; 2],
    lang: usize,
}
impl Default for Pref {
    fn default() -> Self {
        Self {
            port: String::new(),
            baud: 9600,
            rates: [2, 2],
            custom: [PRESETS[2]; 2],
            lang: 0,
        }
    }
}
#[derive(Default)]
struct App {
    pref: Pref,
    sim: bool,
    ports: ports::PortList,
    tab: usize,
    help: bool,
    link: Option<Link>,
    ready: bool,
    closing: bool,
    device: String,
    session: u64,
    active: [Option<[u16; 3]>; 2],
    stats: [Stats; 2],
    target: [f64; 2],
    status: String,
    tx_errors: u64,
    hist: History,
    visible: VecDeque<u64>,
    selected: BTreeSet<u64>,
    anchor: Option<u64>,
    paused: Option<u64>,
    filters: [String; 10],
    device_time: bool,
    note: String,
    number: u64,
    editing: Option<(u64, String)>,
    focus_edit: bool,
    recorder: Option<Log>,
    window: Option<[u32; 2]>,
    experiment: analysis::Experiment,
    analysis_job: Option<std::thread::JoinHandle<std::io::Result<std::path::PathBuf>>>,
    form: transmit::Form,
    items: Vec<Item>,
    chosen: Option<usize>,
    busy: bool,
    show_list: bool,
    hide_editor: bool,
    show_filters: bool,
    smoke: bool,
    smoke_ticks: u32,
}
impl App {
    fn send_cmd(&mut self, cmd: Cmd) {
        if self.link.as_ref().is_none_or(|l| l.tx.send(cmd).is_err()) {
            self.status = "Conexão indisponível.".into();
            self.busy = false
        }
    }
    fn connect(&mut self) {
        if !self.sim && !self.ports.contains(&self.pref.port) {
            self.status = "Escolha a porta USB.".into();
            return;
        }
        self.link = Some(Link::start(
            self.pref.port.trim().to_string(),
            self.pref.baud,
            self.sim,
        ));
        self.status = "Conectando…".into();
    }
    fn pump(&mut self) {
        let mut flush = false;
        for _ in 0..16384 {
            let Some(link) = self.link.as_ref() else {
                break;
            };
            let msg = match link.rx.try_recv() {
                Ok(msg) => msg,
                Err(std::sync::mpsc::TryRecvError::Empty) => break,
                Err(std::sync::mpsc::TryRecvError::Disconnected) => Msg::Closed,
            };
            match msg {
                Msg::Ready(s) => {
                    self.ready = true;
                    self.device = s;
                    self.session = clock();
                    self.status = "Conectado. Escolha as taxas e abra os canais.".into()
                }
                Msg::Set(c, t) => {
                    self.active[c as usize - 1] = t;
                    self.stats[c as usize - 1] = Stats::default();
                    self.status = format!(
                        "CAN{c} · {}",
                        if t.is_some() {
                            "configuração aplicada"
                        } else {
                            "fechado"
                        }
                    )
                }
                Msg::Stats(c, s) => self.stats[c as usize - 1] = s,
                Msg::TxError(c) => {
                    self.tx_errors += 1;
                    self.status =
                        format!("CAN{c} · O aparelho informou falha de transmissão (FF 05).")
                }
                Msg::Error(s) => {
                    self.busy = false;
                    self.status = s
                }
                Msg::Done(n) => {
                    self.busy = false;
                    self.status = format!("Sequência encerrada · {n} escrita(s) USB")
                }
                Msg::Closed => {
                    self.hist.ends.insert(self.session, clock());
                    self.ports.refresh();
                    self.link = None;
                    self.ready = false;
                    self.active = [None; 2];
                    self.closing = false;
                    self.busy = false;
                    self.stats = Default::default();
                    break;
                }
                Msg::Row(mut r) => {
                    r.rates = self.active.map(|t| t.map(speed));
                    self.hist.push(r, self.session);
                    let r = self.hist.rows.back().unwrap();
                    if self.paused.is_none() && r.matches(&self.filters) {
                        self.visible.push_back(r.id)
                    }
                    let first = self.hist.rows.front().unwrap().id;
                    while self.visible.front().is_some_and(|v| *v < first) {
                        self.visible.pop_front();
                    }
                    while self.selected.first().is_some_and(|v| *v < first) {
                        self.selected.pop_first();
                    }
                    if let Some(log) = &mut self.recorder {
                        if let Err(e) = log.push(r) {
                            self.status = format!("Gravação interrompida · {e}");
                            self.recorder = None;
                        } else {
                            flush = true
                        }
                    }
                }
            }
        }
        if flush {
            if let Some(log) = &mut self.recorder {
                if let Err(e) = log.flush() {
                    self.status = e.to_string();
                    self.recorder = None
                }
            }
        }
    }
    fn device_ui(&mut self, ui: &mut Ui) {
        let lang = self.pref.lang;
        let l = |s: &'static str| tr(lang, s);
        let muted = Color32::from_rgb(166, 188, 210);
        ScrollArea::vertical()
            .id_salt("device_scroll")
            .show(ui, |ui| {
                card(ui, |ui| {
                    ui.horizontal(|ui| {
                        ui.heading(RichText::new(l("Conexão USB")).strong());
                        ui.with_layout(Layout::right_to_left(Align::Center), |ui| {
                            let state = if self.closing {
                                "Desconectando"
                            } else if self.ready {
                                "conectado"
                            } else if self.link.is_some() {
                                "Conectando"
                            } else {
                                "desconectado"
                            };
                            ui.colored_label(
                                if self.ready { TEAL } else { muted },
                                format!("●  {}", l(state)),
                            );
                        });
                    });
                    ui.separator();
                    ui.horizontal_wrapped(|ui| {
                        if self.ready {
                            let source = if self.sim {
                                l("Simulação")
                            } else {
                                &self.pref.port
                            };
                            ui.label(RichText::new(source).strong().size(17.));
                            ui.separator();
                            ui.label(&self.device);
                            ui.colored_label(muted, format!("{} baud   ·   8N1", self.pref.baud));
                        } else {
                            ui.add_enabled_ui(self.link.is_none(), |ui| {
                                if self.sim {
                                    ui.colored_label(GOLD, l("Simulação"));
                                } else {
                                    ui.label(l("Porta"));
                                    let found = !self.ports.names.is_empty();
                                    let current = if found {
                                        self.pref.port.clone()
                                    } else if self.ports.scanning() {
                                        l("Buscando portas…").into()
                                    } else {
                                        l("Nenhuma porta encontrada").into()
                                    };
                                    ui.add_enabled_ui(found, |ui| {
                                        ComboBox::from_id_salt("ports")
                                            .width(195.)
                                            .selected_text(current)
                                            .show_ui(ui, |ui| {
                                                for p in &self.ports.names {
                                                    if ui
                                                        .selectable_value(
                                                            &mut self.pref.port,
                                                            p.clone(),
                                                            p,
                                                        )
                                                        .clicked()
                                                    {
                                                        self.ports.manual = true;
                                                    }
                                                }
                                            });
                                    });
                                    if ui.button(l("Atualizar portas")).clicked() {
                                        self.ports.refresh();
                                    }
                                }
                                ui.label(l("Velocidade USB"));
                                ComboBox::from_id_salt("baud")
                                    .selected_text(format!("{}", self.pref.baud))
                                    .show_ui(ui, |ui| {
                                        for v in USB {
                                            ui.selectable_value(
                                                &mut self.pref.baud,
                                                v,
                                                v.to_string(),
                                            );
                                        }
                                    });
                            });
                        }
                        ui.with_layout(Layout::right_to_left(Align::Center), |ui| {
                            if self.link.is_none() {
                                if primary(
                                    ui,
                                    l("Conectar"),
                                    self.sim || self.ports.contains(&self.pref.port),
                                ) {
                                    self.connect()
                                }
                            } else if ui
                                .add_enabled(!self.closing, Button::new(l("Desconectar")))
                                .clicked()
                            {
                                self.closing = true;
                                self.send_cmd(Cmd::Close(false));
                            }
                        });
                    });
                });
                ui.add_space(14.);
                ui.columns(2, |cols| {
                    for (i, ui) in cols.iter_mut().enumerate() {
                        ui.push_id(i, |ui| {
                            card(ui, |ui| {
                                ui.horizontal(|ui| {
                                    ui.label(
                                        RichText::new(format!("CAN{}", i + 1)).size(21.).strong(),
                                    );
                                    ui.with_layout(Layout::right_to_left(Align::Center), |ui| {
                                        if let Some(t) = self.active[i] {
                                            ui.colored_label(
                                                TEAL,
                                                format!(
                                                    "●  {}  ·  {} kbit/s",
                                                    l("Aberto"),
                                                    (speed(t) * 1000.).round() / 1000.
                                                ),
                                            );
                                        } else {
                                            ui.colored_label(muted, l("Fechado"));
                                        }
                                    });
                                });
                                ui.separator();
                                ui.colored_label(muted, l("Taxa desejada"));
                                let rate = &mut self.pref.rates[i];
                                let name = |n: usize| {
                                    if n < 10 {
                                        format!("{} kbit/s", RATES[n])
                                    } else {
                                        l("Personalizada").to_string()
                                    }
                                };
                                ComboBox::from_id_salt("can")
                                    .selected_text(name(*rate))
                                    .width(ui.available_width())
                                    .show_ui(ui, |ui| {
                                        for n in 0..=10 {
                                            ui.selectable_value(rate, n, name(n));
                                        }
                                    });
                                let t = if *rate == 10 {
                                    let timing = &mut self.pref.custom[i];
                                    ui.horizontal_wrapped(|ui| {
                                        ui.label(l("Taxa desejada"));
                                        ui.add(
                                            DragValue::new(&mut self.target[i])
                                                .range(5.0..=1000.)
                                                .suffix(" kbit/s"),
                                        );
                                        if ui.button(l("Calcular")).clicked() {
                                            *timing = best(self.target[i])
                                        }
                                    });
                                    ui.horizontal_wrapped(|ui| {
                                        for (j, (label, range)) in
                                            [("PRE", 1..=1024), ("TBS1", 0..=15), ("TBS2", 0..=7)]
                                                .into_iter()
                                                .enumerate()
                                        {
                                            ui.label(label);
                                            ui.add(DragValue::new(&mut timing[j]).range(range));
                                        }
                                    });
                                    *timing
                                } else {
                                    PRESETS[*rate]
                                };
                                if *rate == 10 {
                                    ui.add_space(3.);
                                    ui.horizontal_wrapped(|ui| {
                                        ui.colored_label(muted, l("Amostragem"));
                                        ui.label(
                                            RichText::new(format!("{:.1}%", sample(t))).strong(),
                                        );
                                        ui.separator();
                                        ui.colored_label(TEAL, format!("{:.3} kbit/s", speed(t)));
                                    });
                                }
                                ui.separator();
                                let allow = self.ready && !self.busy && !self.closing;
                                ui.horizontal_wrapped(|ui| {
                                    if primary(ui, l("Aplicar e abrir"), allow) {
                                        self.send_cmd(Cmd::Set(i as u8 + 1, Some(t)))
                                    }
                                    if ui
                                        .add_enabled(
                                            allow && self.active[i].is_some(),
                                            Button::new(l("Fechar canal")),
                                        )
                                        .clicked()
                                    {
                                        self.send_cmd(Cmd::Set(i as u8 + 1, None))
                                    }
                                });
                            })
                        });
                    }
                });
            });
    }
    fn utilization(&self, ui: &mut Ui) {
        let muted = Color32::from_rgb(166, 188, 210);
        ScrollArea::vertical()
            .id_salt("usage_scroll")
            .show(ui, |ui| {
                for (i, s) in self.stats.iter().enumerate() {
                    card(ui, |ui| {
                        let active = self.active[i].is_some();
                        ui.horizontal(|ui| {
                            ui.label(RichText::new(format!("CAN{}", i + 1)).size(21.).strong());
                            ui.with_layout(Layout::right_to_left(Align::Center), |ui| {
                                if let Some(t) = self.active[i] {
                                    ui.colored_label(
                                        TEAL,
                                        format!(
                                            "●  {}  ·  {} kbit/s",
                                            tr(self.pref.lang, "Aberto"),
                                            (speed(t) * 1000.).round() / 1000.
                                        ),
                                    );
                                } else {
                                    ui.colored_label(muted, tr(self.pref.lang, "Fechado"));
                                }
                            });
                        });
                        ui.separator();
                        ui.columns(3, |cols| {
                            for (col, (key, value, color)) in cols.iter_mut().zip([
                                ("Ocupação", format!("{:.2}%", s.percent), TEAL),
                                ("Quadros por segundo", s.fps.to_string(), Color32::WHITE),
                                (
                                    "Erros do barramento",
                                    s.errors.to_string(),
                                    if s.errors > 0 { GOLD } else { Color32::WHITE },
                                ),
                            ]) {
                                col.colored_label(muted, tr(self.pref.lang, key));
                                col.label(
                                    RichText::new(if active { value } else { "—".into() })
                                        .size(26.)
                                        .monospace()
                                        .color(if active { color } else { muted }),
                                );
                            }
                        });
                        let (track, _) =
                            ui.allocate_exact_size(vec2(ui.available_width(), 8.), Sense::hover());
                        ui.painter().rect_filled(track, 4., INK);
                        if active && s.percent > 0. {
                            let fill = Rect::from_min_size(
                                track.min,
                                vec2(track.width() * (s.percent / 100.).min(1.), track.height()),
                            );
                            ui.painter().rect_filled(fill, 4., TEAL);
                        }
                    });
                    ui.add_space(12.);
                }
            });
    }
}
impl eframe::App for App {
    fn save(&mut self, s: &mut dyn eframe::Storage) {
        if !self.smoke {
            eframe::set_value(s, "settings", &self.pref);
        }
    }
    fn update(&mut self, ctx: &Context, _: &mut eframe::Frame) {
        self.pump();
        if !self.sim && self.link.is_none() {
            self.ports.update(ctx, &mut self.pref.port);
        }
        if self.analysis_job.as_ref().is_some_and(|j| j.is_finished()) {
            let job = self.analysis_job.take().unwrap();
            self.status = match job.join() {
                Ok(Ok(p)) => format!("{} {}", tr(self.pref.lang, "ZIP salvo em"), p.display()),
                Ok(Err(e)) => format!("{} {e}", tr(self.pref.lang, "Falha ao exportar.")),
                Err(_) => tr(self.pref.lang, "Falha ao exportar.").into(),
            };
        }
        if self.link.is_some() || self.smoke || self.analysis_job.is_some() {
            ctx.request_repaint_after(Duration::from_millis(25));
        }
        if self.smoke {
            self.smoke_ticks += 1;
            self.demo(ctx);
            if self.smoke_ticks
                > if std::env::var_os("ECAN_LAYOUT_TEST").is_some() {
                    194
                } else {
                    62
                }
            {
                ctx.send_viewport_cmd(ViewportCommand::Close)
            }
        }
        self.render(ctx);
    }
}
impl App {
    fn render(&mut self, ctx: &Context) {
        if ctx.input(|i| i.key_pressed(Key::F8)) {
            self.add_marker();
        }
        let lang = self.pref.lang;
        TopBottomPanel::top("brand")
            .frame(
                egui::Frame::new()
                    .fill(INK)
                    .inner_margin(Margin::symmetric(16, 12)),
            )
            .show(ctx, |ui| {
                ui.horizontal(|ui| {
                    let (logo, _) = ui.allocate_exact_size(vec2(32., 32.), Sense::hover());
                    ui.painter().rect_filled(logo, 8., TEAL);
                    let points = [
                        (4., 20.),
                        (10., 20.),
                        (10., 11.),
                        (16., 11.),
                        (16., 21.),
                        (22., 21.),
                        (22., 12.),
                        (28., 12.),
                    ];
                    ui.painter().add(Shape::line(
                        points
                            .iter()
                            .map(|(x, y)| logo.min + vec2(*x, *y))
                            .collect(),
                        Stroke::new(2.4_f32, INK),
                    ));
                    ui.label(RichText::new("ECAN").color(TEAL).size(21.).strong());
                    ui.label(
                        RichText::new("Logger")
                            .size(21.)
                            .strong()
                            .color(Color32::WHITE),
                    );
                    ui.add_space(14.);
                    for (i, title) in ["Dispositivo", "Monitor e transmissão", "Utilização"]
                        .iter()
                        .enumerate()
                    {
                        let selected = self.tab == i;
                        let response = ui.selectable_label(
                            selected,
                            RichText::new(tr(lang, title)).size(15.).strong(),
                        );
                        if response.clicked() {
                            self.tab = i
                        }
                        if selected {
                            let r = response.rect;
                            ui.painter().line_segment(
                                [
                                    r.left_bottom() + vec2(3., 10.),
                                    r.right_bottom() + vec2(-3., 10.),
                                ],
                                Stroke::new(2_f32, TEAL),
                            );
                        }
                    }
                    ui.with_layout(Layout::right_to_left(Align::Center), |ui| {
                        if ui.button(tr(lang, "Ajuda")).clicked() {
                            self.help = true
                        }
                        ComboBox::from_id_salt("lang")
                            .width(95.)
                            .selected_text(["Português", "English", "中文"][lang])
                            .show_ui(ui, |ui| {
                                for (i, s) in ["Português", "English", "中文"].iter().enumerate()
                                {
                                    ui.selectable_value(&mut self.pref.lang, i, *s);
                                }
                            });
                        let state = tr(
                            lang,
                            if self.ready {
                                "conectado"
                            } else {
                                "desconectado"
                            },
                        );
                        let source = if self.sim {
                            tr(lang, "Simulação")
                        } else {
                            &self.pref.port
                        };
                        let color = if self.sim {
                            GOLD
                        } else if self.ready {
                            TEAL
                        } else {
                            Color32::LIGHT_GRAY
                        };
                        ui.colored_label(color, format!("●  {source}  ·  {state}"));
                    });
                });
            });
        TopBottomPanel::bottom("status")
            .frame(egui::Frame::new().fill(INK).inner_margin(10))
            .show(ctx, |ui| {
                ui.horizontal_wrapped(|ui| {
                    ui.colored_label(TEAL, format!("Rx  {}", self.hist.rx));
                    ui.colored_label(
                        Color32::from_rgb(148, 194, 255),
                        format!("Tx USB  {}", self.hist.tx),
                    );
                    ui.separator();
                    ui.label(format!(
                        "{}  {}     {}  {}     Buffer  {}",
                        tr(lang, "Erros Tx"),
                        self.tx_errors,
                        tr(lang, "Barramento"),
                        self.stats.iter().map(|s| s.errors as u64).sum::<u64>(),
                        self.hist.rows.len()
                    ));
                    if self.recorder.is_some() {
                        ui.colored_label(GOLD, "● REC");
                    }
                });
                if !self.status.is_empty() {
                    ui.label(
                        RichText::new(&self.status)
                            .size(13.)
                            .color(Color32::from_rgb(177, 195, 216)),
                    );
                }
            });
        CentralPanel::default()
            .frame(
                egui::Frame::new()
                    .fill(Color32::from_rgb(21, 32, 47))
                    .inner_margin(16),
            )
            .show(ctx, |ui| match self.tab {
                0 => self.device_ui(ui),
                1 => {
                    if self.hide_editor && !self.busy {
                        if ui.button(format!("+ {}", tr(lang, "Quadro CAN"))).clicked() {
                            self.hide_editor = false;
                        }
                    } else {
                        self.transmit(ui);
                    }
                    ui.add_space(4.);
                    self.monitor(ui);
                }
                _ => self.utilization(ui),
            });
        if self.tab == 1 && self.show_list {
            let mut open = true;
            Window::new(tr(lang, "Lista de transmissão"))
                .open(&mut open)
                .default_size([800., 230.])
                .show(ctx, |ui| self.transmit_list(ui));
            self.show_list = open;
        }
        self.dialogs(ctx);
        Window::new(tr(lang,"Ajuda")).open(&mut self.help).show(ctx,|ui|{
 ui.label("ECAN Logger   /   Rust  •  ECAN-U01");
 ui.label("Escolha a porta, conecte e abra cada canal na taxa correta.\nTx USB registra a escrita local. Rx vem do aparelho.\nF8 cria um marco. F2 ou dois cliques editam o nome.\nCtrl+C copia a seleção. Pausar mantém a gravação ativa.\nUse --simulate para testar sem hardware.");
 });
    }
}
impl Drop for App {
    fn drop(&mut self) {
        if let Some(l) = &mut self.link {
            l.shutdown();
            // Drain queued records before finalizing a live CSV or TXT file.
            while self.link.is_some() {
                self.pump();
            }
        }
        if let Some(job) = self.analysis_job.take() {
            let _ = job.join();
        }
        if let Some(log) = self.recorder.take() {
            if let Err(e) = log.finish() {
                eprintln!("{e}")
            }
        }
    }
}

fn main() -> eframe::Result {
    let smoke = std::env::args().any(|a| a == "--smoke-test");
    let sim = smoke || std::env::args().any(|a| a == "--simulate");
    let icon =
        eframe::icon_data::from_png_bytes(include_bytes!("../assets/ecan-logger.png")).unwrap();
    let options = eframe::NativeOptions {
        viewport: ViewportBuilder::default()
            .with_inner_size([1170., 770.])
            .with_min_inner_size([940., 640.])
            .with_icon(icon),
        ..Default::default()
    };
    eframe::run_native(
        if sim {
            "ECAN Logger · Simulação"
        } else {
            "ECAN Logger"
        },
        options,
        Box::new(move |cc| {
            cc.egui_ctx.set_theme(Theme::Dark);
            let mut style = (*cc.egui_ctx.style()).clone();
            style.visuals = Visuals::dark();
            style.visuals.selection.bg_fill = Color32::from_rgb(36, 97, 101);
            style.visuals.widgets.inactive.bg_fill = Color32::from_rgb(43, 62, 84);
            style.visuals.widgets.inactive.weak_bg_fill = Color32::from_rgb(43, 62, 84);
            style.visuals.extreme_bg_color = Color32::from_rgb(14, 25, 39);
            style.visuals.widgets.inactive.bg_stroke =
                Stroke::new(1_f32, Color32::from_rgb(58, 78, 101));
            style.spacing.text_edit_width = 165.;
            style.visuals.widgets.hovered.weak_bg_fill = Color32::from_rgb(58, 84, 104);
            style
                .text_styles
                .insert(TextStyle::Body, FontId::proportional(14.));
            style
                .text_styles
                .insert(TextStyle::Button, FontId::proportional(14.));
            style.visuals.override_text_color = Some(Color32::from_rgb(225, 234, 246));
            style.spacing.item_spacing = vec2(8., 8.);
            style.spacing.button_padding = vec2(11., 7.);
            style.spacing.interact_size.y = 30.;
            cc.egui_ctx.set_style_of(Theme::Dark, style);
            let mut fonts = FontDefinitions::default();
            for path in [
                "C:/Windows/Fonts/msyh.ttc",
                "/System/Library/Fonts/PingFang.ttc",
                "/usr/share/fonts/opentype/noto/NotoSansCJK-Regular.ttc",
            ] {
                if let Ok(data) = std::fs::read(path) {
                    fonts
                        .font_data
                        .insert("cjk".into(), FontData::from_owned(data).into());
                    fonts
                        .families
                        .get_mut(&FontFamily::Proportional)
                        .unwrap()
                        .push("cjk".into());
                    break;
                }
            }
            cc.egui_ctx.set_fonts(fonts);
            let mut a = App::default();
            a.sim = sim;
            a.smoke = smoke;
            if smoke {
                a.pref.lang = match std::env::var("ECAN_PREVIEW_LANG").as_deref() {
                    Ok("en") => 1,
                    Ok("zh-CN") => 2,
                    _ => 0,
                };
            }
            a.target = [500.; 2];
            if !smoke {
                a.pref = cc
                    .storage
                    .and_then(|s| eframe::get_value(s, "settings"))
                    .unwrap_or_default();
            }
            if a.pref.lang > 2
                || a.pref.rates.iter().any(|n| *n > 10)
                || !USB.contains(&a.pref.baud)
                || a.pref
                    .custom
                    .iter()
                    .any(|t| !(1..=1024).contains(&t[0]) || t[1] > 15 || t[2] > 7)
            {
                a.pref = Pref::default()
            }
            if smoke {
                a.connect()
            }
            Ok(Box::new(a))
        }),
    )
}

// Exercise only the simulator. Screenshots are opt-in for documentation builds.
impl App {
    fn demo(&mut self, ctx: &Context) {
        let layout_test = std::env::var_os("ECAN_LAYOUT_TEST").is_some();
        let cycle = if layout_test {
            (self.smoke_ticks / 48).min(3)
        } else {
            0
        };
        let phase = if layout_test {
            (self.smoke_ticks as usize / 12) % 4
        } else {
            ((self.smoke_ticks / 12) as usize).min(4)
        };
        if layout_test && self.smoke_ticks % 48 == 1 {
            ctx.send_viewport_cmd(ViewportCommand::Maximized(cycle == 2));
            self.show_filters = cycle == 3;
        }
        if layout_test && self.smoke_ticks % 48 == 3 && cycle != 2 {
            ctx.send_viewport_cmd(ViewportCommand::InnerSize(if cycle == 1 {
                vec2(1170., 770.)
            } else {
                vec2(940., 640.)
            }));
        }
        self.tab = [0, 1, 1, 2, 1][phase];
        if phase == 4 && self.smoke_ticks == 48 {
            self.window = Some([5, 5]);
            self.experiment.objetivo = [
                "Comparar os estados do farol",
                "Compare headlight states",
                "对比前灯状态",
            ][self.pref.lang]
                .into();
        }
        self.show_list = phase == 2;
        if self.smoke_ticks == 2 {
            for ch in 1..=2 {
                self.send_cmd(Cmd::Set(ch, Some(PRESETS[2])));
            }
        }
        if self.smoke_ticks == 5 {
            for i in 0..8 {
                if i == 4 {
                    self.send_cmd(Cmd::Mark(
                        1,
                        ["Farol ligado", "Headlights on", "打开前灯"][self.pref.lang].into(),
                    ))
                }
                let item = Item {
                    name: format!("{} {}", ["Teste", "Test", "测试"][self.pref.lang], i + 1),
                    frame: protocol::Frame {
                        channel: 1,
                        can_id: 0x241 + i % 3,
                        dlc: 8,
                        data: vec![i as u8, 0, 16, 0, 4, 18, 0, 0],
                        ..Default::default()
                    },
                    repeat: 1,
                    milliseconds: 10,
                    id_increment: false,
                    data_increment: false,
                };
                if i < 3 {
                    self.items.push(item.clone())
                }
                self.form.load(item.clone());
                self.send_cmd(Cmd::Send(vec![item]));
            }
            self.number = 1;
        }
        let Some(dir) = std::env::var_os("ECAN_PREVIEW_DIR") else {
            return;
        };
        if self.smoke_ticks % 12 == 9 {
            ctx.send_viewport_cmd(ViewportCommand::Screenshot(Default::default()));
        }
        ctx.input(|input| {
            for e in &input.events {
                if let egui::Event::Screenshot { image, .. } = e {
                    let name =
                        ["device.png", "monitor.png", "tx.png", "usage.png", "ai.png"][phase];
                    let path = std::path::PathBuf::from(&dir).join(if layout_test {
                        format!("{cycle}-{}x{}-{name}", image.width(), image.height())
                    } else {
                        name.into()
                    });
                    if let Ok(file) = std::fs::File::create(path) {
                        let mut enc =
                            png::Encoder::new(file, image.width() as u32, image.height() as u32);
                        enc.set_color(png::ColorType::Rgba);
                        enc.set_depth(png::BitDepth::Eight);
                        if let Ok(mut w) = enc.write_header() {
                            let _ = w.write_image_data(image.as_raw());
                        }
                    }
                }
            }
        });
    }
}
