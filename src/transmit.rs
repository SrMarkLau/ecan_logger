use super::*;
use crate::protocol::Frame;
use rfd::FileDialog;
pub struct Form {
    pub item: Item,
    id: String,
    data: String,
    decimal: bool,
}
impl Default for Form {
    fn default() -> Self {
        Self {
            item: Item {
                name: String::new(),
                frame: Frame {
                    channel: 1,
                    dlc: 8,
                    ..Default::default()
                },
                repeat: 1,
                milliseconds: 10,
                id_increment: false,
                data_increment: false,
            },
            id: String::new(),
            data: String::new(),
            decimal: false,
        }
    }
}
impl Form {
    pub fn value(&self) -> Result<Item, String> {
        let mut v = self.item.clone();
        let f = &mut v.frame;
        if self.id.is_empty() {
            return Err("Preencha o ID hexadecimal do quadro. Exemplo: 123.".into());
        }
        f.can_id = u32::from_str_radix(&self.id, 16).map_err(|_| "Confira o ID hexadecimal.")?;
        f.data = if f.remote {
            vec![]
        } else {
            parse(&self.data, self.decimal)?
        };
        if !f.remote && f.dlc > 0 && f.data.is_empty() {
            return Err("Preencha os dados do quadro.".into());
        }
        if f.data.len() > f.dlc as usize {
            return Err("Os dados excedem o DLC. Remova bytes ou aumente o DLC.".into());
        }
        if !f.remote {
            f.data.resize(f.dlc as usize, 0);
        }
        if !v.valid() {
            return Err("Confira o ID, o canal e as repetições.".into());
        }
        Ok(v)
    }
    pub fn load(&mut self, item: Item) {
        self.id = clean_id(&format!("{:X}", item.frame.can_id), item.frame.extended);
        self.data = display(&item.frame.data, self.decimal);
        self.item = item;
    }
}
fn display(d: &[u8], dec: bool) -> String {
    if dec {
        d.iter().map(u8::to_string).collect::<Vec<_>>().join(" ")
    } else {
        hex(d)
    }
}
fn cursor_end(ui: &Ui, id: Id, n: usize) {
    if let Some(mut st) = TextEdit::load_state(ui.ctx(), id) {
        st.cursor.set_char_range(Some(egui::text::CCursorRange::one(
            egui::text::CCursor::new(n),
        )));
        st.store(ui.ctx(), id);
    }
}
impl App {
    fn transmit_items(&mut self, v: Vec<Item>) {
        if !self.ready || self.closing || self.busy || v.is_empty() {
            return;
        }
        if let Err(message) = validate_batch(&v, &self.active) {
            self.status = message;
            return;
        }
        self.busy = true;
        self.status = "Enviando…".into();
        self.send_cmd(Cmd::Send(v));
    }
    pub fn transmit(&mut self, ui: &mut Ui) {
        let lang = self.pref.lang;
        let l = |s: &'static str| tr(lang, s);
        let mut action = 0;
        card(ui, |ui| {
            ui.horizontal_wrapped(|ui| {
                if ui
                    .add_enabled(
                        !self.busy,
                        Button::new(
                            RichText::new(format!("−  {}", l("Quadro CAN")))
                                .size(16.)
                                .strong(),
                        )
                        .frame(false),
                    )
                    .clicked()
                {
                    self.hide_editor = true;
                }
                ui.separator();
                for (i, t) in self.active.iter().enumerate() {
                    ui.colored_label(
                        if t.is_some() { TEAL } else { GOLD },
                        format!(
                            "●  CAN{}   {}",
                            i + 1,
                            t.map(|v| format!("{} kbit/s", (speed(v) * 1000.).round() / 1000.))
                                .unwrap_or_else(|| l("Fechado").to_string())
                        ),
                    );
                }
            });
            ui.separator();
            let form = &mut self.form;
            let it = &mut form.item;
            let f = &mut it.frame;
            ui.horizontal_wrapped(|ui| {
                ui.label(l("Nome"));
                ui.add(
                    TextEdit::singleline(&mut it.name)
                        .desired_width((ui.available_width() - 620.).clamp(130., 380.))
                        .margin(Margin::symmetric(8, 6))
                        .hint_text(l("Opcional")),
                );
                for c in 1..=2 {
                    ui.selectable_value(&mut f.channel, c, format!("CAN{c}"));
                }
                ui.separator();
                for (ext, title) in [(false, "Padrão · 11 bits"), (true, "Estendido · 29 bits")]
                {
                    if ui
                        .selectable_value(&mut f.extended, ext, l(title))
                        .changed()
                    {
                        form.id = clean_id(&form.id, ext)
                    }
                }
                ui.checkbox(&mut f.remote, l("Remoto · RTR"));
            });
            ui.horizontal_wrapped(|ui| {
                ui.label(l("ID hexadecimal"));
                let r = ui.add(
                    TextEdit::singleline(&mut form.id)
                        .margin(Margin::symmetric(8, 6))
                        .font(TextStyle::Monospace)
                        .desired_width(112.),
                );
                if r.changed() {
                    form.id = clean_id(&form.id, f.extended);
                    cursor_end(ui, r.id, form.id.len());
                }
                ui.label("DLC");
                if ui.add(DragValue::new(&mut f.dlc).range(0..=8)).changed() && !form.decimal {
                    form.data = group(&form.data, f.dlc);
                }
                ui.label(l("Dados"));
                let d = ui.add_enabled(
                    !f.remote,
                    TextEdit::singleline(&mut form.data)
                        .font(TextStyle::Monospace)
                        .desired_width((ui.available_width() - 548.).clamp(260., 580.))
                        .margin(Margin::symmetric(8, 6)),
                );
                if d.changed() && !form.decimal {
                    form.data = group(&form.data, f.dlc);
                    cursor_end(ui, d.id, form.data.len());
                }
                for (dec, label) in [(false, "HEX"), (true, "DEC")] {
                    if ui.selectable_label(form.decimal == dec, label).clicked()
                        && form.decimal != dec
                    {
                        match parse(&form.data, form.decimal) {
                            Ok(v) => {
                                form.data = display(&v, dec);
                                form.decimal = dec;
                            }
                            Err(e) => self.status = e,
                        }
                    }
                }
            });
            ui.horizontal_wrapped(|ui| {
                ui.label(l("Repetições"));
                ui.add(DragValue::new(&mut it.repeat).range(1..=MAX_BATCH));
                ui.label(l("Intervalo"));
                ui.add(
                    DragValue::new(&mut it.milliseconds)
                        .range(0..=MAX_INTERVAL_MS)
                        .suffix(" ms"),
                );
                ui.checkbox(&mut it.id_increment, l("Incrementar ID"));
                ui.checkbox(&mut it.data_increment, l("Incrementar dados"));
            });
            let valid = form.value().is_ok();
            ui.horizontal_wrapped(|ui| {
                if ui
                    .add_enabled(valid, Button::new(l("Adicionar à lista")))
                    .clicked()
                {
                    action = 1
                }
                if ui
                    .button(format!(
                        "{} ({})",
                        l("Lista de transmissão"),
                        self.items.len()
                    ))
                    .clicked()
                {
                    self.show_list = !self.show_list;
                }
                if ui
                    .add_enabled(
                        valid && self.chosen.is_some(),
                        Button::new(l("Atualizar selecionado")),
                    )
                    .clicked()
                {
                    action = 2
                }
                ui.separator();
                if primary(
                    ui,
                    l("Enviar quadro"),
                    valid && self.ready && !self.busy && !self.closing,
                ) {
                    action = 3
                }
                if self.busy && ui.button(RichText::new(l("Parar")).color(GOLD)).clicked() {
                    self.send_cmd(Cmd::Stop)
                }
            });
        });
        if action != 0 {
            match self.form.value() {
                Err(e) => self.status = tr(lang, &e).into(),
                Ok(it) => match action {
                    1 => {
                        self.items.push(it);
                        self.status = format!("Quadro adicionado à lista · {}", self.items.len());
                    }
                    2 => {
                        if let Some(i) = self.chosen {
                            self.items[i] = it
                        }
                    }
                    _ => self.transmit_items(vec![it]),
                },
            }
        }
    }
    pub fn transmit_list(&mut self, ui: &mut Ui) {
        let lang = self.pref.lang;
        let l = |s: &'static str| tr(lang, s);
        ui.horizontal_wrapped(|ui| {
            if self.busy && ui.button(l("Parar")).clicked() {
                self.send_cmd(Cmd::Stop)
            }
            if ui.button(l("Importar")).clicked() {
                if let Some(p) = FileDialog::new().add_filter("JSON", &["json"]).pick_file() {
                    match crate::storage::load_items(&p) {
                        Ok(v) => {
                            self.items = v;
                            self.chosen = None;
                            self.status = format!("Lista carregada · {} quadros", self.items.len());
                        }
                        Err(message) => self.status = message,
                    }
                }
            }
            if ui.button(l("Exportar")).clicked() {
                if let Some(p) = FileDialog::new()
                    .add_filter("JSON", &["json"])
                    .set_file_name("quadros.json")
                    .save_file()
                {
                    if self.in_use(&p) {
                        self.status = "Arquivo em uso.".into()
                    } else if let Err(e) = crate::storage::save_json(&p, &self.items) {
                        self.status = e.to_string()
                    }
                }
            }
            if ui
                .add_enabled(self.chosen.is_some(), Button::new(l("Remover")))
                .clicked()
            {
                if let Some(i) = self.chosen.take() {
                    self.items.remove(i);
                }
            }
            if primary(
                ui,
                l("Enviar lista"),
                !self.items.is_empty() && self.ready && !self.busy && !self.closing,
            ) {
                self.transmit_items(self.items.clone())
            }
        });
        ui.weak("Dois cliques carregam o quadro no editor. Tx USB indica escrita local.");
        ScrollArea::vertical().show_rows(ui, 30., self.items.len(), |ui, range| {
            for i in range {
                let it = &self.items[i];
                let f = &it.frame;
                let text = format!(
                    "{:03}    CAN{}    0x{:08X}   {}  {}   DLC {}    {:24}   {} × {} ms    {}",
                    i + 1,
                    f.channel,
                    f.can_id,
                    if f.extended { "EXT" } else { "STD" },
                    if f.remote { "RTR" } else { "DATA" },
                    f.dlc,
                    hex(&f.data),
                    it.repeat,
                    it.milliseconds,
                    it.name
                );
                let r =
                    ui.selectable_label(self.chosen == Some(i), RichText::new(text).monospace());
                if r.clicked() {
                    self.chosen = Some(i)
                }
                if r.double_clicked() {
                    self.form.load(it.clone());
                }
            }
        });
    }
}

#[test]
fn empty_payload_requires_remote_or_zero_dlc() {
    let mut form = Form {
        id: "123".into(),
        ..Default::default()
    };
    assert!(form.value().is_err());
    form.decimal = true;
    form.data = ", ".into();
    assert!(form.value().is_err());
    form.item.frame.remote = true;
    assert!(form.value().is_ok());
    form.item.frame.remote = false;
    form.item.frame.dlc = 0;
    assert!(form.value().is_ok());
    form.item.frame.dlc = 2;
    form.data = "0".into();
    assert_eq!(form.value().unwrap().frame.data, [0, 0]);
}
