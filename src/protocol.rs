use crate::capture::{Body, Event, Row};
use serde::{Deserialize, Serialize};
use std::{
    io::{ErrorKind, Read, Write},
    sync::mpsc::{self, Receiver, Sender},
    thread,
    time::{Duration, Instant},
};

pub const USB: [u32; 3] = [9600, 115200, 460800];
pub const MAX_BATCH: u32 = 1_000_000;
pub const MAX_INTERVAL_MS: u32 = 100_000;
const RANK: [u8; 4] = [0x78, 0x46, 0x23, 0x01];
pub const RATES: [u32; 10] = [1000, 800, 500, 250, 125, 100, 50, 20, 10, 5];
pub const PRESETS: [[u16; 3]; 10] = [
    [4, 12, 3],
    [5, 12, 3],
    [8, 12, 3],
    [18, 11, 2],
    [36, 11, 2],
    [40, 13, 2],
    [72, 15, 2],
    [180, 15, 2],
    [360, 15, 2],
    [720, 15, 2],
];
pub fn speed([p, a, b]: [u16; 3]) -> f64 {
    72000.0 / (p as f64 * (3. + a as f64 + b as f64))
}
pub fn sample([_, a, b]: [u16; 3]) -> f64 {
    100. * (a + 2) as f64 / (3 + a + b) as f64
}
pub fn best(target: f64) -> [u16; 3] {
    let mut best = PRESETS[2];
    let mut score = (f64::INFINITY, 100.);
    for a in 0..16 {
        for b in 0..8 {
            let p = 72000. / (target * (3 + a + b) as f64);
            for x in [p.floor(), p.ceil()] {
                let t = [x.clamp(1., 1024.) as u16, a, b];
                let s = ((speed(t) - target).abs(), (sample(t) - 87.5).abs());
                if s < score {
                    best = t;
                    score = s;
                }
            }
        }
    }
    best
}
pub fn config(ch: u8, t: Option<[u16; 3]>) -> [u8; 9] {
    let [p, a, b] = t.unwrap_or_default();
    [
        240,
        2,
        ch,
        p as u8,
        (p >> 8) as u8,
        a as u8,
        b as u8,
        13,
        10,
    ]
}
pub fn hex(d: &[u8]) -> String {
    d.iter()
        .map(|x| format!("{x:02X}"))
        .collect::<Vec<_>>()
        .join(" ")
}
pub fn clean_id(s: &str, ext: bool) -> String {
    let mut value = 0u32;
    let mut any = false;
    for v in s.chars().filter_map(|x| x.to_digit(16)) {
        any = true;
        value = value.saturating_mul(16).saturating_add(v).min(limit(ext));
    }
    if !any {
        String::new()
    } else if ext {
        format!("{value:08X}")
    } else {
        format!("{value:03X}")
    }
}
pub fn group(s: &str, dlc: u8) -> String {
    let mut out = String::new();
    for (i, c) in s
        .chars()
        .filter(char::is_ascii_hexdigit)
        .take(dlc as usize * 2)
        .enumerate()
    {
        if i > 0 && i % 2 == 0 {
            out.push(' ')
        }
        out.push(c.to_ascii_uppercase());
    }
    out
}
pub fn parse(s: &str, decimal: bool) -> Result<Vec<u8>, String> {
    if decimal {
        return s
            .split(|c: char| c.is_whitespace() || c == ',')
            .filter(|s| !s.is_empty())
            .map(|v| {
                v.parse::<u8>()
                    .map_err(|_| "Use números de 0 a 255 separados por espaços.".to_owned())
            })
            .collect();
    }
    let mut digits = String::new();
    for c in s.chars().filter(|c| !c.is_whitespace()) {
        if !c.is_ascii_hexdigit() {
            return Err("Dados HEX inválidos.".into());
        }
        digits.push(c)
    }
    if digits.len() % 2 == 1 {
        digits.push('0')
    }
    (0..digits.len())
        .step_by(2)
        .map(|i| {
            u8::from_str_radix(&digits[i..i + 2], 16).map_err(|_| "Dados HEX inválidos.".to_owned())
        })
        .collect()
}
fn limit(ext: bool) -> u32 {
    if ext {
        0x1fffffff
    } else {
        0x7ff
    }
}
mod data_hex {
    use super::*;
    pub fn serialize<S: serde::Serializer>(data: &[u8], s: S) -> Result<S::Ok, S::Error> {
        s.serialize_str(&hex(data))
    }
    pub fn deserialize<'de, D: serde::Deserializer<'de>>(d: D) -> Result<Vec<u8>, D::Error> {
        parse(&String::deserialize(d)?, false).map_err(serde::de::Error::custom)
    }
}
#[derive(Clone, Debug, Default, Serialize, Deserialize, PartialEq)]
pub struct Frame {
    pub channel: u8,
    pub can_id: u32,
    pub extended: bool,
    pub remote: bool,
    pub dlc: u8,
    #[serde(with = "data_hex")]
    pub data: Vec<u8>,
}
impl Frame {
    pub fn valid(&self) -> bool {
        (1..=2).contains(&self.channel)
            && self.can_id <= limit(self.extended)
            && self.dlc <= 8
            && self.data.len() == if self.remote { 0 } else { self.dlc as usize }
    }
    pub fn packet(&self) -> [u8; 20] {
        let mut buf = [0; 20];
        buf[..4].copy_from_slice(&[
            240,
            5,
            self.channel,
            self.dlc | ((self.extended as u8) << 7) | ((self.remote as u8) << 6),
        ]);
        buf[4..8].copy_from_slice(&self.can_id.to_le_bytes());
        buf[8..8 + self.data.len()].copy_from_slice(&self.data);
        buf[16..].copy_from_slice(&RANK);
        buf
    }
}
#[derive(Clone, Debug, Serialize, Deserialize)]
pub struct Item {
    pub name: String,
    pub frame: Frame,
    pub repeat: u32,
    pub milliseconds: u32,
    pub id_increment: bool,
    pub data_increment: bool,
}
impl Item {
    pub fn valid(&self) -> bool {
        self.frame.valid()
            && (1..=MAX_BATCH).contains(&self.repeat)
            && self.milliseconds <= MAX_INTERVAL_MS
    }
    pub fn at(&self, i: u32) -> Frame {
        let mut f = self.frame.clone();
        if self.id_increment {
            f.can_id = (f.can_id + i) & limit(f.extended)
        }
        if self.data_increment {
            let mut carry = i;
            for x in f.data.iter_mut().rev() {
                carry += *x as u32;
                *x = carry as u8;
                carry >>= 8;
            }
        }
        f
    }
}
#[derive(Clone, Copy, Default, Debug)]
pub struct Stats {
    pub fps: u16,
    pub percent: f32,
    pub errors: u32,
}
pub enum Cmd {
    Set(u8, Option<[u16; 3]>),
    Send(Vec<Item>),
    Stop,
    Mark(u64, String),
    Close(bool),
}
#[derive(Debug)]
pub enum Msg {
    Ready(String),
    Set(u8, Option<[u16; 3]>),
    Row(Row),
    Stats(u8, Stats),
    TxError(u8),
    Done(u64),
    Error(String),
    Closed,
}
#[derive(Default)]
pub struct Decoder(Vec<u8>);
impl Decoder {
    pub fn feed(&mut self, input: &[u8], mut emit: impl FnMut(Msg)) {
        self.0.extend_from_slice(input);
        let mut i = 0;
        while self.0.len() - i >= 20 {
            let p = &self.0[i..i + 20];
            let ch = p[2];
            if p[0] != 255 || !(1..=2).contains(&ch) || !(2..=5).contains(&p[1]) {
                i += 1;
                continue;
            }
            let word = |j: usize| u32::from_le_bytes(p[j..j + 4].try_into().unwrap());
            match p[1] {
                3 => {
                    let ratio = f32::from_bits(word(5));
                    emit(Msg::Stats(
                        ch,
                        Stats {
                            fps: u16::from_le_bytes([p[3], p[4]]),
                            percent: if ratio.is_finite() { ratio * 100. } else { 0. },
                            errors: word(9),
                        },
                    ))
                }
                4 => {
                    let dlc = p[3] & 15;
                    let remote = p[3] & 64 != 0;
                    if dlc > 8 {
                        i += 1;
                        continue;
                    }
                    let f = Frame {
                        channel: ch,
                        can_id: word(4),
                        remote,
                        extended: p[3] & 128 != 0,
                        dlc,
                        data: if remote {
                            vec![]
                        } else {
                            p[8..8 + dlc as usize].to_vec()
                        },
                    };
                    if !f.valid() {
                        i += 1;
                        continue;
                    }
                    emit(Msg::Row(Row::new(Body::Can(f, true, Some(word(16))))))
                }
                5 if p[3] == 0 => emit(Msg::TxError(ch)),
                _ => {}
            }
            i += 20;
        }
        self.0.drain(..i);
    }
}
pub struct Link {
    pub tx: Sender<Cmd>,
    pub rx: Receiver<Msg>,
    join: Option<thread::JoinHandle<()>>,
}
impl Link {
    pub fn shutdown(&mut self) {
        if let Some(j) = self.join.take() {
            let _ = self.tx.send(Cmd::Close(true));
            let _ = j.join();
        }
    }
    pub fn start(port: String, baud: u32, sim: bool) -> Self {
        let (tx, commands) = mpsc::channel();
        let (out, rx) = mpsc::channel();
        let join = thread::spawn(move || {
            if let Err(e) = run(port, baud, sim, commands, &out) {
                let _ = out.send(Msg::Error(e.to_string()));
            }
            let _ = out.send(Msg::Closed);
        });
        Self {
            tx,
            rx,
            join: Some(join),
        }
    }
}
impl Drop for Link {
    fn drop(&mut self) {
        self.shutdown();
    }
}

/// Check the complete sequence before writing the first frame. The worker
/// rechecks the live channel state even when the UI already validated it.
pub fn validate_batch(items: &[Item], active: &[Option<[u16; 3]>; 2]) -> Result<(), String> {
    if items.is_empty() {
        return Err("Adicione um quadro à lista.".into());
    }
    let mut total = 0;
    for (index, item) in items.iter().enumerate() {
        if !item.valid() {
            return Err(format!("Confira o quadro {} da lista.", index + 1));
        }
        let channel = item.frame.channel;
        if active[usize::from(channel) - 1].is_none() {
            return Err(format!(
                "Abra o CAN{channel} antes de enviar o quadro {}.",
                index + 1
            ));
        }
        total += item.repeat;
        if total > MAX_BATCH {
            return Err(format!("O limite por sequência é de {MAX_BATCH} envios."));
        }
    }
    Ok(())
}

fn run(
    port: String,
    baud: u32,
    sim: bool,
    cmd: Receiver<Cmd>,
    out: &Sender<Msg>,
) -> Result<(), Box<dyn std::error::Error>> {
    let mut serial = if sim {
        None
    } else {
        let mut s = serialport::new(port, baud)
            .timeout(Duration::from_millis(100))
            .open()?;
        s.clear(serialport::ClearBuffer::Input)?;
        s.write_all(&[240, 1, 13, 10])?;
        let mut h = [0; 20];
        s.read_exact(&mut h)?;
        if h[..4] != [255, 1, 1, 2] {
            return Err("Identificação USB inesperada.".into());
        }
        out.send(Msg::Ready(
            String::from_utf8_lossy(&h[4..])
                .trim_matches(char::from(0))
                .to_owned(),
        ))?;
        Some(s)
    };
    if sim {
        out.send(Msg::Ready("Simulador".into()))?;
    }
    let mut active = [None; 2];
    let mut decoder = Decoder::default();
    let mut buf = [0u8; 8192];
    let start = Instant::now();
    let mut queue = std::collections::VecDeque::<Item>::new();
    let (mut index, mut sent, mut next) = (0, 0, Instant::now());
    loop {
        let wait = if queue.is_empty() {
            Duration::from_millis(2)
        } else {
            next.saturating_duration_since(Instant::now())
                .min(Duration::from_millis(2))
        };
        match cmd.recv_timeout(wait) {
            Ok(Cmd::Close(end)) => {
                if end {
                    if let Some(s) = serial.as_mut() {
                        s.write_all(&[240, 15, 13, 10])?;
                    }
                }
                return Ok(());
            }
            Ok(Cmd::Set(ch, t)) => {
                if !(1..=2).contains(&ch) {
                    out.send(Msg::Error("Escolha CAN1 ou CAN2.".into()))?;
                    continue;
                }
                if let Some(s) = serial.as_mut() {
                    s.write_all(&config(ch, t))?;
                }
                active[ch as usize - 1] = t;
                out.send(Msg::Set(ch, t))?;
            }
            Ok(Cmd::Mark(n, label)) => {
                let channels = (1..=2)
                    .filter(|c| active[*c as usize - 1].is_some())
                    .collect();
                out.send(Msg::Row(Row::new(Body::Mark(n, label, channels))))?;
            }
            Ok(Cmd::Send(items)) => {
                if let Err(message) = validate_batch(&items, &active) {
                    out.send(Msg::Error(message))?;
                    continue;
                }
                queue = items.into();
                index = 0;
                sent = 0;
                next = Instant::now();
            }
            Ok(Cmd::Stop) => {
                queue.clear();
                out.send(Msg::Done(sent))?;
            }
            Err(mpsc::RecvTimeoutError::Disconnected) => return Ok(()),
            _ => {}
        }
        if let Some(s) = serial.as_mut() {
            let n = (s.bytes_to_read()? as usize).min(buf.len());
            if n > 0 {
                match s.read(&mut buf[..n]) {
                    Ok(0) => return Err("Porta desconectada.".into()),
                    Ok(size) => decoder.feed(&buf[..size], |msg| {
                        if let Msg::Row(Event {
                            body: Body::Can(ref f, ..),
                            ..
                        }) = &msg
                        {
                            if active[f.channel as usize - 1].is_none() {
                                return;
                            }
                        }
                        let _ = out.send(msg);
                    }),
                    Err(e) if e.kind() == ErrorKind::TimedOut => {}
                    Err(e) => return Err(e.into()),
                }
            }
        }
        if let Some(item) = queue.front() {
            if Instant::now() < next {
                continue;
            }
            let mut f = item.at(index);
            let ch = f.channel;
            if active[ch as usize - 1].is_none() {
                queue.clear();
                out.send(Msg::Error("Canal fechado.".into()))?;
                continue;
            }
            if let Some(s) = serial.as_mut() {
                s.write_all(&f.packet())?;
            }
            out.send(Msg::Row(Row::new(Body::Can(f.clone(), false, None))))?;
            if sim && active[0] == active[1] {
                f.channel = 3 - ch;
                out.send(Msg::Row(Row::new(Body::Can(
                    f,
                    true,
                    Some(start.elapsed().as_micros() as u32),
                ))))?;
            }
            sent += 1;
            index += 1;
            next = Instant::now() + Duration::from_millis(item.milliseconds as u64);
            if index == item.repeat {
                index = 0;
                queue.pop_front();
                if queue.is_empty() {
                    out.send(Msg::Done(sent))?;
                }
            }
        }
    }
}
