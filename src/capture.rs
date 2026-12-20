use crate::protocol::{hex, Frame};
use chrono::{DateTime, Local};
use serde_json::{json, Value};
use std::{
    collections::{BTreeMap, HashMap, VecDeque},
    fs::File,
    io::{self, BufWriter, Read, Seek, Write},
    path::{Path, PathBuf},
    sync::OnceLock,
    time::Instant,
};

pub fn clock() -> u64 {
    static START: OnceLock<Instant> = OnceLock::new();
    START.get_or_init(Instant::now).elapsed().as_nanos() as u64
}
pub const HEAD: [&str; 10] = [
    "#",
    "Hora local",
    "Tempo ECAN",
    "Canal",
    "ID",
    "Tipo",
    "Formato",
    "Direção",
    "DLC",
    "Dados",
];
#[derive(Debug, Clone)]
pub enum Body {
    Can(Frame, bool, Option<u32>),
    Mark(u64, String, Vec<u8>),
}
#[derive(Debug, Clone)]
pub struct Row {
    pub id: u64,
    pub num: u64,
    pub when: DateTime<Local>,
    pub ns: u64,
    pub session: u64,
    pub body: Body,
}
pub type Event = Row;
impl Row {
    pub fn new(body: Body) -> Self {
        Self {
            id: 0,
            num: 0,
            when: Local::now(),
            ns: clock(),
            session: 0,
            body,
        }
    }
    pub fn time(&self) -> String {
        self.when.format("%H:%M:%S%.3f").to_string()
    }
    pub fn mark(&self) -> bool {
        matches!(self.body, Body::Mark(..))
    }
    pub fn values(&self) -> [String; 10] {
        match &self.body {
            Body::Mark(n, s, _) => [
                format!("M{n}"),
                self.time(),
                String::new(),
                String::new(),
                String::new(),
                "Marco".into(),
                String::new(),
                String::new(),
                String::new(),
                s.clone(),
            ],
            Body::Can(f, rx, t) => [
                self.num.to_string(),
                self.time(),
                t.map(|n| n.to_string()).unwrap_or_default(),
                f.channel.to_string(),
                format!("0x{:X}", f.can_id),
                if f.extended { "EXT" } else { "STD" }.into(),
                if f.remote { "RTR" } else { "DATA" }.into(),
                if *rx { "Rx" } else { "Tx" }.into(),
                f.dlc.to_string(),
                hex(&f.data),
            ],
        }
    }
    pub fn matches(&self, filters: &[String; 10]) -> bool {
        if self.mark() || filters.iter().all(String::is_empty) {
            return true;
        }
        self.values()
            .iter()
            .zip(filters)
            .all(|(v, f)| v.contains(f))
    }
    fn line(&self, csv_mode: bool, device: bool) -> io::Result<Vec<u8>> {
        let v = self.values();
        if csv_mode {
            let mut w = csv::Writer::from_writer(vec![]);
            let mut a = v.to_vec();
            a.push(self.when.to_rfc3339());
            a.push(self.ns.to_string());
            w.write_record(a)?;
            return w.into_inner().map_err(|e| e.into_error());
        }
        Ok(if self.mark() {
            format!("# MARCO {} {} | {}\n", v[0], v[1], v[9])
        } else {
            format!(
                "{} {} {} {} {} {} {}\n",
                if device { &v[2] } else { &v[1] },
                v[3],
                v[4],
                v[5],
                v[7],
                v[8],
                v[9]
            )
        }
        .into_bytes())
    }
}
pub struct Log {
    pub path: PathBuf,
    file: BufWriter<File>,
    csv: bool,
    device: bool,
    positions: HashMap<u64, (u64, usize)>,
    changes: BTreeMap<u64, (usize, Vec<u8>)>,
}
impl Log {
    pub fn open(path: PathBuf, device: bool) -> io::Result<Self> {
        let file = File::create(&path)?;
        Self::from_file(path, device, file)
    }
    pub fn from_file(path: PathBuf, device: bool, file: File) -> io::Result<Self> {
        let csv = path
            .extension()
            .is_some_and(|s| s.eq_ignore_ascii_case("csv"));
        let mut file = BufWriter::new(file);
        if csv {
            writeln!(
                file,
                "{},Hora local ISO 8601,Relógio monotônico (ns)",
                HEAD.join(",")
            )?
        } else {
            writeln!(
                file,
                "date {}\nbase hex timestamps {}\nversion 1.0\nby-ECAN Logger",
                Local::now().format("%Y-%m-%d %H:%M:%S"),
                if device { "device" } else { "system" }
            )?
        }
        Ok(Self {
            path,
            file,
            csv,
            device,
            positions: HashMap::new(),
            changes: BTreeMap::new(),
        })
    }
    pub fn push(&mut self, r: &Row) -> io::Result<()> {
        let line = r.line(self.csv, self.device)?;
        if r.mark() {
            self.positions
                .insert(r.id, (self.file.stream_position()?, line.len()));
        }
        self.file.write_all(&line)
    }
    pub fn flush(&mut self) -> io::Result<()> {
        self.file.flush()
    }
    pub fn rename(&mut self, r: &Row) -> io::Result<()> {
        if let Some(&(offset, len)) = self.positions.get(&r.id) {
            self.changes
                .insert(offset, (len, r.line(self.csv, self.device)?));
        }
        Ok(())
    }
    pub fn finish(mut self) -> io::Result<()> {
        self.flush()?;
        let expected_size = self.file.stream_position()?;
        drop(self.file);
        if self.changes.is_empty() {
            return Ok(());
        }
        let mut src = File::open(&self.path)?;
        if src.metadata()?.len() != expected_size {
            return Err(io::Error::other(
                "O arquivo foi modificado. Os marcos não foram regravados.",
            ));
        }
        let mut temp =
            tempfile::NamedTempFile::new_in(self.path.parent().unwrap_or(Path::new(".")))?;
        for (offset, (len, line)) in self.changes {
            let amount = offset - src.stream_position()?;
            if io::copy(&mut (&mut src).take(amount), &mut temp)? != amount {
                return Err(io::Error::other("Gravação incompleta."));
            }
            src.seek(io::SeekFrom::Current(len as i64))?;
            temp.write_all(&line)?;
        }
        io::copy(&mut src, &mut temp)?;
        drop(src);
        temp.persist(self.path)?;
        Ok(())
    }
}
#[derive(Default)]
pub struct History {
    pub last_marker: Option<u64>,
    pub rows: VecDeque<Row>,
    pub last: u64,
    pub rx: u64,
    pub tx: u64,
    pub floor: u64,
    pub ends: HashMap<u64, u64>,
}
impl History {
    pub fn push(&mut self, mut r: Row, session: u64) {
        self.last += 1;
        r.id = self.last;
        r.session = session;
        if let Body::Can(_, rx, _) = &r.body {
            if *rx {
                self.rx += 1
            } else {
                self.tx += 1
            }
            r.num = self.rx + self.tx;
        } else {
            self.last_marker = Some(r.id);
        }
        if self.rows.len() >= 1_000_000 {
            let removed = self.rows.pop_front().unwrap();
            if self.last_marker == Some(removed.id) {
                self.last_marker = None
            }
            self.floor = removed.ns + 1;
        }
        self.rows.push_back(r)
    }
    pub fn get(&self, id: u64) -> Option<&Row> {
        self.rows
            .get(id.checked_sub(self.rows.front()?.id)? as usize)
    }
    pub fn clear(&mut self) {
        self.rows.clear();
        self.last_marker = None;
        self.floor = clock();
        self.tx = 0;
        self.rx = 0;
    }
    pub fn json(&self, ids: &[u64], before: u32, after: u32) -> Value {
        let mut events = Vec::new();
        let end = clock();
        for id in ids {
            let Some(m) = self.get(*id) else { continue };
            let Body::Mark(n, label, channels) = &m.body else {
                continue;
            };
            let past = before as u64 * 1_000_000_000;
            let future = after as u64 * 1_000_000_000;
            let left =
                m.ns.saturating_sub(past)
                    .max(m.session)
                    .max(self.floor)
                    .min(m.ns);
            let right = (m.ns + future)
                .min(*self.ends.get(&m.session).unwrap_or(&end))
                .max(m.ns);
            let durations = [
                (m.ns - left) as f64 / 1e9,
                (right.saturating_sub(m.ns)) as f64 / 1e9,
            ];
            let mut frames = [vec![], vec![]];
            let mut counts =
                BTreeMap::<(u8, u32, bool, bool, u8), [BTreeMap<String, u64>; 2]>::new();
            let first = self.rows.partition_point(|r| r.ns < left);
            for r in self.rows.range(first..).take_while(|r| r.ns < right) {
                if r.session != m.session {
                    continue;
                }
                let Body::Can(f, rx, stamp) = &r.body else {
                    continue;
                };
                let side = usize::from(r.ns >= m.ns);
                let v = r.values();
                frames[side].push(json!({"indice":r.num,"offset_ms":(r.ns as i64-m.ns as i64) as f64/1e6,"hora_local":r.when.to_rfc3339(),"monotonico_ns":r.ns,"timestamp_ecan_bruto":stamp,"direcao":v[7],"canal":f.channel,"id_hex":v[4],"tipo":v[5],"formato":v[6],"dlc":f.dlc,"dados_hex":v[9]}));
                if *rx {
                    *counts
                        .entry((f.channel, f.can_id, f.extended, f.remote, f.dlc))
                        .or_default()[side]
                        .entry(v[9].clone())
                        .or_default() += 1;
                }
            }
            let mut diff = vec![];
            for ((ch, id, ext, rtr, dlc), [a, b]) in counts {
                if a == b {
                    continue;
                }
                let early: u64 = a.values().sum();
                let late: u64 = b.values().sum();
                let mut new: Vec<_> = b.iter().filter(|(k, _)| !a.contains_key(*k)).collect();
                new.sort_by_key(|x| std::cmp::Reverse(*x.1));
                let k = new.len();
                let examples: Vec<_> = new
                    .into_iter()
                    .take(8)
                    .map(|(v, num)| json!({"hex":v,"ocorrencias":num}))
                    .collect();
                diff.push(json!({"canal":ch,"id_hex":format!("0x{id:X}"),"tipo":if ext{"EXT"}else{"STD"},"formato":if rtr{"RTR"}else{"DATA"},"dlc":dlc,"rx_antes":early,"rx_depois":late,"rx_por_segundo_antes":early as f64/durations[0],"rx_por_segundo_depois":late as f64/durations[1],"variantes_novas":k,"amostra_dados_novos":examples}));
            }
            events.push(json!({"numero":n,"anotacao":label,"hora_local":m.when.to_rfc3339(),"monotonico_ns":m.ns,"inicio_sessao_ns":m.session,"canais_abertos":channels,"janela_pedida_s":{"antes":before,"depois":after},"janela_disponivel_s":{"antes":durations[0],"depois":durations[1]},"janela_completa":m.ns-left==past&&right-m.ns==future,"quadros_antes":frames[0],"quadros_depois":frames[1],"diferencas_rx":diff}));
        }
        json!({"versao":1,"marcos":events})
    }
}
