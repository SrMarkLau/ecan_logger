use crate::protocol::{hex, Frame};
use chrono::{DateTime, Local};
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
    pub rates: [Option<f64>; 2],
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
            rates: [None; 2],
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
#[derive(Default, Clone)]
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
}
