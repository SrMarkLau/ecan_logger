//! Offline analysis of a snapshot. No serial connection or network access.
use crate::capture::{Body, History, Row, HEAD};
use crate::protocol::{hex, Frame};
use serde::Serialize;
use serde_json::{json, Value};
use std::{
    collections::{BTreeMap, BTreeSet},
    fs::File,
    io::{self, BufWriter, Write},
    path::Path,
};
use zip::{write::SimpleFileOptions, ZipWriter};

#[derive(Default, Clone, Serialize)]
pub struct Experiment {
    pub veiculo: String,
    pub ano: String,
    pub objetivo: String,
    pub observacoes: String,
}

#[derive(Clone, Copy, PartialEq, Eq, PartialOrd, Ord)]
struct Key {
    session: u64,
    channel: u8,
    id: u32,
    extended: bool,
    remote: bool,
    dlc: u8,
    rate: Option<u64>,
}
impl Key {
    fn new(r: &Row, f: &Frame) -> Self {
        Self {
            session: r.session,
            channel: f.channel,
            id: f.can_id,
            extended: f.extended,
            remote: f.remote,
            dlc: f.dlc,
            rate: r.rates[usize::from(f.channel - 1)].map(|x| (x * 1000.).round() as u64),
        }
    }
    fn fields(self) -> Value {
        json!({"inicio_sessao_ns":self.session,"canal":self.channel,"id_hex":format!("0x{:X}",self.id),
   "tipo":if self.extended{"EXT"}else{"STD"},"formato":if self.remote{"RTR"}else{"DATA"},
   "dlc":self.dlc,"taxa_bps":self.rate})
    }
}

#[derive(Default)]
struct Stats {
    last: Option<u64>,
    count: u64,
    mean: f64,
    m2: f64,
    min: f64,
    max: f64,
    prev: [u8; 8],
    flips: [[u64; 8]; 8],
    steps: [u64; 8],
}
impl Stats {
    fn observe(&mut self, r: &Row, f: &Frame) {
        if let Some(last) = self.last {
            let dt = r.ns.saturating_sub(last) as f64 / 1e6;
            let delta = dt - self.mean;
            self.mean += delta / self.count as f64;
            self.m2 += delta * (dt - self.mean);
            self.min = if self.count == 1 {
                dt
            } else {
                self.min.min(dt)
            };
            self.max = self.max.max(dt);
            for (i, &b) in f.data.iter().enumerate() {
                let xor = b ^ self.prev[i];
                for (bit, n) in self.flips[i].iter_mut().enumerate() {
                    *n += u64::from((xor >> bit) & 1);
                }
                self.steps[i] += u64::from(b == self.prev[i].wrapping_add(1));
            }
        }
        self.prev[..f.data.len()].copy_from_slice(&f.data);
        self.last = Some(r.ns);
        self.count += 1;
    }
    fn counter(&self, i: usize) -> bool {
        self.count >= 11 && self.steps[i] * 10 >= (self.count - 1) * 9
    }
    fn summary(&self, k: Key) -> Value {
        let counters: Vec<_> = (0..8)
            .filter(|&i| self.counter(i))
            .map(|i| json!({"byte":i,"incrementos":self.steps[i],"intervalos":self.count-1}))
            .collect();
        json!({"quadro":k.fields(),"rx":self.count,"frequencia_hz":(self.mean>0.).then(||1000./self.mean),
   "intervalo_ms":(self.count>1).then(||json!({"media":self.mean,"min":self.min,"max":self.max,"desvio_padrao":(self.m2.max(0.)/(self.count-1) as f64).sqrt()})),
   "possiveis_contadores":counters})
    }
    fn changes(&self, k: Key) -> Value {
        let mut bytes = vec![];
        let mut mask = vec![];
        if !k.remote {
            for (i, flips) in self.flips.iter().take(k.dlc.into()).enumerate() {
                let mut xor = 0u8;
                let mut bits = vec![];
                for (bit, &n) in flips.iter().enumerate() {
                    if n != 0 {
                        xor |= 1 << bit;
                        bits.push(json!({"bit":bit,"transicoes":n}));
                    }
                }
                mask.push(xor);
                if xor != 0 {
                    bytes.push(json!({"byte":i,"bits":bits}));
                }
            }
        }
        json!({"quadro":k.fields(),"mascara_xor_acumulada":hex(&mask),"bytes_alterados":bytes})
    }
}

#[derive(Default)]
struct Side {
    n: u64,
    variants: BTreeMap<Vec<u8>, u64>,
    ones: [[u64; 8]; 8],
}
impl Side {
    fn push(&mut self, f: &Frame) {
        self.n += 1;
        *self.variants.entry(f.data.clone()).or_default() += 1;
        for (i, b) in f.data.iter().enumerate() {
            for (bit, n) in self.ones[i].iter_mut().enumerate() {
                *n += u64::from((b >> bit) & 1);
            }
        }
    }
}
#[derive(Default)]
struct Votes {
    up: u64,
    down: u64,
}
#[derive(Default)]
struct Group {
    trials: u64,
    changed: BTreeMap<(usize, usize), Votes>,
}
type Results = BTreeMap<(String, Key), Group>;

fn compare(
    key: Key,
    [a, b]: [Side; 2],
    dur: [f64; 2],
    group: Option<&str>,
    votes: &mut Results,
) -> Value {
    let mut new: Vec<_> = b
        .variants
        .iter()
        .filter(|(v, _)| !a.variants.contains_key(*v))
        .collect();
    new.sort_by_key(|(_, n)| std::cmp::Reverse(**n));
    let examples: Vec<_> = new
        .iter()
        .take(8)
        .map(|(v, n)| json!({"hex":hex(v),"ocorrencias":n}))
        .collect();
    let mut changes = vec![];
    let mut mask = vec![];
    if !key.remote && a.n > 0 && b.n > 0 {
        // Count every comparable trial, but only allocate counters for bits that changed.
        let mut tally = group.map(|label| votes.entry((label.to_owned(), key)).or_default());
        if let Some(g) = &mut tally {
            g.trials += 1;
        }
        for i in 0..usize::from(key.dlc) {
            let mut xor = 0u8;
            for bit in 0..8 {
                let x = a.ones[i][bit];
                let y = b.ones[i][bit];
                let up = 2 * x < a.n && 2 * y > b.n;
                let down = 2 * x > a.n && 2 * y < b.n;
                if up || down {
                    xor |= 1 << bit;
                    changes.push(json!({"byte":i,"bit":bit,"de":u8::from(down),"para":u8::from(up),"uns_antes":x,"uns_depois":y}));
                    if let Some(g) = &mut tally {
                        let v = g.changed.entry((i, bit)).or_default();
                        v.up += u64::from(up);
                        v.down += u64::from(down);
                    }
                }
            }
            mask.push(xor);
        }
    }
    json!({"quadro":key.fields(),"rx_antes":a.n,"rx_depois":b.n,
  "rx_por_segundo_antes":(dur[0]>0.).then(||a.n as f64/dur[0]),
  "rx_por_segundo_depois":(dur[1]>0.).then(||b.n as f64/dur[1]),
  "variantes_novas":new.len(),"amostra_dados_novos":examples,
  "xor_maiorias":(!mask.is_empty()).then(||hex(&mask)),"alteracoes":changes})
}

fn marker(h: &History, m: &Row, span: [u32; 2], end: u64, votes: &mut Results) -> Value {
    let Body::Mark(n, label, channels) = &m.body else {
        unreachable!()
    };
    let [past, future] = span.map(|s| u64::from(s) * 1_000_000_000);
    let left =
        m.ns.saturating_sub(past)
            .max(m.session)
            .max(h.floor)
            .min(m.ns);
    let right = (m.ns + future)
        .min(*h.ends.get(&m.session).unwrap_or(&end))
        .max(m.ns);
    let complete = m.ns - left == past && right - m.ns == future;
    let dur = [(m.ns - left) as f64 / 1e9, (right - m.ns) as f64 / 1e9];
    let mut sides = BTreeMap::<Key, [Side; 2]>::new();
    let first = h.rows.partition_point(|r| r.ns < left);
    let mut other = vec![];
    for r in h.rows.range(first..).take_while(|r| r.ns < right) {
        if r.session != m.session {
            continue;
        }
        match &r.body {
            Body::Can(f, true, _) => {
                sides.entry(Key::new(r, f)).or_default()[usize::from(r.ns >= m.ns)].push(f)
            }
            Body::Mark(num, ..) if m.id != r.id => other.push(*num),
            _ => {}
        }
    }
    let name = label.trim().to_lowercase();
    let group = (complete && !name.is_empty()).then_some(name.as_str());
    let diff: Vec<_> = sides
        .into_iter()
        .map(|(k, s)| compare(k, s, dur, group, votes))
        .collect();
    json!({"numero":n,"linha_id":m.id,"anotacao":label,"hora_local":m.when.to_rfc3339(),
 "monotonico_ns":m.ns,"inicio_sessao_ns":m.session,"canais_abertos":channels,"taxas_kbit_s":m.rates,
 "janela_pedida_s":{"antes":span[0],"depois":span[1]},"janela_disponivel_s":{"antes":dur[0],"depois":dur[1]},
 "janela_completa":complete,"inicio_ns":left,"fim_exclusivo_ns":right,"outros_marcos_na_janela":other,"diferencas_rx":diff})
}

fn candidates(votes: Results, stats: &BTreeMap<Key, Stats>) -> Vec<Value> {
    let mut ranked = vec![];
    for ((label, k), g) in votes {
        for ((byte, bit), v) in g.changed {
            let hits = v.up.max(v.down);
            if hits == 0 {
                continue;
            }
            let st = &stats[&k];
            let noise = st.flips[byte][bit] as f64 / (st.count - 1) as f64;
            let counter = st.counter(byte);
            let score =
                hits as f64 / (g.trials + 1) as f64 * (1. - noise) * if counter { 0.1 } else { 1. };
            ranked.push((score,json!({"marco":label,"quadro":k.fields(),"byte":byte,"bit":bit,
   "eventos_comparaveis":g.trials,"subidas":v.up,"descidas":v.down,"coincidencias":hits,
   "fracao_transicoes":noise,"possivel_contador":counter,"pontuacao":score,
   "classificacao":if counter{"possivel_contador"}else if g.trials<2{"isolado"}else if hits==g.trials{"recorrente"}else{"inconsistente"}})));
        }
    }
    ranked.sort_by(|a, b| b.0.total_cmp(&a.0));
    ranked.into_iter().map(|(_, v)| v).collect()
}

type Archive = ZipWriter<BufWriter<File>>;
fn entry(zip: &mut Archive, name: &str) -> io::Result<()> {
    zip.start_file(name, SimpleFileOptions::default().large_file(true))?;
    Ok(())
}
fn array(zip: &mut Archive, name: &str, values: impl Iterator<Item = Value>) -> io::Result<()> {
    entry(zip, name)?;
    zip.write_all(b"[\n")?;
    for (i, value) in values.enumerate() {
        if i != 0 {
            zip.write_all(b",\n")?;
        }
        serde_json::to_writer(&mut *zip, &value)?;
    }
    zip.write_all(b"\n]\n")
}

pub fn export(
    path: &Path,
    h: &History,
    selected: &[u64],
    span: [u32; 2],
    experiment: &Experiment,
    simulated: bool,
    end: u64,
) -> io::Result<()> {
    crate::storage::atomic_export(path, |file| {
        let mut zip = ZipWriter::new(BufWriter::new(file));
        let mut stats = BTreeMap::<Key, Stats>::new();
        let mut channels = BTreeSet::new();
        let mut markers = vec![];
        let mut tx = 0u64;
        entry(&mut zip, "captura.csv")?;
        {
            let mut csv = csv::Writer::from_writer(&mut zip);
            csv.write_record(HEAD.into_iter().chain([
                "Hora local ISO 8601",
                "monotonico_ns",
                "inicio_sessao_ns",
                "linha_id",
                "taxa_bps",
            ]))?;
            let ids: BTreeSet<_> = selected.iter().copied().collect();
            for r in &h.rows {
                let rate = match &r.body {
                    Body::Can(f, rx, _) => {
                        let key = Key::new(r, f);
                        channels.insert((key.session, key.channel, key.rate));
                        if *rx {
                            stats.entry(key).or_default().observe(r, f);
                        } else {
                            tx += 1;
                        }
                        key.rate
                    }
                    Body::Mark(..) => {
                        if ids.is_empty() || ids.contains(&r.id) {
                            markers.push(r);
                        }
                        None
                    }
                };
                csv.write_record(r.values().into_iter().chain([
                    r.when.to_rfc3339(),
                    r.ns.to_string(),
                    r.session.to_string(),
                    r.id.to_string(),
                    rate.map(|n| n.to_string()).unwrap_or_default(),
                ]))?;
            }
            csv.flush()?;
        }
        entry(&mut zip, "experimento.json")?;
        let buses: Vec<_> = channels
            .into_iter()
            .map(|(s, c, t)| json!({"inicio_sessao_ns":s,"canal":c,"taxa_bps":t}))
            .collect();
        serde_json::to_writer_pretty(
            &mut zip,
            &json!({"versao_formato":1,"versao_app":env!("CARGO_PKG_VERSION"),
   "simulacao":simulated,"experimento":experiment,"barramentos":buses,
   "registros_csv":h.rows.len(),"rx":stats.values().map(|v|v.count).sum::<u64>(),"tx":tx,
   "marcos_analisados":markers.len(),"apenas_marcos_selecionados":!selected.is_empty(),
   "antes_s":span[0],"depois_s":span[1]}),
        )?;
        array(
            &mut zip,
            "estatisticas.json",
            stats.iter().map(|(&k, v)| v.summary(k)),
        )?;
        array(
            &mut zip,
            "alteracoes_bits.json",
            stats.iter().map(|(&k, v)| v.changes(k)),
        )?;
        let mut votes = Results::new();
        array(
            &mut zip,
            "marcos.json",
            markers
                .into_iter()
                .map(|m| marker(h, m, span, end, &mut votes)),
        )?;
        array(
            &mut zip,
            "candidatos.json",
            candidates(votes, &stats).into_iter(),
        )?;
        entry(&mut zip, "INSTRUCOES.md")?;
        zip.write_all(include_bytes!("analysis_prompt.md"))?;
        zip.finish()?.flush()
    })
}
