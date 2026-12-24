use super::*;
use crate::protocol::{Frame, Link};
use std::fs;

fn sample_item() -> Item {
    Item {
        name: "Teste".into(),
        frame: Frame {
            channel: 1,
            can_id: 0x7ff,
            dlc: 8,
            data: vec![0x23, 0x43, 0x24, 0x32, 0x42, 0x34, 0x32, 0x43],
            ..Default::default()
        },
        repeat: 1,
        milliseconds: 10,
        id_increment: false,
        data_increment: false,
    }
}
fn receive(link: &Link) -> Msg {
    link.rx.recv_timeout(Duration::from_secs(2)).unwrap()
}
fn sim(baud: u32) -> Link {
    let l = Link::start("sim".into(), baud, true);
    assert!(matches!(receive(&l), Msg::Ready(_)));
    l
}
fn configure(l: &Link, ch: u8, t: [u16; 3]) {
    l.tx.send(Cmd::Set(ch, Some(t))).unwrap();
    assert!(matches!(receive(l),Msg::Set(c,Some(s)) if c==ch&&s==t));
}
#[test]
fn usb_vectors() {
    assert_eq!(
        config(1, Some(PRESETS[2])),
        [240, 2, 1, 8, 0, 12, 3, 13, 10]
    );
    assert_eq!(config(2, None), [240, 2, 2, 0, 0, 0, 0, 13, 10]);
    assert_eq!(
        hex(&sample_item().frame.packet()),
        "F0 05 01 08 FF 07 00 00 23 43 24 32 42 34 32 43 78 46 23 01"
    );
}
#[test]
fn bitrates() {
    for (i, t) in PRESETS.iter().enumerate() {
        assert_eq!(speed(*t), RATES[i] as f64);
        assert_eq!(speed(best(RATES[i] as f64)), RATES[i] as f64);
    }
}
#[test]
fn input() {
    assert_eq!(clean_id("a", false), "00A");
    assert_eq!(clean_id("fff", false), "7FF");
    assert_eq!(clean_id("a", true), "0000000A");
    assert_eq!(clean_id("FFFFFFFF", true), "1FFFFFFF");
    assert_eq!(group("aa-bbzcc", 2), "AA BB");
    assert_eq!(parse("AB C", false).unwrap(), [171, 192]);
    assert!(parse("256", true).is_err());
    assert!(transmit::Form::default()
        .value()
        .unwrap_err()
        .contains("ID"));
}
#[test]
fn increments() {
    let mut i = sample_item();
    i.data_increment = true;
    i.id_increment = true;
    i.frame.data = vec![255; 8];
    let f = i.at(1);
    assert_eq!(f.can_id, 0);
    assert_eq!(f.data, [0; 8]);
}
#[test]
fn list_json() {
    let it = sample_item();
    let json = serde_json::to_string(&it).unwrap();
    assert!(json.contains("23 43 24 32 42 34 32 43"));
    assert_eq!(serde_json::from_str::<Item>(&json).unwrap().frame, it.frame);
}
#[test]
fn extended_rtr() {
    let mut f = sample_item().frame;
    f.extended = true;
    f.remote = true;
    f.can_id = 0x18da10f1;
    f.data.clear();
    let mut p = f.packet();
    assert_eq!(&p[3..8], &[0xc8, 0xf1, 0x10, 0xda, 0x18]);
    p[..2].copy_from_slice(&[255, 4]);
    let mut d = Decoder::default();
    let mut out = vec![];
    d.feed(&p, |m| out.push(m));
    assert!(matches!(&out[0],Msg::Row(Row{body:Body::Can(value,true,_),..}) if value==&f));
}
#[test]
fn fragmented_usb_and_rejection() {
    let mut buf = vec![1, 9, 255, 9];
    let mut error = [0; 20];
    error[..8].copy_from_slice(&[255, 5, 1, 0, 120, 70, 35, 1]);
    buf.extend(error);
    let mut stats = [0; 20];
    stats[..5].copy_from_slice(&[255, 3, 1, 123, 0]);
    stats[5..9].copy_from_slice(&0.25f32.to_le_bytes());
    stats[9] = 1;
    buf.extend(stats);
    let mut p = sample_item().frame.packet();
    p[..3].copy_from_slice(&[255, 4, 2]);
    buf.extend(p);
    let mut out = vec![];
    let mut d = Decoder::default();
    for b in buf {
        d.feed(&[b], |m| out.push(m));
    }
    assert_eq!(out.len(), 3);
    assert!(matches!(out[0], Msg::TxError(1)));
    assert!(matches!(
        out[1],
        Msg::Stats(
            1,
            Stats {
                fps: 123,
                percent: 25.,
                errors: 1
            }
        )
    ));
    assert!(
        matches!(&out[2],Msg::Row(Row{body:Body::Can(f,true,_),..}) if f.channel==2&&f.can_id==0x7ff)
    );
}
#[test]
fn no_rx_from_tx_packet() {
    let mut d = Decoder::default();
    d.feed(&sample_item().frame.packet(), |_| panic!("Unexpected Rx"));
}
#[test]
fn simulated_link() {
    for b in USB {
        let l = sim(b);
        configure(&l, 1, PRESETS[2]);
        configure(&l, 2, PRESETS[2]);
        l.tx.send(Cmd::Send(vec![sample_item()])).unwrap();
        assert!(matches!(
            receive(&l),
            Msg::Row(Row {
                body: Body::Can(_, false, None),
                ..
            })
        ));
        assert!(matches!(
            receive(&l),
            Msg::Row(Row {
                body: Body::Can(Frame { channel: 2, .. }, true, Some(_)),
                ..
            })
        ));
        assert!(matches!(receive(&l), Msg::Done(1)));
    }
}
#[test]
fn rates_must_match_in_sim() {
    let l = sim(9600);
    configure(&l, 1, PRESETS[2]);
    configure(&l, 2, PRESETS[3]);
    l.tx.send(Cmd::Send(vec![sample_item()])).unwrap();
    assert!(matches!(receive(&l), Msg::Row(_)));
    assert!(matches!(receive(&l), Msg::Done(1)));
}
#[test]
fn closed_channel() {
    let l = sim(9600);
    l.tx.send(Cmd::Send(vec![sample_item()])).unwrap();
    assert!(matches!(receive(&l), Msg::Error(_)));
}
#[test]
fn stop_batch() {
    let l = sim(9600);
    configure(&l, 1, PRESETS[2]);
    let mut it = sample_item();
    it.repeat = 10;
    it.milliseconds = 5000;
    l.tx.send(Cmd::Send(vec![it])).unwrap();
    assert!(matches!(receive(&l), Msg::Row(_)));
    l.tx.send(Cmd::Stop).unwrap();
    assert!(matches!(receive(&l), Msg::Done(1)));
}
#[test]
fn marker_order() {
    let l = sim(9600);
    configure(&l, 1, PRESETS[2]);
    l.tx.send(Cmd::Mark(1, "".into())).unwrap();
    assert!(matches!(receive(&l),Msg::Row(Row{body:Body::Mark(1,_,ch),..}) if ch==[1]));
}
fn timeline() -> App {
    let mut a = App::default();
    let mut f = sample_item().frame;
    for (index, body) in [
        Body::Can(f.clone(), true, Some(1)),
        Body::Mark(1, "".into(), vec![1, 2]),
        {
            f.data[0] = 0;
            Body::Can(f, true, Some(3))
        },
    ]
    .into_iter()
    .enumerate()
    {
        let mut r = Row::new(body);
        r.ns = (index as u64 + 1) * 1_000_000_000;
        a.hist.push(r, 0);
    }
    a.hist.ends.insert(0, 4_000_000_000);
    a
}
#[test]
fn json_before_after() {
    let mut a = timeline();
    a.rename(2, "Farol".into());
    let dir = tempfile::tempdir().unwrap();
    let p = dir.path().join("test.zip");
    analysis::export(
        &p,
        &a.hist,
        &[2],
        [1, 2],
        &Default::default(),
        true,
        4_000_000_000,
    )
    .unwrap();
    let mut z = zip::ZipArchive::new(fs::File::open(p).unwrap()).unwrap();
    assert_eq!(z.len(), 7);
    let j: serde_json::Value = serde_json::from_reader(z.by_name("marcos.json").unwrap()).unwrap();
    let e = &j[0];
    assert_eq!(e["anotacao"], "Farol");
    assert_eq!(e["janela_completa"], true);
    assert_eq!(e["diferencas_rx"][0]["variantes_novas"], 1);
    assert_eq!(
        e["diferencas_rx"][0]["xor_maiorias"],
        "23 00 00 00 00 00 00 00"
    );
    let mut csv = csv::Reader::from_reader(z.by_name("captura.csv").unwrap());
    let offsets: Vec<_> = csv
        .records()
        .map(|v| {
            (v.unwrap()[11].parse::<i64>().unwrap() - e["monotonico_ns"].as_i64().unwrap())
                / 1_000_000
        })
        .collect();
    assert_eq!(offsets, [-1000, 0, 1000]);
}
#[test]
fn live_rename() {
    let tmp = tempfile::tempdir().unwrap();
    for ext in ["csv", "txt"] {
        let mut a = timeline();
        let p = tmp.path().join(format!("capture.{ext}"));
        let mut log = Log::open(p.clone(), false).unwrap();
        for r in &a.hist.rows {
            log.push(r).unwrap()
        }
        a.recorder = Some(log);
        a.rename(2, "Farol, lateral".into());
        a.rename(2, "Ação, 1".into());
        a.recorder.take().unwrap().finish().unwrap();
        let s = fs::read_to_string(p).unwrap();
        assert!(s.find("23 43").unwrap() < s.find("Ação, 1").unwrap());
        assert!(s.find("Ação, 1").unwrap() < s.find("00 43").unwrap());
        assert_eq!(a.hist.get(2).unwrap().ns, 2_000_000_000);
    }
}
#[test]
fn filters_keep_markers() {
    let a = timeline();
    let mut filters: [String; 10] = Default::default();
    filters[4] = "0x111".into();
    assert!(!a.hist.get(1).unwrap().matches(&filters));
    assert!(a.hist.get(2).unwrap().matches(&filters));
}
#[test]
fn marker_channel_is_blank() {
    for channels in [vec![1], vec![2], vec![1, 2]] {
        assert_eq!(
            Row::new(Body::Mark(1, String::new(), channels)).values()[3],
            ""
        );
    }
    assert_eq!(timeline().hist.get(1).unwrap().values()[3], "1");
}
#[test]
fn click_transmit_controls() {
    for size in [vec2(940., 640.), vec2(1170., 770.), vec2(3440., 1369.)] {
        let mut app = App::default();
        app.tab = 1;
        app.ready = true;
        app.sim = true;
        let link = sim(9600);
        for ch in 1..=2 {
            configure(&link, ch, PRESETS[2]);
        }
        app.link = Some(link);
        app.active = [Some(PRESETS[2]); 2];
        app.form.load(sample_item());
        let ctx = Context::default();
        let draw = |a: &mut App, events| {
            ctx.run(
                RawInput {
                    screen_rect: Some(Rect::from_min_size(Pos2::ZERO, size)),
                    events,
                    ..Default::default()
                },
                |c| a.render(c),
            )
        };
        let click = |a: &mut App, label: &str| {
            let _ = draw(a, vec![]);
            let out = draw(a, vec![]);
            let pos = out
                .shapes
                .iter()
                .find_map(|s| match &s.shape {
                    Shape::Text(t) if t.galley.text() == label => {
                        Some(t.pos + t.galley.size() * 0.5)
                    }
                    _ => None,
                })
                .unwrap_or_else(|| panic!("missing {label} {size:?}"));
            for pressed in [true, false] {
                let _ = draw(
                    a,
                    vec![
                        egui::Event::PointerMoved(pos),
                        egui::Event::PointerButton {
                            pos,
                            button: PointerButton::Primary,
                            pressed,
                            modifiers: Modifiers::default(),
                        },
                    ],
                );
            }
        };
        click(&mut app, "Adicionar à lista");
        assert_eq!(app.items.len(), 1);
        click(&mut app, "Enviar quadro");
        assert!(app.busy);
        for _ in 0..100 {
            app.pump();
            if !app.busy {
                break;
            }
            std::thread::sleep(Duration::from_millis(2));
        }
        assert_eq!((app.hist.tx, app.hist.rx), (1, 1));
        click(&mut app, "Lista de transmissão (1)");
        assert!(app.show_list);
        click(&mut app, "Enviar lista");
        assert!(app.busy);
        for _ in 0..100 {
            app.pump();
            if !app.busy {
                break;
            }
            std::thread::sleep(Duration::from_millis(2));
        }
        assert_eq!((app.hist.tx, app.hist.rx), (2, 2));
    }
}

#[test]
fn failed_export_preserves_original() {
    use std::io::Write;
    let dir = tempfile::tempdir().unwrap();
    let path = dir.path().join("original.csv");
    fs::write(&path, "anterior").unwrap();
    let result = storage::atomic_export(&path, |mut f| {
        f.write_all(b"parcial")?;
        Err(std::io::Error::other("falha simulada"))
    });
    assert!(result.is_err());
    assert_eq!(fs::read_to_string(&path).unwrap(), "anterior");
    assert_eq!(fs::read_dir(dir.path()).unwrap().count(), 1);
}

#[test]
fn import_reports_invalid_item_and_syntax() {
    let dir = tempfile::tempdir().unwrap();
    let path = dir.path().join("lista.json");
    storage::save_json(&path, &vec![sample_item()]).unwrap();
    assert_eq!(
        storage::load_items(&path).unwrap()[0].frame,
        sample_item().frame
    );
    let mut invalid = sample_item();
    invalid.frame.channel = 0;
    storage::save_json(&path, &vec![sample_item(), invalid]).unwrap();
    assert!(storage::load_items(&path).unwrap_err().contains("Quadro 2"));
    fs::write(&path, "[?").unwrap();
    assert!(storage::load_items(&path).unwrap_err().contains("linha"));
}

#[test]
fn changed_recording_is_not_replaced() {
    let dir = tempfile::tempdir().unwrap();
    let path = dir.path().join("live.csv");
    let mut log = Log::open(path.clone(), false).unwrap();
    let mut marker = Row::new(Body::Mark(1, String::new(), vec![1]));
    log.push(&marker).unwrap();
    log.flush().unwrap();
    marker.body = Body::Mark(1, "teste".into(), vec![1]);
    log.rename(&marker).unwrap();
    fs::write(&path, "outro conteúdo").unwrap();
    assert!(log.finish().is_err());
    assert_eq!(fs::read_to_string(path).unwrap(), "outro conteúdo");
}

#[test]
fn batch_validates_every_frame_before_sending() {
    let channels = [Some(PRESETS[2]), None];
    let mut item = sample_item();
    item.repeat = MAX_BATCH;
    assert!(validate_batch(&[item.clone()], &channels).is_ok());
    assert!(validate_batch(&[item, sample_item()], &channels).is_err());
    let mut other = sample_item();
    other.frame.channel = 2;
    assert!(validate_batch(&[sample_item(), other], &channels)
        .unwrap_err()
        .contains("CAN2"));
    assert!(validate_batch(&[], &channels).is_err());
}

#[test]
fn invalid_channel_keeps_worker_alive() {
    let link = sim(9600);
    link.tx.send(Cmd::Set(0, None)).unwrap();
    assert!(matches!(receive(&link), Msg::Error(_)));
    configure(&link, 1, PRESETS[2]);
}

fn analysis_fixture() -> History {
    let mut hist = History::default();
    let start = chrono::Local::now();
    let mut push = |ms: u64, body| {
        let mut row = Row::new(body);
        row.ns = ms * 1_000_000;
        row.when = start + chrono::Duration::milliseconds(ms as i64);
        row.rates = [Some(500.), Some(500.)];
        hist.push(row, 0);
    };
    for tick in 0..=240u64 {
        if [20, 60, 100].contains(&tick) {
            push(
                tick * 100,
                Body::Mark((tick - 20) / 40 + 1, "Farol ligado".into(), vec![1, 2]),
            );
        }
        if [40, 80, 120].contains(&tick) {
            push(
                tick * 100,
                Body::Mark(tick / 40 + 3, "Farol desligado".into(), vec![1, 2]),
            );
        }
        let mut f = sample_item().frame;
        f.can_id = 0x321;
        f.data = vec![
            tick as u8,
            0,
            if tick < 120 && tick % 40 >= 20 { 16 } else { 0 },
            0,
            0,
            0,
            0,
            0,
        ];
        push(tick * 100, Body::Can(f.clone(), true, Some(tick as u32)));
        f.data[2] ^= 128;
        push(tick * 100, Body::Can(f.clone(), false, None));
        f.channel = 2;
        f.data.fill(0);
        push(tick * 100, Body::Can(f, true, Some(tick as u32)));
    }
    hist.ends.insert(0, 24_100_000_000);
    hist
}

#[test]
fn ai_package_repeated_events_and_counters() {
    let dir = tempfile::tempdir().unwrap();
    let p = dir.path().join("analise.zip");
    let h = analysis_fixture();
    let experiment = analysis::Experiment {
        veiculo: "Simulador".into(),
        objetivo: "Comparar três ciclos de farol ligado e desligado.".into(),
        observacoes: "Dados sintéticos, sem veículo real.".into(),
        ..Default::default()
    };
    analysis::export(&p, &h, &[], [1, 1], &experiment, true, 25_000_000_000).unwrap();
    let mut z = zip::ZipArchive::new(fs::File::open(&p).unwrap()).unwrap();
    let mut read = |name: &str| -> serde_json::Value {
        serde_json::from_reader(z.by_name(name).unwrap()).unwrap()
    };
    let meta = read("experimento.json");
    assert_eq!(meta["simulacao"], true);
    assert_eq!(meta["marcos_analisados"], 6);
    assert_eq!(meta["tx"], 241);
    assert_eq!(meta["rx"], 482);
    assert_eq!(meta["barramentos"][0]["taxa_bps"], 500000);
    let stats = read("estatisticas.json");
    assert_eq!(stats[0]["frequencia_hz"], 10.);
    assert_eq!(stats[0]["possiveis_contadores"][0]["byte"], 0);
    let bits = read("alteracoes_bits.json");
    assert_eq!(bits[0]["mascara_xor_acumulada"], "FF 00 10 00 00 00 00 00");
    assert_eq!(bits[0]["bytes_alterados"][1]["bits"][0]["transicoes"], 6);
    assert_eq!(bits[1]["bytes_alterados"], serde_json::json!([]));
    let candidates = read("candidatos.json");
    let top = &candidates[0];
    assert_eq!(top["byte"], 2);
    assert_eq!(top["bit"], 4);
    assert_eq!(top["coincidencias"], 3);
    assert_eq!(top["classificacao"], "recorrente");
    assert!(candidates
        .as_array()
        .unwrap()
        .iter()
        .all(|x| x["quadro"]["canal"] == 1));
    assert!(z.by_name("INSTRUCOES.md").unwrap().size() > 100);
}

#[test]
fn ai_selection_and_truncated_window() {
    let h = analysis_fixture();
    let dir = tempfile::tempdir().unwrap();
    let p = dir.path().join("parcial.zip");
    let first = h.rows.iter().find(|r| r.mark()).unwrap();
    analysis::export(
        &p,
        &h,
        &[first.id],
        [5, 1],
        &Default::default(),
        true,
        25_000_000_000,
    )
    .unwrap();
    let mut z = zip::ZipArchive::new(fs::File::open(&p).unwrap()).unwrap();
    let events: serde_json::Value =
        serde_json::from_reader(z.by_name("marcos.json").unwrap()).unwrap();
    assert_eq!(events.as_array().unwrap().len(), 1);
    assert_eq!(events[0]["janela_completa"], false);
    let candidates: serde_json::Value =
        serde_json::from_reader(z.by_name("candidatos.json").unwrap()).unwrap();
    assert_eq!(candidates, serde_json::json!([]));
    assert_eq!(
        csv::Reader::from_reader(z.by_name("captura.csv").unwrap())
            .records()
            .count(),
        h.rows.len()
    );
}

#[test]
fn ai_without_markers_separates_sessions_and_remote_frames() {
    let mut h = History::default();
    for session in [0, 100] {
        let mut f = sample_item().frame;
        let mut r = Row::new(Body::Can(f.clone(), true, None));
        r.ns = session + 1;
        h.push(r, session);
        f.remote = true;
        f.data.clear();
        let mut r = Row::new(Body::Can(f, true, None));
        r.ns = session + 2;
        h.push(r, session);
    }
    let dir = tempfile::tempdir().unwrap();
    let p = dir.path().join("buffer.zip");
    analysis::export(&p, &h, &[], [1, 1], &Default::default(), false, 200).unwrap();
    let mut z = zip::ZipArchive::new(fs::File::open(&p).unwrap()).unwrap();
    let stats: serde_json::Value =
        serde_json::from_reader(z.by_name("estatisticas.json").unwrap()).unwrap();
    assert_eq!(stats.as_array().unwrap().len(), 4);
    assert!(stats
        .as_array()
        .unwrap()
        .iter()
        .all(|v| v["intervalo_ms"].is_null()));
    let markers: serde_json::Value =
        serde_json::from_reader(z.by_name("marcos.json").unwrap()).unwrap();
    assert_eq!(markers, serde_json::json!([]));
}
