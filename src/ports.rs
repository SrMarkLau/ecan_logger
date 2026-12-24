use serialport::{SerialPortInfo, SerialPortType};
use std::{
    thread::{self, JoinHandle},
    time::{Duration, Instant},
};

#[derive(Default)]
pub struct PortList {
    pub names: Vec<String>,
    pub manual: bool,
    next: Option<Instant>,
    scan: Option<JoinHandle<serialport::Result<Vec<SerialPortInfo>>>>,
}

fn priority(p: &SerialPortInfo) -> u8 {
    let SerialPortType::UsbPort(info) = &p.port_type else {
        return 3;
    };
    if info.product.as_deref().is_some_and(|s| {
        s.to_ascii_uppercase()
            .replace(['-', ' ', '_'], "")
            .contains("ECANU01")
    }) {
        0
    } else if info.pid == 0x5722 {
        // Older adapters can expose only a generic USB serial description.
        1
    } else {
        2
    }
}

impl PortList {
    pub fn contains(&self, port: &str) -> bool {
        self.names.iter().any(|p| p == port)
    }
    pub fn refresh(&mut self) {
        self.next = None;
    }
    pub fn scanning(&self) -> bool {
        self.scan.is_some() && self.next.is_none()
    }

    fn apply(&mut self, mut ports: Vec<SerialPortInfo>, selected: &mut String) {
        ports.sort_by_cached_key(|p| (priority(p), p.port_name.clone()));
        let best = ports.first().map(priority);
        let previous = ports.iter().find(|p| p.port_name == *selected);
        if previous.is_none() {
            self.manual = false;
        }
        if !self.manual && (previous.is_none() || previous.map(priority) > best) {
            *selected = ports
                .first()
                .map(|p| p.port_name.clone())
                .unwrap_or_default();
        }
        self.names = ports.into_iter().map(|p| p.port_name).collect();
    }

    pub fn update(&mut self, ctx: &eframe::egui::Context, selected: &mut String) {
        if self.scan.as_ref().is_some_and(|task| task.is_finished()) {
            if let Some(Ok(Ok(ports))) = self.scan.take().map(|t| t.join()) {
                self.apply(ports, selected);
            }
            self.next = Some(Instant::now() + Duration::from_secs(2));
        }
        if let Some(next) = self.next {
            let remaining = next.saturating_duration_since(Instant::now());
            if !remaining.is_zero() {
                ctx.request_repaint_after(remaining);
                return;
            }
        }
        if self.scan.is_none() {
            self.scan = Some(thread::spawn(serialport::available_ports));
        }
        ctx.request_repaint_after(Duration::from_millis(100));
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    fn port(name: &str, pid: u16, product: &str) -> SerialPortInfo {
        SerialPortInfo {
            port_name: name.into(),
            port_type: SerialPortType::UsbPort(serialport::UsbPortInfo {
                vid: 0,
                pid,
                product: Some(product.into()),
                serial_number: None,
                manufacturer: None,
            }),
        }
    }
    #[test]
    fn hotplug_prioritizes_adapter_and_clears_missing_port() {
        let mut list = PortList::default();
        let mut selected = "COM99".into();
        let other = port("COM1", 1, "USB");
        let generic = port("COM3", 0x5722, "USB");
        let ecan = port("COM4", 2, "Ebyte ECAN-U01");
        list.apply(vec![other.clone()], &mut selected);
        assert_eq!(selected, "COM1");
        list.apply(vec![other.clone(), generic.clone()], &mut selected);
        assert_eq!(selected, "COM3");
        list.apply(vec![other, generic, ecan], &mut selected);
        assert_eq!(selected, "COM4");
        assert_eq!(list.names, ["COM4", "COM3", "COM1"]);
        list.apply(vec![], &mut selected);
        assert!(selected.is_empty() && !list.contains(&selected));
    }
    #[test]
    fn manual_choice_survives_rescan_until_unplugged() {
        let mut list = PortList {
            manual: true,
            ..Default::default()
        };
        let mut selected = "COM1".into();
        let ecan = port("COM3", 0x5722, "ECAN-U01");
        list.apply(vec![ecan.clone(), port("COM1", 1, "USB")], &mut selected);
        assert_eq!(selected, "COM1");
        list.apply(vec![ecan], &mut selected);
        assert_eq!(selected, "COM3");
        assert!(!list.manual);
    }
}
