//! Disk operations shared by the monitor and transmission editor.
use crate::protocol::Item;
use serde::Serialize;
use std::{
    fs::File,
    io::{self, BufReader, BufWriter, Write},
    path::Path,
};

/// Write next to the destination so a failed export preserves the previous file.
pub fn atomic_export(path: &Path, write: impl FnOnce(File) -> io::Result<()>) -> io::Result<()> {
    let dir = path
        .parent()
        .filter(|p| !p.as_os_str().is_empty())
        .unwrap_or(Path::new("."));
    let temp = tempfile::NamedTempFile::new_in(dir)?;
    write(temp.reopen()?)?;
    temp.as_file().sync_all()?;
    temp.persist(path)?;
    Ok(())
}

pub fn save_json(path: &Path, value: &impl Serialize) -> io::Result<()> {
    atomic_export(path, |file| {
        let mut writer = BufWriter::new(file);
        serde_json::to_writer_pretty(&mut writer, value)?;
        writer.flush()
    })
}

pub fn load_items(path: &Path) -> Result<Vec<Item>, String> {
    let file = File::open(path).map_err(|e| format!("Não foi possível abrir a lista. {e}"))?;
    let items: Vec<Item> = serde_json::from_reader(BufReader::new(file)).map_err(|e| {
        format!(
            "Confira o JSON da lista na linha {}, coluna {}.",
            e.line(),
            e.column()
        )
    })?;
    if let Some(index) = items.iter().position(|item| !item.valid()) {
        return Err(format!(
            "Quadro {} inválido. Confira canal, ID, DLC, dados e repetições.",
            index + 1
        ));
    }
    Ok(items)
}
