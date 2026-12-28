use super::*;
use crate::folders::{inside, same};
use crate::scanner::ScanResult;
use std::collections::HashMap;

impl IndexStore {
    // One owner per file. Move indexed children into a newly saved parent without
    // treating the parent's unvisited siblings as already scanned.
    pub fn update_folders(&self, folders: &[String], removed: Option<&str>) -> Result<()> {
        let mut conn = self.open()?;
        let tx = conn.transaction()?;
        if let Some(path) = removed {
            tx.execute("DELETE FROM files WHERE root_path=?1", [path])?;
            tx.execute("DELETE FROM roots WHERE root_path=?1", [path])?;
        }
        let existing = tx
            .prepare("SELECT root_path,last_scan_unix_secs FROM roots")?
            .query_map([], |r| Ok((r.get::<_, String>(0)?, r.get::<_, i64>(1)?)))?
            .collect::<rusqlite::Result<Vec<_>>>()?;
        for (old, stamp) in existing {
            if let Some(owner) = folders.iter().find(|p| same(&old, p) || inside(&old, p)) {
                if *owner == old {
                    continue;
                }
                tx.execute(
                    "UPDATE files SET root_path=?1 WHERE root_path=?2",
                    params![owner, old],
                )?;
                tx.execute("DELETE FROM roots WHERE root_path=?1", [&old])?;
                let time = if same(owner, &old) { stamp } else { 0 };
                tx.execute(
                    "INSERT OR IGNORE INTO roots VALUES (?1,?2)",
                    params![owner, time],
                )?;
            }
        }
        if folders.is_empty() {
            tx.execute("DELETE FROM app_settings WHERE key='index_partial'", [])?;
        }
        save_setting_json(&tx, "selected_roots", &folders)?;
        tx.commit()?;
        Ok(())
    }

    // Match the scanned paths to their saved folder. A subfolder scan may touch
    // only descendants of its target and never advances the parent timestamp.
    pub fn apply_scan(
        &self,
        scan: &ScanResult,
        folders: &[String],
        cancel: &AtomicBool,
        mut progress: impl FnMut(usize),
    ) -> Result<()> {
        let check = || -> Result<()> {
            anyhow::ensure!(
                !scan.cancelled && !cancel.load(Ordering::Relaxed),
                "Scan cancelled"
            );
            Ok(())
        };
        check()?;
        let mut conn = self.open()?;
        let tx = conn.transaction()?;
        let mut incoming: HashMap<_, _> = scan
            .records
            .iter()
            .map(|r| (r.full_path.as_str(), r))
            .collect();
        let mut changed = Vec::new();
        let mut stale = Vec::new();
        let mut owners = HashMap::new();
        progress(0);
        for path in &scan.visited_roots {
            let owner = folders
                .iter()
                .find(|f| same(path, f) || inside(path, f))
                .context("Unknown folder")?;
            owners.insert(path.as_str(), owner);
            let full = same(path, owner);
            if full {
                tx.execute("INSERT INTO roots VALUES (?1,?2) ON CONFLICT(root_path) DO UPDATE SET last_scan_unix_secs=excluded.last_scan_unix_secs",
                    params![owner,now_unix_secs()])?;
            }
            let mut query = tx.prepare(
                "SELECT id,full_path,size_bytes,modified_unix_secs FROM files WHERE root_path=?1",
            )?;
            let mut rows = query.query([owner])?;
            while let Some(row) = rows.next()? {
                check()?;
                let old = row.get_ref(1)?.as_str()?;
                if !full && !inside(old, path) {
                    continue;
                }
                let id = row.get::<_, i64>(0)?;
                if let Some(file) = incoming.remove(old) {
                    if file.size_bytes != row.get::<_, i64>(2)?
                        || file.modified_unix_secs != row.get::<_, i64>(3)?
                    {
                        changed.push((id, file));
                    }
                } else if scan.unreadable.is_empty()
                    || !Path::new(old)
                        .ancestors()
                        .any(|p| scan.unreadable.contains(p))
                {
                    stale.push(id);
                }
            }
        }
        {
            let mut delete = tx.prepare("DELETE FROM files WHERE id=?1")?;
            for id in stale {
                check()?;
                delete.execute([id])?;
            }
            let mut update =
                tx.prepare("UPDATE files SET size_bytes=?2,modified_unix_secs=?3 WHERE id=?1")?;
            for (id, file) in changed {
                check()?;
                update.execute(params![id, file.size_bytes, file.modified_unix_secs])?;
            }
            let mut insert = tx.prepare(
                "INSERT INTO files (root_path, full_path, filename, normalized_filename,
                    normalized_full_path, extension, modified_unix_secs, size_bytes)
                 VALUES (?1,?2,?3,?4,?5,?6,?7,?8)",
            )?;
            let mut gram =
                tx.prepare("INSERT INTO file_trigrams (trigram,file_id) VALUES (?1,?2)")?;
            let mut done = scan.records.len() - incoming.len();
            for file in incoming.values() {
                check()?;
                let owner = owners
                    .get(file.root.as_str())
                    .context("Missing scan owner")?;
                insert.execute(params![
                    owner,
                    file.full_path,
                    file.filename,
                    file.normalized_filename,
                    file.normalized_full_path,
                    file.extension,
                    file.modified_unix_secs,
                    file.size_bytes
                ])?;
                let id = tx.last_insert_rowid();
                for trigram in unique_trigrams(&file.normalized_filename) {
                    gram.execute(params![trigram, id])?;
                }
                done += 1;
                if done % 1000 == 0 {
                    progress(done);
                }
            }
        }
        if folders.iter().all(|f| scan.visited_roots.contains(f)) {
            tx.execute("DELETE FROM app_settings WHERE key='index_partial'", [])?;
        }
        progress(scan.records.len());
        check()?;
        tx.commit()?;
        Ok(())
    }
}
#[cfg(test)]
mod tests;
