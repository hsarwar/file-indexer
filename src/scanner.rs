use std::{
    collections::HashSet,
    path::PathBuf,
    sync::atomic::{AtomicBool, Ordering},
};

use walkdir::WalkDir;

use crate::index::{FileRecord, build_record};

#[derive(Debug, Clone, Default)]
pub struct ScanStats {
    pub indexed_files: usize,
    pub skipped_entries: usize,
}

#[derive(Debug, Clone)]
pub struct ScanFilter {
    pub extensions: HashSet<String>,
    pub min_size_bytes: u64,
}

pub struct ScanResult {
    pub records: Vec<FileRecord>,
    pub stats: ScanStats,
    pub visited_roots: Vec<String>,
    pub cancelled: bool,
    pub unreadable: HashSet<PathBuf>,
    pub offline: Vec<String>,
}

pub fn scan_roots<F>(
    roots: &[String],
    filter: &ScanFilter,
    cancel: &AtomicBool,
    mut progress: F,
) -> ScanResult
where
    F: FnMut(&str, usize, usize, usize),
{
    let mut records = Vec::new();
    let mut stats = ScanStats::default();
    let mut visited_roots = Vec::new();
    let mut examined_entries = 0;
    let mut unreadable = HashSet::new();
    let mut offline = Vec::new();
    #[cfg(not(windows))]
    let app_dirs = [
        crate::config::app_data_dir().ok(),
        Some(crate::app_temp_root()),
    ];

    for (root_index, root) in roots.iter().enumerate() {
        if cancel.load(Ordering::Relaxed) {
            break;
        }
        let before = records.len();
        progress(root, stats.indexed_files, examined_entries, root_index);
        let root_path = PathBuf::from(root);
        if !root_path.is_dir() || std::fs::read_dir(&root_path).is_err() {
            offline.push(root.clone());
            continue;
        }
        let entries = WalkDir::new(&root_path).follow_links(false).into_iter();
        #[cfg(windows)]
        let app_dirs = [Some(crate::app_temp_root())];
        let entries = entries.filter_entry(|entry| {
            // Visit nested selections once, under their own root. Never index our preview JPEGs.
            let path = entry.path();
            !entry.file_type().is_dir()
                || (!app_dirs.iter().flatten().any(|dir| path == dir)
                    && (entry.depth() == 0
                        || !roots.iter().any(|r| path == std::path::Path::new(r))))
        });
        for entry in entries {
            if cancel.load(Ordering::Relaxed) {
                break;
            }
            examined_entries += 1;
            if examined_entries % 1_000 == 0 {
                progress(root, stats.indexed_files, examined_entries, root_index);
            }
            match entry {
                Ok(entry) => {
                    if !entry.file_type().is_file() {
                        continue;
                    }

                    match entry.metadata() {
                        Ok(metadata) => {
                            if metadata.len() < filter.min_size_bytes {
                                stats.skipped_entries += 1;
                                continue;
                            }

                            let extension = entry
                                .path()
                                .extension()
                                .and_then(|value| value.to_str())
                                .map(|value| value.to_ascii_lowercase())
                                .unwrap_or_default();
                            if !filter.extensions.is_empty()
                                && !filter.extensions.contains(&extension)
                            {
                                stats.skipped_entries += 1;
                                continue;
                            }

                            if let Some(record) = build_record(root, entry.path(), &metadata) {
                                records.push(record);
                                stats.indexed_files += 1;
                            } else {
                                stats.skipped_entries += 1;
                            }
                        }
                        Err(_) => {
                            unreadable.insert(entry.path().to_owned());
                            stats.skipped_entries += 1;
                        }
                    }
                }
                Err(err) => {
                    let failed = err.path().unwrap_or(&root_path);
                    unreadable.insert(failed.to_owned());
                    stats.skipped_entries += 1;
                }
            }
        }
        if cancel.load(Ordering::Relaxed) {
            break;
        }
        if unreadable.contains(&root_path) || std::fs::read_dir(&root_path).is_err() {
            records.truncate(before);
            stats.indexed_files = before;
            offline.push(root.clone());
        } else {
            visited_roots.push(root.clone());
        }
        progress(root, stats.indexed_files, examined_entries, root_index + 1);
    }

    ScanResult {
        records,
        stats,
        visited_roots,
        unreadable,
        offline,
        cancelled: cancel.load(Ordering::Relaxed),
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[cfg(not(windows))]
    #[test]
    fn nested_selections_do_not_duplicate_files() {
        let base = std::env::temp_dir().join(format!("indexer_nested_{}", std::process::id()));
        let child = base.join("Video Files");
        std::fs::create_dir_all(&child).unwrap();
        std::fs::write(child.join("Film.mp4"), b"test").unwrap();
        std::fs::write(child.join("film.mp4"), b"test").unwrap();
        let roots = [base.display().to_string(), child.display().to_string()];
        let filter = ScanFilter {
            extensions: HashSet::new(),
            min_size_bytes: 0,
        };
        let result = scan_roots(&roots, &filter, &AtomicBool::new(false), |_, _, _, _| {});
        assert_eq!(result.records.len(), 2);
        assert!(result.records.iter().all(|r| r.root == roots[1]));
        std::fs::remove_dir_all(base).unwrap();
    }

    #[test]
    fn cancelling_after_first_root_keeps_its_records() {
        let test_dir = std::env::temp_dir().join(format!(
            "file_indexer_scan_cancel_test_{}_{}",
            std::process::id(),
            std::time::SystemTime::now()
                .duration_since(std::time::UNIX_EPOCH)
                .unwrap()
                .as_nanos()
        ));
        let first = test_dir.join("first");
        let second = test_dir.join("second");
        std::fs::create_dir_all(&first).unwrap();
        std::fs::create_dir_all(&second).unwrap();
        std::fs::write(first.join("one.txt"), b"one").unwrap();
        std::fs::write(second.join("two.txt"), b"two").unwrap();
        let roots = vec![first.display().to_string(), second.display().to_string()];
        let cancel = AtomicBool::new(false);
        let filter = ScanFilter {
            extensions: HashSet::new(),
            min_size_bytes: 0,
        };

        let result = scan_roots(&roots, &filter, &cancel, |_, _, _, completed_roots| {
            if completed_roots == 1 {
                cancel.store(true, Ordering::Relaxed);
            }
        });

        assert!(result.cancelled);
        assert_eq!(result.visited_roots, vec![roots[0].clone()]);
        assert_eq!(result.records.len(), 1);
        assert_eq!(result.records[0].filename, "one.txt");
        std::fs::remove_dir_all(test_dir).unwrap();
    }
}
