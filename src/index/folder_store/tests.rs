use super::*;
use crate::folders::{checked_subfolder, restore_folders};
use crate::scanner::{ScanFilter, scan_roots};
use std::{collections::HashSet, fs};

struct Fixture {
    base: PathBuf,
    db: IndexStore,
    roots: Vec<String>,
}
impl Fixture {
    fn new(name: &str) -> Self {
        let base = std::env::temp_dir().join(format!(
            "file-indexer-{name}-{}-{}",
            std::process::id(),
            now_unix_secs()
        ));
        fs::create_dir(&base).unwrap();
        let db = IndexStore::new(base.join("test.db")).unwrap();
        let roots = ["Media", "Media2"]
            .iter()
            .map(|n| {
                let p = base.join(n);
                fs::create_dir(&p).unwrap();
                fs::write(p.join(format!("{n}.mp4")), b"data").unwrap();
                p.display().to_string()
            })
            .collect();
        Self { base, db, roots }
    }
    fn scan(&self, paths: &[String]) -> ScanResult {
        scan_roots(
            paths,
            &ScanFilter {
                extensions: HashSet::new(),
                min_size_bytes: 0,
            },
            &AtomicBool::new(false),
            |_, _, _, _| {},
        )
    }
    fn apply(&self, paths: &[String]) {
        self.db
            .apply_scan(
                &self.scan(paths),
                &self.roots,
                &AtomicBool::new(false),
                |_| {},
            )
            .unwrap()
    }
    fn count(&self, name: &str) -> i64 {
        self.db
            .search(name, 10, 0, &SortField::Name, &SortDirection::Desc)
            .unwrap()
            .total_matches
    }
}
impl Drop for Fixture {
    fn drop(&mut self) {
        fs::remove_dir_all(&self.base).unwrap();
    }
}

#[test]
fn saved_folders_are_manual_and_rescans_are_scoped() -> Result<()> {
    let f = Fixture::new("manual");
    let db = &f.db;
    assert!(db.load_app_config(None)?.selected_roots.is_empty());
    db.update_folders(&f.roots, None)?;
    assert_eq!(db.load_app_config(None)?.selected_roots, f.roots);
    assert_eq!(db.total_files()?, 0);
    assert!(db.root_scan_info()?.is_empty());
    f.apply(&f.roots);
    let one = Path::new(&f.roots[0]);
    let two = Path::new(&f.roots[1]);
    let conn = db.open()?;
    conn.execute_batch("CREATE TRIGGER no_rewrite BEFORE UPDATE ON files BEGIN SELECT RAISE(ABORT,'unexpected rewrite'); END;
        CREATE TRIGGER no_delete BEFORE DELETE ON files BEGIN SELECT RAISE(ABORT,'unexpected deletion'); END;")?;
    f.apply(&f.roots);
    conn.execute_batch("DROP TRIGGER no_rewrite; DROP TRIGGER no_delete;")?;
    fs::write(one.join("Media.mp4"), b"updated")?;
    fs::write(one.join("new.txt"), b"new")?;
    fs::remove_file(two.join("Media2.mp4"))?;
    f.apply(&f.roots[..1]);
    assert_eq!(db.total_files()?, 3);
    assert_eq!(
        conn.query_row(
            "SELECT size_bytes FROM files WHERE filename='Media.mp4'",
            [],
            |r| r.get::<_, i64>(0)
        )?,
        7
    );
    assert_eq!(f.count("Media2.mp4"), 1);
    f.apply(&f.roots[1..]);
    assert_eq!(f.count("Media2.mp4"), 0);
    assert_eq!(db.total_files()?, 2);
    db.update_folders(&f.roots[1..], Some(&f.roots[0]))?;
    assert!(one.join("new.txt").exists());
    assert_eq!(db.total_files()?, 0);
    assert_eq!(
        conn.query_row("SELECT COUNT(*) FROM file_trigrams", [], |r| r
            .get::<_, i64>(0))?,
        0
    );
    assert_eq!(db.load_app_config(None)?.selected_roots, f.roots[1..]);
    Ok(())
}

#[test]
fn subfolder_refresh_keeps_siblings_and_parent_timestamp() -> Result<()> {
    let f = Fixture::new("nested");
    let owner = Path::new(&f.roots[0]);
    let sub = owner.join("one_100%");
    let sibling = owner.join("one_100%more");
    fs::create_dir(&sub)?;
    fs::create_dir(&sibling)?;
    fs::write(sub.join("first.txt"), b"test")?;
    fs::write(sibling.join("second.txt"), b"test")?;
    f.apply(&f.roots);
    f.db.open()?
        .execute("UPDATE roots SET last_scan_unix_secs=123", [])?;
    fs::remove_file(sub.join("first.txt"))?;
    fs::remove_file(sibling.join("second.txt"))?;
    fs::write(sub.join("third.txt"), b"test")?;
    let target = checked_subfolder(sub.to_str().unwrap(), &f.roots)?;
    assert!(checked_subfolder(owner.join("../Media2").to_str().unwrap(), &f.roots).is_err());
    f.apply(&[target]);
    assert_eq!(f.count("first.txt"), 0);
    assert_eq!(f.count("second.txt"), 1);
    assert_eq!(f.count("third.txt"), 1);
    assert!(
        f.db.root_scan_info()?
            .iter()
            .all(|i| i.last_scan_unix_secs == 123)
    );
    Ok(())
}

#[test]
fn cancellation_and_unavailable_paths_preserve_old_results() -> Result<()> {
    let f = Fixture::new("safe");
    f.apply(&f.roots);
    fs::remove_file(Path::new(&f.roots[0]).join("Media.mp4"))?;
    fs::rename(&f.roots[1], f.base.join("disconnected"))?;
    let mut scan = f.scan(&f.roots);
    assert_eq!(scan.offline, f.roots[1..]);
    let cancel = AtomicBool::new(false);
    f.db.open()?
        .execute("UPDATE roots SET last_scan_unix_secs=123", [])?;
    // Cancel at the final progress callback, after pending deletions.
    let mut n = 0;
    assert!(
        f.db.apply_scan(&scan, &f.roots, &cancel, |_| {
            n += 1;
            if n == 2 {
                cancel.store(true, Ordering::Relaxed)
            }
        })
        .is_err()
    );
    assert_eq!(f.db.total_files()?, 2);
    assert!(
        f.db.root_scan_info()?
            .iter()
            .all(|i| i.last_scan_unix_secs == 123)
    );
    scan.unreadable
        .insert(Path::new(&f.roots[0]).join("Media.mp4"));
    f.db.apply_scan(&scan, &f.roots, &AtomicBool::new(false), |_| {})?;
    assert_eq!(f.db.total_files()?, 2);
    f.apply(&f.roots);
    assert_eq!(f.db.total_files()?, 1);
    assert_eq!(f.count("Media2.mp4"), 1);
    Ok(())
}

#[test]
fn restore_and_combine_preserve_existing_files() -> Result<()> {
    let f = Fixture::new("combine");
    f.apply(&f.roots);
    let mut config = AppConfig::default();
    restore_folders(&f.db, &mut config)?;
    assert_eq!(config.selected_roots.len(), 2);
    let parent = f.base.display().to_string();
    f.db.update_folders(std::slice::from_ref(&parent), None)?;
    let info = f.db.root_scan_info()?;
    assert_eq!(info.len(), 1);
    assert_eq!(info[0].last_scan_unix_secs, 0);
    assert_eq!(info[0].file_count, 2);
    assert_eq!(f.db.load_app_config(None)?.selected_roots, vec![parent]);
    assert_eq!(f.count("mp4"), 2);
    Ok(())
}
#[cfg(windows)]
#[test]
fn windows_paths_use_case_insensitive_components() {
    assert!(same(r"D:\Media\", r"d:/MEDIA"));
    assert!(inside(r"\\NAS\Media\Shows", r"\\nas\media"));
    assert!(inside(r"D:\Music", r"d:\"));
    assert!(!inside(r"D:\Movies2", r"d:\movies"));
}
