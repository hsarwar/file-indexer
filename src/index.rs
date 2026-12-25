use std::{
    collections::HashSet,
    path::{Path, PathBuf},
    sync::atomic::{AtomicBool, Ordering},
    time::{SystemTime, UNIX_EPOCH},
};

use anyhow::{Context, Result};
use rusqlite::{Connection, params};
use serde::{Serialize, de::DeserializeOwned};

use crate::config::{
    AppConfig, DEFAULT_MIN_INDEX_SIZE_BYTES, FavoriteSearch, SortDirection, SortField,
    available_roots, default_indexed_extensions,
};

#[derive(Debug, Clone)]
pub struct FileRecord {
    pub root: String,
    pub full_path: String,
    pub filename: String,
    pub normalized_filename: String,
    pub normalized_full_path: String,
    pub extension: String,
    pub modified_unix_secs: i64,
    pub size_bytes: i64,
}

#[derive(Debug, Clone)]
pub struct SearchResult {
    pub full_path: String,
    pub filename: String,
    pub extension: String,
    pub root: String,
    pub size_bytes: i64,
    pub modified_unix_secs: i64,
    pub score: i64,
}

#[derive(Debug, Clone)]
pub struct SearchPage {
    pub results: Vec<SearchResult>,
    pub total_matches: i64,
}

#[derive(Debug, Clone)]
pub struct RootScanInfo {
    pub root_path: String,
    pub last_scan_unix_secs: i64,
    pub file_count: i64,
}

#[derive(Debug, Clone, Copy)]
pub struct FfmpegPreviewSettings {
    pub thumbnail_count: usize,
    pub interval_seconds: u32,
}

#[derive(Debug, Clone)]
pub struct PreviewExtensionSettings {
    pub image_extensions: String,
    pub video_extensions: String,
}

pub struct IndexStore {
    db_path: PathBuf,
}

#[cfg(test)]
mod clear_index_tests {
    use super::*;
    use std::sync::atomic::AtomicBool;

    #[test]
    fn clearing_index_keeps_saved_settings() {
        let test_dir = std::env::temp_dir().join(format!(
            "file_indexer_clear_test_{}_{}",
            std::process::id(),
            now_unix_secs()
        ));
        let store = IndexStore::new(test_dir.join("index.sqlite3")).unwrap();
        {
            let conn = store.open().unwrap();
            conn.execute(
                "INSERT INTO roots (root_path, last_scan_unix_secs) VALUES ('C:', 1)",
                [],
            ).unwrap();
            conn.execute(
                "INSERT INTO files (root_path, full_path, filename, normalized_filename, extension, modified_unix_secs, size_bytes) VALUES ('C:', 'C:/example.txt', 'example.txt', 'example.txt', 'txt', 1, 1)",
                [],
            ).unwrap();
            conn.execute(
                "INSERT INTO app_settings (key, value) VALUES ('preview_setting', 'kept')",
                [],
            ).unwrap();
        }

        store.clear_index().unwrap();
        let conn = store.open().unwrap();
        for table in ["files", "roots"] {
            let count: i64 = conn.query_row(&format!("SELECT COUNT(*) FROM {table}"), [], |row| row.get(0)).unwrap();
            assert_eq!(count, 0);
        }
        let setting: String = conn.query_row(
            "SELECT value FROM app_settings WHERE key = 'preview_setting'",
            [],
            |row| row.get(0),
        ).unwrap();
        assert_eq!(setting, "kept");
        drop(conn);
        drop(store);
        std::fs::remove_dir_all(test_dir).unwrap();
    }

    #[test]
    fn cancelled_rebuild_marks_partial_index_until_full_rebuild() {
        let test_dir = std::env::temp_dir().join(format!(
            "file_indexer_partial_test_{}_{}",
            std::process::id(),
            std::time::SystemTime::now()
                .duration_since(UNIX_EPOCH)
                .unwrap()
                .as_nanos()
        ));
        let store = IndexStore::new(test_dir.join("index.sqlite3")).unwrap();
        let root = "C:".to_string();
        let record = FileRecord {
            root: root.clone(),
            full_path: "C:/example.txt".to_string(),
            filename: "example.txt".to_string(),
            normalized_filename: "example.txt".to_string(),
            normalized_full_path: "c:/example.txt".to_string(),
            extension: "txt".to_string(),
            modified_unix_secs: 1,
            size_bytes: 1,
        };
        let cancel = AtomicBool::new(true);
        let (_, partial) = store
            .replace_all(&[root.clone()], &[record.clone()], Some(&cancel), false, |_| {})
            .unwrap();
        assert!(partial);
        assert!(store.index_is_partial().unwrap());
        assert_eq!(store.total_files().unwrap(), 0);

        let (saved, partial) = store
            .replace_all(&[root.clone()], &[record.clone()], None, true, |_| {})
            .unwrap();
        assert_eq!(saved, 1);
        assert!(partial);
        assert!(store.index_is_partial().unwrap());
        assert_eq!(store.total_files().unwrap(), 1);

        cancel.store(false, Ordering::Relaxed);
        let (saved, partial) = store
            .replace_all(&[root], &[record], Some(&cancel), false, |_| {})
            .unwrap();
        assert_eq!(saved, 1);
        assert!(!partial);
        assert!(!store.index_is_partial().unwrap());
        assert_eq!(store.total_files().unwrap(), 1);
        drop(store);
        std::fs::remove_dir_all(test_dir).unwrap();
    }
}

impl IndexStore {
    pub fn new(db_path: PathBuf) -> Result<Self> {
        let store = Self { db_path };
        store.initialize()?;
        Ok(store)
    }

    pub fn clear_index(&self) -> Result<()> {
        let mut conn = self.open()?;
        let tx = conn.transaction()?;
        tx.execute("DELETE FROM file_trigrams", [])?;
        tx.execute("DELETE FROM files", [])?;
        tx.execute("DELETE FROM roots", [])?;
        tx.execute("DELETE FROM app_settings WHERE key = 'index_partial'", [])?;
        tx.commit()?;
        conn.execute_batch("PRAGMA wal_checkpoint(TRUNCATE); VACUUM;")?;
        Ok(())
    }

    pub fn index_is_partial(&self) -> Result<bool> {
        let conn = self.open()?;
        Ok(load_optional_setting_string(&conn, "index_partial")?.as_deref() == Some("1"))
    }

    pub fn replace_all<F>(
        &self,
        roots: &[String],
        records: &[FileRecord],
        cancel: Option<&AtomicBool>,
        already_partial: bool,
        mut progress: F,
    ) -> Result<(usize, bool)>
    where
        F: FnMut(usize),
    {
        let mut conn = self.open()?;
        let tx = conn.transaction()?;

        tx.execute("DELETE FROM file_trigrams", [])?;
        tx.execute("DELETE FROM files", [])?;
        tx.execute("DELETE FROM roots", [])?;

        {
            let mut root_stmt =
                tx.prepare("INSERT INTO roots (root_path, last_scan_unix_secs) VALUES (?1, ?2)")?;
            let now = now_unix_secs();
            for root in roots {
                root_stmt.execute(params![root, now])?;
            }
        }

        let mut saved_files = 0;
        progress(saved_files);
        {
            let mut file_stmt = tx.prepare(
                "INSERT INTO files (
                    root_path,
                    full_path,
                    filename,
                    normalized_filename,
                    normalized_full_path,
                    extension,
                    modified_unix_secs,
                    size_bytes
                ) VALUES (?1, ?2, ?3, ?4, ?5, ?6, ?7, ?8)",
            )?;

            let mut trigram_stmt =
                tx.prepare("INSERT INTO file_trigrams (trigram, file_id) VALUES (?1, ?2)")?;

            for record in records {
                if cancel.is_some_and(|flag| flag.load(Ordering::Relaxed)) {
                    break;
                }
                file_stmt.execute(params![
                    record.root,
                    record.full_path,
                    record.filename,
                    record.normalized_filename,
                    record.normalized_full_path,
                    record.extension,
                    record.modified_unix_secs,
                    record.size_bytes
                ])?;
                let file_id = tx.last_insert_rowid();

                for trigram in unique_trigrams(&record.normalized_filename) {
                    trigram_stmt.execute(params![trigram, file_id])?;
                }
                saved_files += 1;
                if saved_files % 1_000 == 0 {
                    progress(saved_files);
                }
            }
        }
        progress(saved_files);
        let partial = already_partial || saved_files < records.len();
        tx.execute(
            "INSERT INTO app_settings (key, value) VALUES ('index_partial', ?1) ON CONFLICT(key) DO UPDATE SET value = excluded.value",
            [if partial { "1" } else { "0" }],
        )?;
        tx.commit()?;
        // Repeated full rebuilds would otherwise leave the DB and WAL files bloated on disk.
        conn.execute_batch("PRAGMA wal_checkpoint(TRUNCATE); VACUUM;")?;
        Ok((saved_files, partial))
    }

    pub fn search(
        &self,
        query: &str,
        limit: usize,
        offset: usize,
        sort_field: &SortField,
        sort_direction: &SortDirection,
    ) -> Result<SearchPage> {
        let expression = parse_search_expression(query);
        if expression.is_empty() {
            return Ok(SearchPage {
                results: Vec::new(),
                total_matches: 0,
            });
        }

        let conn = self.open()?;
        let order_clause = order_clause(sort_field, sort_direction);
        let where_clause = search_where_clause(&expression);
        let count_sql = format!(
            "SELECT COUNT(*) FROM files WHERE {where_clause}"
        );
        let sql = format!(
            "SELECT
                full_path,
                filename,
                extension,
                root_path,
                size_bytes,
                modified_unix_secs,
                100 AS score
            FROM files
            WHERE {where_clause}
            ORDER BY {order_clause}
            LIMIT ? OFFSET ?"
        );

        let where_values = search_params(&expression);
        let total_matches: i64 = conn.query_row(
            &count_sql,
            rusqlite::params_from_iter(where_values.clone()),
            |row| row.get(0),
        )?;

        let mut values = where_values;
        values.push((limit as i64).into());
        values.push((offset as i64).into());

        let mut stmt = conn.prepare(&sql)?;
        let rows = stmt.query_map(rusqlite::params_from_iter(values), map_search)?;
        let results = rows
            .collect::<rusqlite::Result<Vec<_>>>()
            .map_err(anyhow::Error::from)?;
        Ok(SearchPage {
            results,
            total_matches,
        })
    }

    pub fn export_playlist_paths(
        &self,
        query: &str,
        sort_field: &SortField,
        sort_direction: &SortDirection,
    ) -> Result<Vec<String>> {
        let expression = parse_search_expression(query);
        if expression.is_empty() {
            return Ok(Vec::new());
        }

        let conn = self.open()?;
        let order_clause = order_clause(sort_field, sort_direction);
        let where_clause = search_where_clause(&expression);
        let sql = format!(
            "SELECT full_path, 100 AS score FROM files WHERE {where_clause} ORDER BY {order_clause}"
        );
        let values = search_params(&expression);
        let mut stmt = conn.prepare(&sql)?;
        let rows = stmt.query_map(rusqlite::params_from_iter(values), |row| row.get(0))?;
        rows.collect::<rusqlite::Result<Vec<_>>>()
            .map_err(anyhow::Error::from)
    }

    pub fn total_files(&self) -> Result<i64> {
        let conn = self.open()?;
        let count: i64 = conn.query_row("SELECT COUNT(*) FROM files", [], |row| row.get(0))?;
        Ok(count)
    }

    pub fn last_scan_unix_secs(&self) -> Result<Option<i64>> {
        let conn = self.open()?;
        let value = conn.query_row("SELECT MAX(last_scan_unix_secs) FROM roots", [], |row| {
            row.get::<_, Option<i64>>(0)
        })?;
        Ok(value)
    }

    pub fn root_scan_info(&self) -> Result<Vec<RootScanInfo>> {
        let conn = self.open()?;
        let mut stmt = conn.prepare(
            "SELECT
                r.root_path,
                r.last_scan_unix_secs,
                COUNT(f.id) AS file_count
            FROM roots r
            LEFT JOIN files f ON f.root_path = r.root_path
            GROUP BY r.root_path, r.last_scan_unix_secs
            ORDER BY r.root_path ASC",
        )?;
        let rows = stmt.query_map([], |row| {
            Ok(RootScanInfo {
                root_path: row.get(0)?,
                last_scan_unix_secs: row.get(1)?,
                file_count: row.get(2)?,
            })
        })?;
        rows.collect::<rusqlite::Result<Vec<_>>>()
            .map_err(Into::into)
    }

    pub fn load_ffmpeg_preview_settings(&self) -> Result<FfmpegPreviewSettings> {
        let conn = self.open()?;
        let thumbnail_count = load_setting_usize(
            &conn,
            "ffmpeg_preview_thumbnail_count",
            15,
            1,
            60,
        )?;
        let interval_seconds = match load_optional_setting_u32(
            &conn,
            "ffmpeg_preview_interval_seconds",
        )? {
            Some(value) => value.clamp(1, 3600),
            None => {
                let migrated_minutes = load_optional_setting_u32(
                    &conn,
                    "ffmpeg_preview_interval_minutes",
                )?;
                migrated_minutes.map(|value| value.saturating_mul(60)).unwrap_or(120)
            }
        };
        Ok(FfmpegPreviewSettings {
            thumbnail_count,
            interval_seconds,
        })
    }

    pub fn save_ffmpeg_preview_settings(
        &self,
        settings: FfmpegPreviewSettings,
    ) -> Result<FfmpegPreviewSettings> {
        let normalized = FfmpegPreviewSettings {
            thumbnail_count: settings.thumbnail_count.clamp(1, 60),
            interval_seconds: settings.interval_seconds.clamp(1, 3600),
        };
        let conn = self.open()?;
        conn.execute(
            "INSERT INTO app_settings (key, value)
             VALUES (?1, ?2)
             ON CONFLICT(key) DO UPDATE SET value = excluded.value",
            params![
                "ffmpeg_preview_thumbnail_count",
                normalized.thumbnail_count.to_string()
            ],
        )?;
        conn.execute(
            "INSERT INTO app_settings (key, value)
             VALUES (?1, ?2)
             ON CONFLICT(key) DO UPDATE SET value = excluded.value",
            params![
                "ffmpeg_preview_interval_seconds",
                normalized.interval_seconds.to_string()
            ],
        )?;
        conn.execute(
            "DELETE FROM app_settings WHERE key = ?1",
            ["ffmpeg_preview_interval_minutes"],
        )?;
        Ok(normalized)
    }

    pub fn load_preview_extension_settings(&self) -> Result<PreviewExtensionSettings> {
        let conn = self.open()?;
        let image_extensions =
            load_optional_setting_string(&conn, "preview_image_extensions")?.unwrap_or_else(
                || "png jpg jpeg bmp gif webp tif tiff".to_string(),
            );
        let video_extensions =
            load_optional_setting_string(&conn, "preview_video_extensions")?.unwrap_or_else(
                || "mp4 mkv avi mov webm wmv m4v mpg mpeg".to_string(),
            );
        Ok(PreviewExtensionSettings {
            image_extensions,
            video_extensions,
        })
    }

    pub fn save_preview_extension_settings(
        &self,
        settings: &PreviewExtensionSettings,
    ) -> Result<PreviewExtensionSettings> {
        let normalized = PreviewExtensionSettings {
            image_extensions: normalize_extensions_text(&settings.image_extensions),
            video_extensions: normalize_extensions_text(&settings.video_extensions),
        };
        let conn = self.open()?;
        save_setting_string(
            &conn,
            "preview_image_extensions",
            &normalized.image_extensions,
        )?;
        save_setting_string(
            &conn,
            "preview_video_extensions",
            &normalized.video_extensions,
        )?;
        Ok(normalized)
    }

    pub fn load_app_config(&self, legacy: Option<&AppConfig>) -> Result<AppConfig> {
        let conn = self.open()?;
        let defaults = AppConfig::default();

        let selected_roots = match load_optional_setting_json::<Vec<String>>(
            &conn,
            "selected_roots",
        )? {
            Some(value) => value,
            None => legacy
                .map(|config| config.selected_roots.clone())
                .unwrap_or_else(available_roots),
        };
        let favorites = match load_optional_setting_json::<Vec<FavoriteSearch>>(
            &conn,
            "favorites",
        )? {
            Some(value) => value,
            None => legacy
                .map(|config| config.favorites.clone())
                .unwrap_or_default(),
        };
        let index_all_extensions = match load_optional_setting_bool(
            &conn,
            "index_all_extensions",
        )? {
            Some(value) => value,
            None => legacy
                .map(|config| config.index_all_extensions)
                .unwrap_or(defaults.index_all_extensions),
        };
        let indexed_extensions = match load_optional_setting_string(
            &conn,
            "indexed_extensions",
        )? {
            Some(value) if !value.trim().is_empty() => value,
            _ => legacy
                .map(|config| config.indexed_extensions.clone())
                .unwrap_or_else(default_indexed_extensions),
        };
        let min_index_size_bytes = match load_optional_setting_u64(
            &conn,
            "min_index_size_bytes",
        )? {
            Some(value) => value,
            None => legacy
                .map(|config| config.min_index_size_bytes)
                .unwrap_or(DEFAULT_MIN_INDEX_SIZE_BYTES),
        };

        let config = AppConfig {
            selected_roots,
            favorites,
            index_all_extensions,
            indexed_extensions,
            min_index_size_bytes,
        };

        self.save_app_config(&config)?;
        Ok(config)
    }

    pub fn save_app_config(&self, config: &AppConfig) -> Result<()> {
        let conn = self.open()?;
        save_setting_json(&conn, "selected_roots", &config.selected_roots)?;
        save_setting_json(&conn, "favorites", &config.favorites)?;
        save_setting_string(
            &conn,
            "index_all_extensions",
            if config.index_all_extensions { "1" } else { "0" },
        )?;
        save_setting_string(&conn, "indexed_extensions", &config.indexed_extensions)?;
        save_setting_string(
            &conn,
            "min_index_size_bytes",
            &config.min_index_size_bytes.to_string(),
        )?;
        Ok(())
    }

    fn initialize(&self) -> Result<()> {
        if let Some(parent) = self.db_path.parent() {
            std::fs::create_dir_all(parent)
                .with_context(|| format!("failed to create {}", parent.display()))?;
        }

        let conn = self.open()?;
        conn.execute_batch(
            "PRAGMA journal_mode = WAL;
            PRAGMA synchronous = NORMAL;
            PRAGMA temp_store = MEMORY;
            CREATE TABLE IF NOT EXISTS files (
                id INTEGER PRIMARY KEY,
                root_path TEXT NOT NULL,
                full_path TEXT NOT NULL UNIQUE,
                filename TEXT NOT NULL,
                normalized_filename TEXT NOT NULL,
                normalized_full_path TEXT NOT NULL DEFAULT '',
                extension TEXT NOT NULL,
                modified_unix_secs INTEGER NOT NULL,
                size_bytes INTEGER NOT NULL
            );
            CREATE TABLE IF NOT EXISTS file_trigrams (
                trigram TEXT NOT NULL,
                file_id INTEGER NOT NULL,
                FOREIGN KEY(file_id) REFERENCES files(id) ON DELETE CASCADE
            );
            CREATE INDEX IF NOT EXISTS idx_files_normalized_filename
                ON files(normalized_filename);
            CREATE INDEX IF NOT EXISTS idx_file_trigrams_trigram
                ON file_trigrams(trigram);
            CREATE INDEX IF NOT EXISTS idx_file_trigrams_file_id
                ON file_trigrams(file_id);
            CREATE TABLE IF NOT EXISTS app_settings (
                key TEXT PRIMARY KEY,
                value TEXT NOT NULL
            );
            CREATE TABLE IF NOT EXISTS roots (
                root_path TEXT PRIMARY KEY,
                last_scan_unix_secs INTEGER NOT NULL
            );",
        )?;
        ensure_files_schema(&conn)?;
        Ok(())
    }

    fn open(&self) -> Result<Connection> {
        Connection::open(&self.db_path)
            .with_context(|| format!("failed to open database at {}", self.db_path.display()))
    }
}

fn parse_search_expression(query: &str) -> Vec<Vec<String>> {
    query
        .split("||")
        .map(|or_group| {
            or_group
                .split("&&")
                .map(str::trim)
                .map(normalize)
                .filter(|term| !term.is_empty())
                .collect::<Vec<_>>()
        })
        .filter(|group| !group.is_empty())
        .collect()
}

fn search_where_clause(expression: &[Vec<String>]) -> String {
    expression
        .iter()
        .map(|group| {
            let and_clause = (0..group.len())
                .map(|_| "(normalized_filename LIKE ? OR normalized_full_path LIKE ?)")
                .collect::<Vec<_>>()
                .join(" AND ");
            format!("({and_clause})")
        })
        .collect::<Vec<_>>()
        .join(" OR ")
}

fn search_params(expression: &[Vec<String>]) -> Vec<rusqlite::types::Value> {
    let mut values = Vec::new();
    for group in expression {
        for term in group {
            let value = format!("%{term}%");
            values.push(value.clone().into());
            values.push(value.into());
        }
    }
    values
}

fn load_setting_usize(
    conn: &Connection,
    key: &str,
    default: usize,
    min: usize,
    max: usize,
) -> Result<usize> {
    let value = conn.query_row(
        "SELECT value FROM app_settings WHERE key = ?1",
        [key],
        |row| row.get::<_, String>(0),
    );
    let parsed = match value {
        Ok(raw) => raw.parse::<usize>().ok(),
        Err(rusqlite::Error::QueryReturnedNoRows) => None,
        Err(err) => return Err(err.into()),
    };
    Ok(parsed.unwrap_or(default).clamp(min, max))
}

fn load_optional_setting_u32(conn: &Connection, key: &str) -> Result<Option<u32>> {
    Ok(load_optional_setting_string(conn, key)?
        .and_then(|raw| raw.parse::<u32>().ok()))
}

fn load_optional_setting_u64(conn: &Connection, key: &str) -> Result<Option<u64>> {
    Ok(load_optional_setting_string(conn, key)?
        .and_then(|raw| raw.parse::<u64>().ok()))
}

fn load_optional_setting_bool(conn: &Connection, key: &str) -> Result<Option<bool>> {
    Ok(load_optional_setting_string(conn, key)?.and_then(|raw| match raw.trim() {
        "1" => Some(true),
        "0" => Some(false),
        value if value.eq_ignore_ascii_case("true") => Some(true),
        value if value.eq_ignore_ascii_case("false") => Some(false),
        _ => None,
    }))
}

fn load_optional_setting_json<T>(conn: &Connection, key: &str) -> Result<Option<T>>
where
    T: DeserializeOwned,
{
    Ok(load_optional_setting_string(conn, key)?
        .and_then(|raw| serde_json::from_str::<T>(&raw).ok()))
}

fn load_optional_setting_string(conn: &Connection, key: &str) -> Result<Option<String>> {
    let value = conn.query_row(
        "SELECT value FROM app_settings WHERE key = ?1",
        [key],
        |row| row.get::<_, String>(0),
    );
    match value {
        Ok(raw) => Ok(Some(raw)),
        Err(rusqlite::Error::QueryReturnedNoRows) => Ok(None),
        Err(err) => Err(err.into()),
    }
}

fn normalize_extensions_text(raw: &str) -> String {
    let mut extensions = raw
        .split_whitespace()
        .map(|item| item.trim().trim_start_matches('.').to_ascii_lowercase())
        .filter(|item| !item.is_empty())
        .collect::<Vec<_>>();
    extensions.sort();
    extensions.dedup();
    extensions.join(" ")
}

fn save_setting_json<T>(conn: &Connection, key: &str, value: &T) -> Result<()>
where
    T: Serialize,
{
    save_setting_string(conn, key, &serde_json::to_string(value)?)
}

fn save_setting_string(conn: &Connection, key: &str, value: &str) -> Result<()> {
    conn.execute(
        "INSERT INTO app_settings (key, value)
         VALUES (?1, ?2)
         ON CONFLICT(key) DO UPDATE SET value = excluded.value",
        params![key, value],
    )?;
    Ok(())
}

fn order_clause(sort_field: &SortField, sort_direction: &SortDirection) -> String {
    let direction = match sort_direction {
        SortDirection::Asc => "ASC",
        SortDirection::Desc => "DESC",
    };

    match sort_field {
        SortField::Name => format!("filename {direction}, score DESC, full_path ASC"),
        SortField::Modified => {
            format!("modified_unix_secs {direction}, filename ASC, full_path ASC")
        }
        SortField::Size => format!("size_bytes {direction}, filename ASC, full_path ASC"),
    }
}

fn map_search(row: &rusqlite::Row<'_>) -> rusqlite::Result<SearchResult> {
    Ok(SearchResult {
        full_path: row.get(0)?,
        filename: row.get(1)?,
        extension: row.get(2)?,
        root: row.get(3)?,
        size_bytes: row.get(4)?,
        modified_unix_secs: row.get(5)?,
        score: row.get(6)?,
    })
}

pub fn build_record(
    root: &str,
    full_path: &Path,
    metadata: &std::fs::Metadata,
) -> Option<FileRecord> {
    let filename = full_path.file_name()?.to_string_lossy().to_string();
    let normalized_filename = normalize(&filename);
    let extension = full_path
        .extension()
        .map(|value| value.to_string_lossy().to_string())
        .unwrap_or_default();
    let modified_unix_secs = metadata
        .modified()
        .ok()
        .and_then(system_time_to_unix_secs)
        .unwrap_or_default();

    Some(FileRecord {
        root: root.to_string(),
        full_path: full_path.to_string_lossy().to_string(),
        filename,
        normalized_filename,
        normalized_full_path: normalize(&full_path.to_string_lossy()),
        extension,
        modified_unix_secs,
        size_bytes: metadata.len().try_into().ok()?,
    })
}

pub fn normalize(value: &str) -> String {
    value.to_lowercase()
}

pub fn unique_trigrams(value: &str) -> Vec<String> {
    let chars: Vec<char> = value.chars().collect();
    if chars.len() < 3 {
        return vec![value.to_string()];
    }

    let mut set = HashSet::new();
    for window in chars.windows(3) {
        let trigram: String = window.iter().collect();
        set.insert(trigram);
    }

    let mut items: Vec<_> = set.into_iter().collect();
    items.sort();
    items
}

fn system_time_to_unix_secs(time: SystemTime) -> Option<i64> {
    let duration = time.duration_since(UNIX_EPOCH).ok()?;
    i64::try_from(duration.as_secs()).ok()
}

fn now_unix_secs() -> i64 {
    system_time_to_unix_secs(SystemTime::now()).unwrap_or_default()
}

fn ensure_files_schema(conn: &Connection) -> Result<()> {
    let mut stmt = conn.prepare("PRAGMA table_info(files)")?;
    let columns = stmt
        .query_map([], |row| row.get::<_, String>(1))?
        .collect::<rusqlite::Result<Vec<_>>>()?;

    if !columns.iter().any(|column| column == "normalized_full_path") {
        conn.execute(
            "ALTER TABLE files ADD COLUMN normalized_full_path TEXT NOT NULL DEFAULT ''",
            [],
        )?;
        conn.execute(
            "UPDATE files SET normalized_full_path = LOWER(full_path) WHERE normalized_full_path = ''",
            [],
        )?;
    }

    conn.execute(
        "CREATE INDEX IF NOT EXISTS idx_files_normalized_full_path ON files(normalized_full_path)",
        [],
    )?;

    Ok(())
}
