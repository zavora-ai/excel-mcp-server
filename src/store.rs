use std::collections::HashMap;
use std::path::PathBuf;
use std::time::{Duration, Instant};

use uuid::Uuid;

use crate::error::ExcelMcpError;
use crate::files::FileAccess;

/// Most workbooks open at once.
pub const DEFAULT_MAX_CAPACITY: usize = 10;

/// Inactivity after which an open workbook is discarded.
pub const DEFAULT_TTL: Duration = Duration::from_secs(30 * 60);

/// A single workbook in the store — always backed by zavora-xlsx.
pub struct WorkbookEntry {
    pub id: String,
    pub data: zavora_xlsx::Workbook,
    pub read_only: bool,
    pub last_access: Instant,
    /// Canonical path the workbook was opened from; saving back to it needs no `overwrite`.
    pub source_path: Option<PathBuf>,
}

impl WorkbookEntry {
    /// An entry for `data`; the store assigns the id when it is inserted.
    pub fn new(data: zavora_xlsx::Workbook) -> Self {
        Self {
            id: String::new(),
            data,
            read_only: false,
            last_access: Instant::now(),
            source_path: None,
        }
    }

    /// Marks the entry read-only.
    pub fn read_only(mut self, read_only: bool) -> Self {
        self.read_only = read_only;
        self
    }

    /// Records the file the workbook was opened from.
    pub fn with_source_path(mut self, path: PathBuf) -> Self {
        self.source_path = Some(path);
        self
    }
}

/// Manages the lifecycle of all open workbooks and the directories tools may touch.
pub struct WorkbookStore {
    workbooks: HashMap<String, WorkbookEntry>,
    max_capacity: usize,
    ttl: Duration,
    files: Option<FileAccess>,
    /// Why file access is disabled, when it is.
    files_error: Option<String>,
}

impl std::fmt::Debug for WorkbookStore {
    fn fmt(&self, f: &mut std::fmt::Formatter<'_>) -> std::fmt::Result {
        f.debug_struct("WorkbookStore")
            .field("open_count", &self.workbooks.len())
            .field("max_capacity", &self.max_capacity)
            .field("ttl", &self.ttl)
            .field("files", &self.files)
            .finish()
    }
}

impl WorkbookStore {
    /// A store whose file access comes from the environment (see [`FileAccess::from_env`]).
    ///
    /// When that configuration is invalid, every file operation fails with the reason, and the
    /// workbooks held in memory keep working.
    pub fn new() -> Self {
        Self::from_file_access_result(FileAccess::from_env())
    }

    /// A store confined to `files`, ignoring the environment.
    pub fn from_file_access(files: FileAccess) -> Self {
        Self::build(Some(files), None)
    }

    /// A store confined to `files`, or with file access disabled for the given reason. The
    /// workbooks held in memory work either way; file tools return the reason.
    pub fn from_file_access_result(files: Result<FileAccess, ExcelMcpError>) -> Self {
        match files {
            Ok(files) => Self::build(Some(files), None),
            Err(e) => {
                tracing::warn!(error = %e, "file access is disabled");
                let reason = match e {
                    ExcelMcpError::PermissionDenied(m) | ExcelMcpError::InvalidInput(m) => m,
                    other => other.to_string(),
                };
                Self::build(None, Some(reason))
            }
        }
    }

    fn build(files: Option<FileAccess>, files_error: Option<String>) -> Self {
        Self {
            workbooks: HashMap::new(),
            max_capacity: DEFAULT_MAX_CAPACITY,
            ttl: DEFAULT_TTL,
            files,
            files_error,
        }
    }

    pub fn with_config(max_capacity: usize, ttl: Duration) -> Self {
        Self {
            max_capacity,
            ttl,
            ..Self::new()
        }
    }

    /// Replaces the directories tools may read and write.
    pub fn with_file_access(mut self, files: FileAccess) -> Self {
        self.set_file_access(files);
        self
    }

    /// Replaces the directories tools may read and write, keeping the open workbooks.
    pub fn set_file_access(&mut self, files: FileAccess) {
        self.files = Some(files);
        self.files_error = None;
    }

    /// The directories tools may read and write.
    ///
    /// # Errors
    ///
    /// Returns [`ExcelMcpError::PermissionDenied`] when the configuration was invalid.
    pub fn files(&self) -> Result<&FileAccess, ExcelMcpError> {
        self.files.as_ref().ok_or_else(|| {
            let reason = self
                .files_error
                .clone()
                .unwrap_or_else(|| "file access is disabled".to_string());
            ExcelMcpError::PermissionDenied(format!("file access is disabled: {reason}"))
        })
    }

    /// The inactivity timeout after which an open workbook is discarded.
    pub fn ttl(&self) -> Duration {
        self.ttl
    }

    /// The most workbooks that may be open at once.
    pub fn max_capacity(&self) -> usize {
        self.max_capacity
    }

    pub fn insert(&mut self, mut entry: WorkbookEntry) -> Result<String, ExcelMcpError> {
        self.evict_expired();
        if self.workbooks.len() >= self.max_capacity {
            return Err(ExcelMcpError::CapacityExceeded(format!(
                "Workbook store is at maximum capacity ({}). Save and close an existing workbook first.",
                self.max_capacity
            )));
        }
        let id = Uuid::new_v4().to_string();
        entry.id = id.clone();
        entry.last_access = Instant::now();
        self.workbooks.insert(id.clone(), entry);
        Ok(id)
    }

    pub fn get(&mut self, id: &str) -> Option<&WorkbookEntry> {
        self.evict_expired();
        if let Some(entry) = self.workbooks.get_mut(id) {
            entry.last_access = Instant::now();
        }
        self.workbooks.get(id)
    }

    pub fn get_mut(&mut self, id: &str) -> Option<&mut WorkbookEntry> {
        self.evict_expired();
        if let Some(entry) = self.workbooks.get_mut(id) {
            entry.last_access = Instant::now();
        }
        self.workbooks.get_mut(id)
    }

    pub fn remove(&mut self, id: &str) -> Option<WorkbookEntry> {
        self.workbooks.remove(id)
    }

    pub fn evict_expired(&mut self) -> Vec<String> {
        let now = Instant::now();
        let ttl = self.ttl;
        let expired: Vec<String> = self
            .workbooks
            .iter()
            .filter(|(_, e)| now.duration_since(e.last_access) > ttl)
            .map(|(id, _)| id.clone())
            .collect();
        for id in &expired {
            self.workbooks.remove(id);
        }
        expired
    }

    pub fn open_ids(&self) -> Vec<String> {
        let mut ids: Vec<String> = self.workbooks.keys().cloned().collect();
        ids.sort();
        ids
    }

    /// The open workbooks, ordered by id.
    pub fn entries(&mut self) -> Vec<&WorkbookEntry> {
        self.evict_expired();
        let mut entries: Vec<&WorkbookEntry> = self.workbooks.values().collect();
        entries.sort_by(|a, b| a.id.cmp(&b.id));
        entries
    }
    pub fn is_full(&self) -> bool {
        self.workbooks.len() >= self.max_capacity
    }
}

impl Default for WorkbookStore {
    fn default() -> Self {
        Self::new()
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    fn make_entry() -> WorkbookEntry {
        WorkbookEntry::new(zavora_xlsx::Workbook::new())
    }

    #[test]
    fn test_capacity_enforcement() {
        let mut store = WorkbookStore::with_config(2, Duration::from_secs(600));
        let _id1 = store.insert(make_entry()).unwrap();
        let _id2 = store.insert(make_entry()).unwrap();
        assert!(store.insert(make_entry()).is_err());
    }

    #[test]
    fn test_ttl_eviction() {
        let mut store = WorkbookStore::with_config(10, Duration::from_millis(1));
        let id = store.insert(make_entry()).unwrap();
        std::thread::sleep(Duration::from_millis(10));
        assert!(store.get(&id).is_none());
    }

    #[test]
    fn test_remove() {
        let mut store = WorkbookStore::with_config(10, Duration::from_secs(600));
        let id = store.insert(make_entry()).unwrap();
        assert!(store.remove(&id).is_some());
        assert!(store.get(&id).is_none());
    }
}
