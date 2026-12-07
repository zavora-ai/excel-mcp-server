//! Which files the server may read and write.
//!
//! Every path a tool receives is resolved against a set of root directories. A path is accepted
//! only when its canonical form — with `..` collapsed and symbolic links followed — lies inside
//! one of the roots, so neither `..` nor a symlink can reach a file outside them.

use std::io::{Read, Write};
use std::path::{Path, PathBuf};

use crate::error::ExcelMcpError;

/// Environment variable naming the root directories, separated like `PATH`.
pub const ROOTS_ENV: &str = "EXCEL_MCP_ROOTS";

/// How to name the directories the server may use, for messages that refuse a path.
pub const CONFIGURE_ROOTS: &str = "Name the directories the server may use with --root DIR \
     (repeatable) or the EXCEL_MCP_ROOTS environment variable (a PATH-style list), then restart \
     the server.";

/// Environment variable overriding the largest file the server reads, in bytes.
pub const MAX_FILE_BYTES_ENV: &str = "EXCEL_MCP_MAX_FILE_BYTES";

/// Default for the largest workbook or image the server reads: 100 MiB.
pub const DEFAULT_MAX_FILE_BYTES: u64 = 100 * 1024 * 1024;

/// Extensions a workbook may be saved under.
pub const WORKBOOK_EXTENSIONS: &[&str] = &["xlsx", "xlsm", "xltx", "xltm"];

/// The directories the server may touch, and how large a file it reads.
///
/// # Example
///
/// ```
/// use excel_mcp_server::files::FileAccess;
///
/// let dir = std::env::temp_dir();
/// let access = FileAccess::new([&dir]).unwrap().with_max_file_bytes(10 * 1024 * 1024);
/// assert_eq!(access.roots().len(), 1);
/// ```
#[derive(Debug, Clone)]
pub struct FileAccess {
    roots: Vec<PathBuf>,
    max_file_bytes: u64,
}

/// A validated destination for a save.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct OutputTarget {
    /// Canonical destination path.
    pub path: PathBuf,
    /// Whether a file already exists there.
    pub exists: bool,
    /// Lower-cased extension, one of [`WORKBOOK_EXTENSIONS`].
    pub extension: String,
}

impl FileAccess {
    /// Confines file access to `roots`.
    ///
    /// # Errors
    ///
    /// Returns [`ExcelMcpError::InvalidInput`] when no root is given or a root is not an
    /// existing directory.
    pub fn new(roots: impl IntoIterator<Item = impl AsRef<Path>>) -> Result<Self, ExcelMcpError> {
        let mut canonical = Vec::new();
        for root in roots {
            let root = root.as_ref();
            let resolved = std::fs::canonicalize(root).map_err(|e| {
                ExcelMcpError::InvalidInput(format!(
                    "root directory '{}' is not accessible: {e}",
                    root.display()
                ))
            })?;
            if !resolved.is_dir() {
                return Err(ExcelMcpError::InvalidInput(format!(
                    "root '{}' is not a directory",
                    root.display()
                )));
            }
            if !canonical.contains(&resolved) {
                canonical.push(resolved);
            }
        }
        if canonical.is_empty() {
            return Err(ExcelMcpError::InvalidInput(
                "at least one root directory is required".into(),
            ));
        }
        Ok(Self {
            roots: canonical,
            max_file_bytes: DEFAULT_MAX_FILE_BYTES,
        })
    }

    /// Reads the configuration from the environment.
    ///
    /// Roots come from [`ROOTS_ENV`] (a `PATH`-style list); without it, the current working
    /// directory is the only root — unless that is the file-system root, which a client
    /// launching the server from `/` would otherwise expose whole. [`MAX_FILE_BYTES_ENV`]
    /// overrides the file-size limit.
    ///
    /// # Errors
    ///
    /// - [`ExcelMcpError::PermissionDenied`] when no root is configured and the working
    ///   directory is the file-system root (or unknown).
    /// - [`ExcelMcpError::InvalidInput`] when a configured root is not a directory or the size
    ///   limit is not a positive integer.
    pub fn from_env() -> Result<Self, ExcelMcpError> {
        let roots: Vec<PathBuf> = match std::env::var_os(ROOTS_ENV) {
            Some(value) if !value.is_empty() => std::env::split_paths(&value)
                .filter(|p| !p.as_os_str().is_empty())
                .collect(),
            _ => {
                let cwd = std::env::current_dir().map_err(|e| {
                    ExcelMcpError::PermissionDenied(format!(
                        "no directory is allowed: the working directory is unknown ({e}). {CONFIGURE_ROOTS}"
                    ))
                })?;
                if cwd.parent().is_none() {
                    return Err(ExcelMcpError::PermissionDenied(format!(
                        "no directory is allowed: the server was started from the file-system \
                         root ({}) and no root directory is configured. {CONFIGURE_ROOTS}",
                        cwd.display()
                    )));
                }
                vec![cwd]
            }
        };
        Self::new(roots)?.with_limits_from_env()
    }

    /// Applies [`MAX_FILE_BYTES_ENV`], when set, to this configuration.
    ///
    /// # Errors
    ///
    /// Returns [`ExcelMcpError::InvalidInput`] when the value is not a positive integer.
    pub fn with_limits_from_env(self) -> Result<Self, ExcelMcpError> {
        match std::env::var(MAX_FILE_BYTES_ENV) {
            Ok(value) => {
                let bytes = value
                    .trim()
                    .parse::<u64>()
                    .ok()
                    .filter(|b| *b > 0)
                    .ok_or_else(|| {
                        ExcelMcpError::InvalidInput(format!(
                            "{MAX_FILE_BYTES_ENV} must be a positive number of bytes, got '{value}'"
                        ))
                    })?;
                Ok(self.with_max_file_bytes(bytes))
            }
            Err(_) => Ok(self),
        }
    }

    /// Sets the largest file, in bytes, that the server reads.
    pub fn with_max_file_bytes(mut self, bytes: u64) -> Self {
        self.max_file_bytes = bytes;
        self
    }

    /// The canonical root directories.
    pub fn roots(&self) -> &[PathBuf] {
        &self.roots
    }

    /// The largest file, in bytes, that the server reads.
    pub fn max_file_bytes(&self) -> u64 {
        self.max_file_bytes
    }

    /// A description of the roots, for messages that tell the caller where files may live.
    pub fn describe_roots(&self) -> String {
        self.roots
            .iter()
            .map(|r| r.display().to_string())
            .collect::<Vec<_>>()
            .join(", ")
    }

    fn absolute(&self, path: &str) -> Result<PathBuf, ExcelMcpError> {
        let trimmed = path.trim();
        if trimmed.is_empty() {
            return Err(ExcelMcpError::InvalidInput("file path is empty".into()));
        }
        if trimmed.contains('\0') {
            return Err(ExcelMcpError::InvalidInput(
                "file path contains a NUL byte".into(),
            ));
        }
        let candidate = PathBuf::from(trimmed);
        // Relative paths resolve against the first root, not the process working directory,
        // so a client cannot depend on where the server happened to be started.
        Ok(if candidate.is_absolute() {
            candidate
        } else {
            self.roots[0].join(candidate)
        })
    }

    fn inside_roots(&self, canonical: &Path) -> bool {
        self.roots.iter().any(|root| canonical.starts_with(root))
    }

    fn outside(&self, path: &str) -> ExcelMcpError {
        ExcelMcpError::PermissionDenied(format!(
            "'{path}' is outside the directories this server may access ({})",
            self.describe_roots()
        ))
    }

    /// Resolves an existing regular file inside the roots that is no larger than the limit.
    ///
    /// # Errors
    ///
    /// - [`ExcelMcpError::NotFound`] when nothing exists at the path.
    /// - [`ExcelMcpError::PermissionDenied`] when the resolved file is outside the roots.
    /// - [`ExcelMcpError::InvalidInput`] when the path is not a regular file or is too large.
    pub fn resolve_existing_file(&self, path: &str) -> Result<PathBuf, ExcelMcpError> {
        let absolute = self.absolute(path)?;
        let canonical = match std::fs::canonicalize(&absolute) {
            Ok(c) => c,
            Err(e) if e.kind() == std::io::ErrorKind::NotFound => {
                // Report a missing file outside the roots as refused, not missing, so the
                // answer does not reveal what exists outside them.
                if !self.inside_roots(&nearest_canonical(&absolute)) {
                    return Err(self.outside(path));
                }
                return Err(ExcelMcpError::NotFound(format!("file not found: {path}")));
            }
            Err(e) => {
                return Err(ExcelMcpError::IoError(format!(
                    "cannot resolve '{path}': {e}"
                )));
            }
        };
        if !self.inside_roots(&canonical) {
            return Err(self.outside(path));
        }
        let metadata = std::fs::metadata(&canonical)?;
        if !metadata.is_file() {
            return Err(ExcelMcpError::InvalidInput(format!(
                "'{path}' is not a regular file"
            )));
        }
        if metadata.len() > self.max_file_bytes {
            return Err(ExcelMcpError::InvalidInput(format!(
                "'{path}' is {} bytes, larger than the {} byte limit",
                metadata.len(),
                self.max_file_bytes
            )));
        }
        Ok(canonical)
    }

    /// Reads an existing file inside the roots, enforcing the size limit on the bytes read.
    ///
    /// # Errors
    ///
    /// As [`FileAccess::resolve_existing_file`], plus [`ExcelMcpError::InvalidInput`] when the
    /// file grew past the limit after it was checked.
    pub fn read_file(&self, path: &str) -> Result<Vec<u8>, ExcelMcpError> {
        let canonical = self.resolve_existing_file(path)?;
        let mut bytes = Vec::new();
        std::fs::File::open(&canonical)?
            .take(self.max_file_bytes + 1)
            .read_to_end(&mut bytes)?;
        if bytes.len() as u64 > self.max_file_bytes {
            return Err(ExcelMcpError::InvalidInput(format!(
                "'{path}' is larger than the {} byte limit",
                self.max_file_bytes
            )));
        }
        Ok(bytes)
    }

    /// Resolves a save destination inside the roots whose extension is in `extensions`.
    ///
    /// The parent directory must already exist. When the destination is a symbolic link, the
    /// link is followed and its target must also lie inside the roots.
    ///
    /// # Errors
    ///
    /// - [`ExcelMcpError::InvalidInput`] for a missing file name, a wrong extension, a missing
    ///   parent directory, or a destination that is a directory.
    /// - [`ExcelMcpError::PermissionDenied`] when the destination is outside the roots.
    pub fn resolve_output_file(
        &self,
        path: &str,
        extensions: &[&str],
    ) -> Result<OutputTarget, ExcelMcpError> {
        let absolute = self.absolute(path)?;
        let file_name = absolute
            .file_name()
            .filter(|n| *n != "." && *n != "..")
            .ok_or_else(|| ExcelMcpError::InvalidInput(format!("'{path}' does not name a file")))?
            .to_owned();
        let extension = Path::new(&file_name)
            .extension()
            .and_then(|e| e.to_str())
            .map(str::to_ascii_lowercase)
            .filter(|e| extensions.contains(&e.as_str()))
            .ok_or_else(|| {
                ExcelMcpError::InvalidInput(format!(
                    "'{path}' must end in one of: .{}",
                    extensions.join(", .")
                ))
            })?;
        let parent = absolute.parent().unwrap_or(Path::new("/"));
        let parent = std::fs::canonicalize(parent).map_err(|_| {
            ExcelMcpError::InvalidInput(format!(
                "the directory for '{path}' does not exist; create it first"
            ))
        })?;
        let mut target = parent.join(&file_name);
        let exists = match std::fs::symlink_metadata(&target) {
            Ok(meta) if meta.file_type().is_symlink() => {
                target = std::fs::canonicalize(&target).map_err(|_| {
                    ExcelMcpError::InvalidInput(format!("'{path}' is a dangling symbolic link"))
                })?;
                true
            }
            Ok(_) => true,
            Err(_) => false,
        };
        if !self.inside_roots(&target) {
            return Err(self.outside(path));
        }
        if exists && !target.is_file() {
            return Err(ExcelMcpError::InvalidInput(format!(
                "'{path}' exists and is not a regular file"
            )));
        }
        Ok(OutputTarget {
            path: target,
            exists,
            extension,
        })
    }
}

/// The canonical form of the deepest existing ancestor of `path`, with the remaining
/// components appended after collapsing `.` and `..`.
fn nearest_canonical(path: &Path) -> PathBuf {
    let mut normal = PathBuf::new();
    for component in path.components() {
        match component {
            std::path::Component::ParentDir => {
                normal.pop();
            }
            std::path::Component::CurDir => {}
            other => normal.push(other),
        }
    }
    let mut existing = normal.as_path();
    let mut rest = Vec::new();
    loop {
        if let Ok(canonical) = std::fs::canonicalize(existing) {
            return rest
                .iter()
                .rev()
                .fold(canonical, |acc, part| acc.join(part));
        }
        match (existing.parent(), existing.file_name()) {
            (Some(parent), Some(name)) => {
                rest.push(name.to_owned());
                existing = parent;
            }
            _ => return normal,
        }
    }
}

/// Writes `bytes` to `target` through a temporary file in the same directory and a rename.
///
/// A reader never sees a half-written workbook, a failed save leaves the old file intact, and
/// the rename replaces the destination entry itself, so a symbolic link planted there after
/// validation is replaced rather than written through.
///
/// # Errors
///
/// Returns the I/O error of the write, sync or rename; the temporary file is removed.
pub fn write_atomically(target: &Path, bytes: &[u8]) -> std::io::Result<()> {
    let dir = target.parent().unwrap_or(Path::new("."));
    let name = target
        .file_name()
        .map(|n| n.to_string_lossy().into_owned())
        .unwrap_or_default();
    let temp = dir.join(format!(".{name}.{}.tmp", uuid::Uuid::new_v4().simple()));
    let result = (|| {
        let mut file = std::fs::OpenOptions::new()
            .write(true)
            .create_new(true)
            .open(&temp)?;
        file.write_all(bytes)?;
        file.sync_all()?;
        if let Ok(existing) = std::fs::metadata(target) {
            file.set_permissions(existing.permissions())?;
        }
        drop(file);
        std::fs::rename(&temp, target)
    })();
    if result.is_err() {
        let _ = std::fs::remove_file(&temp);
    }
    result
}

#[cfg(test)]
mod tests {
    use super::*;

    fn temp_root() -> (tempfile::TempDir, FileAccess) {
        let dir = tempfile::tempdir().unwrap();
        let access = FileAccess::new([dir.path()]).unwrap();
        (dir, access)
    }

    #[test]
    fn relative_paths_resolve_against_the_first_root() {
        let (dir, access) = temp_root();
        std::fs::write(dir.path().join("a.xlsx"), b"x").unwrap();
        let resolved = access.resolve_existing_file("a.xlsx").unwrap();
        assert_eq!(resolved, dir.path().canonicalize().unwrap().join("a.xlsx"));
    }

    #[test]
    fn dot_dot_cannot_leave_the_root() {
        let outer = tempfile::tempdir().unwrap();
        let inner = outer.path().join("inner");
        std::fs::create_dir(&inner).unwrap();
        std::fs::write(outer.path().join("secret.xlsx"), b"x").unwrap();
        let access = FileAccess::new([&inner]).unwrap();
        assert!(matches!(
            access.resolve_existing_file("../secret.xlsx"),
            Err(ExcelMcpError::PermissionDenied(_))
        ));
        assert!(matches!(
            access.resolve_output_file("../out.xlsx", WORKBOOK_EXTENSIONS),
            Err(ExcelMcpError::PermissionDenied(_))
        ));
    }

    #[test]
    fn missing_files_outside_the_roots_are_refused_not_reported_missing() {
        let (dir, access) = temp_root();
        assert!(matches!(
            access.resolve_existing_file("../nothing-here.xlsx"),
            Err(ExcelMcpError::PermissionDenied(_))
        ));
        assert!(matches!(
            access.resolve_existing_file("nothing-here.xlsx"),
            Err(ExcelMcpError::NotFound(_))
        ));
        let inside = dir.path().join("sub/../nothing-here.xlsx");
        assert!(matches!(
            access.resolve_existing_file(inside.to_str().unwrap()),
            Err(ExcelMcpError::NotFound(_))
        ));
    }

    #[test]
    fn absolute_paths_outside_the_roots_are_refused() {
        let (_dir, access) = temp_root();
        let elsewhere = tempfile::tempdir().unwrap();
        let file = elsewhere.path().join("book.xlsx");
        std::fs::write(&file, b"x").unwrap();
        assert!(matches!(
            access.resolve_existing_file(file.to_str().unwrap()),
            Err(ExcelMcpError::PermissionDenied(_))
        ));
    }

    #[cfg(unix)]
    #[test]
    fn symlinks_pointing_outside_the_roots_are_refused() {
        let (dir, access) = temp_root();
        let elsewhere = tempfile::tempdir().unwrap();
        let secret = elsewhere.path().join("secret.xlsx");
        std::fs::write(&secret, b"x").unwrap();
        std::os::unix::fs::symlink(&secret, dir.path().join("link.xlsx")).unwrap();
        std::os::unix::fs::symlink(elsewhere.path(), dir.path().join("out")).unwrap();

        assert!(matches!(
            access.resolve_existing_file("link.xlsx"),
            Err(ExcelMcpError::PermissionDenied(_))
        ));
        assert!(matches!(
            access.resolve_output_file("link.xlsx", WORKBOOK_EXTENSIONS),
            Err(ExcelMcpError::PermissionDenied(_))
        ));
        assert!(matches!(
            access.resolve_output_file("out/new.xlsx", WORKBOOK_EXTENSIONS),
            Err(ExcelMcpError::PermissionDenied(_))
        ));
    }

    #[test]
    fn output_extension_and_directory_are_checked() {
        let (dir, access) = temp_root();
        assert!(matches!(
            access.resolve_output_file("notes.txt", WORKBOOK_EXTENSIONS),
            Err(ExcelMcpError::InvalidInput(_))
        ));
        assert!(matches!(
            access.resolve_output_file("missing/book.xlsx", WORKBOOK_EXTENSIONS),
            Err(ExcelMcpError::InvalidInput(_))
        ));
        let target = access
            .resolve_output_file("Book.XLSX", WORKBOOK_EXTENSIONS)
            .unwrap();
        assert_eq!(
            target,
            OutputTarget {
                path: dir.path().canonicalize().unwrap().join("Book.XLSX"),
                exists: false,
                extension: "xlsx".into(),
            }
        );
    }

    #[test]
    fn files_over_the_size_limit_are_refused() {
        let (dir, access) = temp_root();
        let access = access.with_max_file_bytes(4);
        std::fs::write(dir.path().join("big.xlsx"), b"12345").unwrap();
        assert!(matches!(
            access.resolve_existing_file("big.xlsx"),
            Err(ExcelMcpError::InvalidInput(_))
        ));
        assert!(access.read_file("big.xlsx").is_err());
    }

    #[test]
    fn directories_are_not_files() {
        let (dir, access) = temp_root();
        std::fs::create_dir(dir.path().join("folder.xlsx")).unwrap();
        assert!(matches!(
            access.resolve_existing_file("folder.xlsx"),
            Err(ExcelMcpError::InvalidInput(_))
        ));
        assert!(matches!(
            access.resolve_output_file("folder.xlsx", WORKBOOK_EXTENSIONS),
            Err(ExcelMcpError::InvalidInput(_))
        ));
    }

    #[test]
    fn atomic_write_replaces_the_file_and_leaves_no_temporary() {
        let (dir, _access) = temp_root();
        let target = dir.path().join("book.xlsx");
        std::fs::write(&target, b"old").unwrap();
        write_atomically(&target, b"new").unwrap();
        assert_eq!(std::fs::read(&target).unwrap(), b"new");
        let leftovers: Vec<_> = std::fs::read_dir(dir.path())
            .unwrap()
            .filter_map(Result::ok)
            .filter(|e| e.file_name().to_string_lossy().ends_with(".tmp"))
            .collect();
        assert!(leftovers.is_empty());
    }
}
