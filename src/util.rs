//! Shared helpers: size caps, safe output paths, token counting, peak RSS.
//!
//! The caps here are the same doctrine as the sibling repos (redliner,
//! facturx, dxfplan): a hostile or corrupt input must fail loudly with a
//! bounded amount of work, never OOM the process or clobber the operator's
//! files.

use std::fs::File;
use std::path::Path;

/// Maximum .xlsx file size accepted (50 MiB).
pub const MAX_FILE_BYTES: u64 = 50 * 1024 * 1024;
/// Maximum total uncompressed bytes across all zip entries (zip-bomb cap).
pub const MAX_TOTAL_UNCOMPRESSED_BYTES: u64 = 200 * 1024 * 1024;
/// Maximum uncompressed bytes of a single zip entry.
pub const MAX_ENTRY_BYTES: u64 = 100 * 1024 * 1024;
/// Maximum XML element depth while streaming a part.
pub const MAX_XML_DEPTH: usize = 256;
/// Maximum formula text length (Excel itself caps formulas at 8,192 chars).
pub const MAX_FORMULA_CHARS: usize = 8192;
/// Maximum nesting depth of a formula (parens, function calls, unary
/// operators). The parser and evaluator recurse once per level, so an
/// unbounded depth overflows the stack and aborts the process (audit
/// finding F1: 3,000 nested parens crashed the CLI). 128 is far above
/// any real-world formula and bounds the stack to a few hundred KiB.
pub const MAX_FORMULA_DEPTH: usize = 128;
/// Maximum cells stored per sheet.
pub const MAX_CELLS_PER_SHEET: usize = 1_048_576;
/// Maximum sheets in one workbook.
pub const MAX_SHEETS: usize = 1000;
/// Maximum cells a single range expands to when tracing precedents.
pub const MAX_RANGE_EXPANSION: usize = 100_000;

/// Maximum evaluation recursion depth (audit finding H1): the evaluator
/// recurses once per cell of a dependency chain (A1=A2+1, A2=A3+1, ...)
/// and once per AST node, so a 20,000-cell chain overflowed the stack
/// and aborted the process. The counter increments once per `eval`
/// frame; a chain hop costs ~2 counts. The cap was first set to 4,096
/// (~2,000 cells, ~730 B/hop measured on the release build, ~1.5 MB),
/// but the debug build's unoptimized frames cost several KB per hop
/// and the 20,000-cell unit test overflowed even its 8 MB thread — so
/// the cap is 2,048 (~1,000 cells, ~4 MB worst case in debug, ~1 MB
/// in release), which fits the CLI's 8 MB main thread in both builds
/// with margin. Past the cap a cell is reported as unsupported, never
/// as a wrong value or a crash. (The unit test for a 20,000-cell chain
/// runs in a thread with an 8 MB stack, matching the CLI's main
/// thread — the test harness's default 2 MB thread is not the
/// deployment condition.)
pub const MAX_EVAL_DEPTH: usize = 2048;

/// Maximum length of one evaluated text value (audit finding H4): a
/// chain of `&` / CONCAT doubles a string at every step, so 100 KB of
/// source text became ~2 GB of RSS in 12 doublings. Any concatenation
/// (or evaluated result) past this cap is reported as unsupported.
pub const MAX_EVAL_TEXT: usize = 1 * 1024 * 1024;

/// Maximum characters of one value shown in a human report / JSON
/// display string (audit finding H4, report bloat): a single cached
/// text cell can be ~100 MB, and embedding it whole would blow up the
/// report. Values longer than this are truncated with a marker.
pub const MAX_DISPLAY_CHARS: usize = 1000;

/// Truncate a display string to [`MAX_DISPLAY_CHARS`] characters
/// (presentation only — evaluation and diff comparison use the full
/// value). Multi-byte characters are never split.
pub fn truncate_display(s: &str) -> String {
    if s.len() <= MAX_DISPLAY_CHARS {
        return s.to_string();
    }
    let truncated: String = s.chars().take(MAX_DISPLAY_CHARS).collect();
    format!("{truncated}… (truncated)")
}

/// Maximum shared strings in one workbook (memory guard: a 100 MB
/// sharedStrings part could otherwise hold ~6M tiny strings, ~300 MB RSS).
pub const MAX_SHARED_STRINGS: usize = 1_000_000;

/// Convert a 1-based column number to Excel letters: 1 -> A, 27 -> AA.
pub fn col_to_letters(mut col: u32) -> String {
    let mut out = String::new();
    while col > 0 {
        let rem = (col - 1) % 26;
        out.push((b'A' + rem as u8) as char);
        col = (col - 1) / 26;
    }
    out.chars().rev().collect()
}

/// Convert Excel letters to a 1-based column number: A -> 1, AA -> 27.
/// Returns None on empty input, >3 letters, or non-letters.
pub fn letters_to_col(s: &str) -> Option<u32> {
    if s.is_empty() || s.len() > 3 {
        return None;
    }
    let mut col: u32 = 0;
    for b in s.bytes() {
        if !b.is_ascii_alphabetic() {
            return None;
        }
        col = col
            .checked_mul(26)?
            .checked_add((b.to_ascii_uppercase() - b'A') as u32 + 1)?;
    }
    if col == 0 || col > 16384 {
        return None;
    }
    Some(col)
}

/// Format a (row, col) pair as an A1 reference, e.g. (2, 3) -> "C2".
pub fn a1_ref(row: u32, col: u32) -> String {
    format!("{}{}", col_to_letters(col), row)
}

/// Parse an A1 reference like "C2" or "$C$2" into (row, col), 1-based.
/// Returns None if the text is not a plain cell reference.
pub fn parse_a1(s: &str) -> Option<(u32, u32)> {
    let s = s.trim();
    let s = s.strip_prefix('$').unwrap_or(s);
    let split = s.find(|c: char| c.is_ascii_digit())?;
    let (letters, digits) = s.split_at(split);
    let letters = letters.strip_suffix('$').unwrap_or(letters);
    let col = letters_to_col(letters)?;
    let row: u32 = digits.parse().ok()?;
    if row == 0 || row > 1_048_576 {
        return None;
    }
    Some((row, col))
}

/// Token estimate used by every benchmark in this repo: `tokens ≈ chars / 4`
/// (standard approximation, stated in the output — same method as deckit).
pub fn estimate_tokens(chars: usize) -> usize {
    chars.div_ceil(4)
}

/// Peak RSS of this process in KiB (VmHWM from /proc/self/status, Linux).
pub fn peak_rss_kb() -> u64 {
    let Ok(status) = std::fs::read_to_string("/proc/self/status") else {
        return 0;
    };
    for line in status.lines() {
        if let Some(rest) = line.strip_prefix("VmHWM:") {
            let num: String = rest.chars().filter(|c| c.is_ascii_digit()).collect();
            return num.parse().unwrap_or(0);
        }
    }
    0
}

/// Refuse to write `output` when it is a symlink or when it resolves to the
/// same file as `input` (guards against clobbering the workbook being
/// audited). Returns Ok(()) when the path is safe to create/truncate.
/// Refuse an output path that is a symlink, or that is (or is a hard
/// link to) any of the input files. Takes ALL inputs: `diff` has two,
/// and passing only the first let `--output <second input>` silently
/// clobber the second workbook (audit finding H5).
pub fn check_output_path(output: &Path, inputs: &[&Path]) -> Result<(), String> {
    if let Ok(meta) = std::fs::symlink_metadata(output) {
        if meta.file_type().is_symlink() {
            return Err(format!(
                "refusing to write {}: output path is a symlink",
                output.display()
            ));
        }
    }
    for input in inputs {
        if let (Ok(out_c), Ok(in_c)) = (std::fs::canonicalize(output), std::fs::canonicalize(input))
        {
            if out_c == in_c {
                return Err(format!(
                    "refusing to write {}: output path is the input file",
                    output.display()
                ));
            }
        }
        // Also refuse when the output is an existing hard link / same inode
        // on Unix: compare (dev, ino) when both files exist.
        #[cfg(unix)]
        {
            use std::os::unix::fs::MetadataExt;
            if let (Ok(out_m), Ok(in_m)) = (std::fs::metadata(output), std::fs::metadata(input)) {
                if out_m.dev() == in_m.dev() && out_m.ino() == in_m.ino() {
                    return Err(format!(
                        "refusing to write {}: output path is the input file",
                        output.display()
                    ));
                }
            }
        }
    }
    Ok(())
}

/// Open the parent directory of `path` without following symlinks
/// at ANY level (audit finding F3, same class as visdiff H2): a single
/// O_NOFOLLOW open() guards only the final component — a symlinked
/// parent directory was followed and the victim file truncated.
/// Walks the parent component by component with openat
/// (O_DIRECTORY|O_NOFOLLOW); ".." resolves against the already-opened
/// directory, so it cannot escape through a symlink either. Returns
/// the directory fd.
#[cfg(unix)]
fn open_parent_nofollow(path: &Path) -> Result<std::os::unix::io::RawFd, String> {
    // Start at / for absolute paths, at . for relative ones.
    let start = if path.is_absolute() { "/" } else { "." };
    let start_c = std::ffi::CString::new(start).unwrap();
    let mut fd = unsafe {
        libc::open(
            start_c.as_ptr(),
            libc::O_RDONLY | libc::O_DIRECTORY | libc::O_NOFOLLOW | libc::O_CLOEXEC,
        )
    };
    if fd < 0 {
        return Err(format!(
            "cannot open parent directory of {}: {}",
            esc(&path.display().to_string()),
            std::io::Error::last_os_error()
        ));
    }
    let parent = path.parent().unwrap_or_else(|| std::path::Path::new(""));
    // The path walked so far (for the error message only): the
    // components before the failing one are real directories, so a
    // symlink_metadata on it names the component that failed.
    let mut walked: std::path::PathBuf = if path.is_absolute() {
        std::path::PathBuf::from("/")
    } else {
        std::path::PathBuf::from(".")
    };
    for comp in parent.components() {
        let bytes: &[u8] = match comp {
            std::path::Component::RootDir | std::path::Component::CurDir => continue,
            std::path::Component::ParentDir => {
                walked.push("..");
                b".."
            }
            std::path::Component::Normal(n) => {
                walked.push(n);
                n.as_encoded_bytes()
            }
            std::path::Component::Prefix(_) => {
                unsafe { libc::close(fd) };
                return Err(format!(
                    "unsupported path prefix: {}",
                    esc(&path.display().to_string())
                ));
            }
        };
        let cstr = match std::ffi::CString::new(bytes) {
            Ok(c) => c,
            Err(_) => {
                unsafe { libc::close(fd) };
                return Err(format!(
                    "path contains NUL: {}",
                    esc(&path.display().to_string())
                ));
            }
        };
        let next = unsafe {
            libc::openat(
                fd,
                cstr.as_ptr(),
                libc::O_RDONLY | libc::O_DIRECTORY | libc::O_NOFOLLOW | libc::O_CLOEXEC,
            )
        };
        unsafe { libc::close(fd) };
        if next < 0 {
            let err = std::io::Error::last_os_error();
            // The refusal already happened; this check only makes the
            // message accurate. On this kernel, O_NOFOLLOW|O_DIRECTORY
            // on a symlink-to-directory returns ENOTDIR, not ELOOP,
            // so the errno alone cannot tell a symlink from a regular
            // file in the parent path.
            let is_symlink = std::fs::symlink_metadata(&walked)
                .map(|m| m.file_type().is_symlink())
                .unwrap_or(false);
            if err.raw_os_error() == Some(libc::ELOOP) || is_symlink {
                return Err(format!(
                    "parent directory is a symlink — refusing to follow it: {}",
                    esc(&path.display().to_string())
                ));
            }
            return Err(format!(
                "cannot open parent directory of {}: {err}",
                esc(&path.display().to_string())
            ));
        }
        fd = next;
    }
    Ok(fd)
}

/// Open `path` for writing, refusing to follow symlinks at any level
/// (audit finding F3). Refuses FIFOs/devices; creates the file with
/// `create` semantics.
pub fn open_output_file(path: &Path) -> Result<File, String> {
    open_output_file_inner(path)
}

#[cfg(unix)]
fn open_output_file_inner(path: &Path) -> Result<File, String> {
    use std::os::unix::io::FromRawFd;
    let file_name = path.file_name().ok_or_else(|| {
        format!(
            "output path has no file name: {}",
            esc(&path.display().to_string())
        )
    })?;
    // Open the parent without following symlinks (audit F3), then
    // openat() the leaf with O_NOFOLLOW. The old single open()
    // guarded only the leaf; a symlinked parent directory was
    // followed and the victim truncated.
    let dir_fd = open_parent_nofollow(path)?;
    let leaf = std::ffi::CString::new(file_name.as_encoded_bytes())
        .map_err(|_| format!("path contains NUL: {}", esc(&path.display().to_string())))?;
    // O_NOFOLLOW: a symlinked output path is refused (ELOOP) instead of
    // silently truncating the symlink's target. Without it, an attacker
    // who plants a symlink at a predictable output path (shared /tmp,
    // scripted pipelines) gets an arbitrary regular-file truncation as
    // the invoking user.
    //
    // NO O_TRUNC here: the file is truncated only after the hardlink
    // check below. With O_TRUNC, opening a hardlinked output would
    // already have destroyed the shared inode's contents before any
    // check could run.
    let fd = unsafe {
        libc::openat(
            dir_fd,
            leaf.as_ptr(),
            libc::O_WRONLY | libc::O_CREAT | libc::O_NONBLOCK | libc::O_CLOEXEC | libc::O_NOFOLLOW,
            0o666,
        )
    };
    unsafe { libc::close(dir_fd) };
    if fd < 0 {
        let err = std::io::Error::last_os_error();
        if err.raw_os_error() == Some(libc::ELOOP) {
            return Err(format!(
                "output path is a symlink — refusing to follow it: {}",
                esc(&path.display().to_string())
            ));
        }
        return Err(format!(
            "cannot open {}: {err}",
            esc(&path.display().to_string())
        ));
    }
    // SAFETY: fd is a valid, freshly opened file descriptor we own.
    let file = unsafe { File::from_raw_fd(fd) };
    let md = file
        .metadata()
        .map_err(|e| format!("cannot stat {}: {e}", esc(&path.display().to_string())))?;
    if !md.is_file() {
        return Err(format!(
            "not a regular file: {}",
            esc(&path.display().to_string())
        ));
    }
    // Hardlink guard: O_NOFOLLOW stops symlinks but a hardlink shares
    // the victim's inode, so O_TRUNC would destroy the victim file's
    // contents. Refuse any output with more than one link, BEFORE
    // truncating. (Residual race: a link created between this check and
    // the truncate below — the window is the few instructions between
    // them; accepted, same as the siblings' TOCTOU notes.)
    {
        use std::os::unix::fs::MetadataExt;
        if md.nlink() > 1 {
            return Err(format!(
                "output path has {} hard links — refusing to truncate it: {}",
                md.nlink(),
                esc(&path.display().to_string())
            ));
        }
    }
    // Now it is safe to truncate: a fresh file, or a regular file
    // owned by this path alone.
    file.set_len(0)
        .map_err(|e| format!("cannot truncate {}: {e}", esc(&path.display().to_string())))?;
    let flags = unsafe { libc::fcntl(fd, libc::F_GETFL) };
    if flags >= 0 {
        unsafe {
            libc::fcntl(fd, libc::F_SETFL, flags & !libc::O_NONBLOCK);
        }
    }
    Ok(file)
}

#[cfg(not(unix))]
fn open_output_file_inner(path: &Path) -> Result<File, String> {
    // Refuse symlinks (same rule as the Unix O_NOFOLLOW branch).
    if let Ok(md) = std::fs::symlink_metadata(path) {
        if md.file_type().is_symlink() {
            return Err(format!(
                "output path is a symlink — refusing to follow it: {}",
                esc(&path.display().to_string())
            ));
        }
        if !md.is_file() {
            return Err(format!(
                "not a regular file: {}",
                esc(&path.display().to_string())
            ));
        }
    }
    File::create(path).map_err(|e| format!("cannot open {}: {e}", esc(&path.display().to_string())))
}

/// Open a regular file for reading, refusing symlinks on Unix (the same
/// O_NOFOLLOW doctrine as dxfplan's `open_regular_file`). On non-Unix the
/// symlink check is best-effort via `symlink_metadata`.
pub fn open_regular_file(path: &Path) -> Result<File, String> {
    #[cfg(unix)]
    {
        use std::os::unix::fs::OpenOptionsExt;
        std::fs::OpenOptions::new()
            .read(true)
            .custom_flags(libc::O_NOFOLLOW)
            .open(path)
            .map_err(|e| format!("cannot open {}: {e}", path.display()))
    }
    #[cfg(not(unix))]
    {
        if let Ok(meta) = std::fs::symlink_metadata(path) {
            if meta.file_type().is_symlink() {
                return Err(format!(
                    "refusing to open {}: path is a symlink",
                    path.display()
                ));
            }
        }
        File::open(path).map_err(|e| format!("cannot open {}: {e}", path.display()))
    }
}

/// Escape control characters (including ANSI escapes and bidi controls) out
/// of a string meant for human-readable terminal output, so a hostile cell
/// value cannot inject terminal sequences. JSON output is unaffected
/// (serde_json escapes there).
pub fn esc(s: &str) -> String {
    let mut out = String::with_capacity(s.len());
    for c in s.chars() {
        if c.is_control()
            || ('\u{202A}'..='\u{202E}').contains(&c)
            || c == '\u{2066}'
            || c == '\u{2067}'
            || c == '\u{2068}'
            || c == '\u{2069}'
            || c == '\u{200E}'
            || c == '\u{200F}'
        {
            out.push_str(&format!("\\u{{{:x}}}", c as u32));
        } else {
            out.push(c);
        }
    }
    out
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn col_letters_roundtrip() {
        assert_eq!(col_to_letters(1), "A");
        assert_eq!(col_to_letters(26), "Z");
        assert_eq!(col_to_letters(27), "AA");
        assert_eq!(col_to_letters(16384), "XFD");
        assert_eq!(letters_to_col("A"), Some(1));
        assert_eq!(letters_to_col("XFD"), Some(16384));
        assert_eq!(letters_to_col("XFE"), None);
        assert_eq!(letters_to_col(""), None);
        assert_eq!(parse_a1("C2"), Some((2, 3)));
        assert_eq!(parse_a1("$C$2"), Some((2, 3)));
        assert_eq!(parse_a1("A0"), None);
        assert_eq!(parse_a1("A1048577"), None);
        assert_eq!(a1_ref(2, 3), "C2");
    }

    #[test]
    fn esc_strips_ansi_and_bidi() {
        let s = esc("a\x1b[31mb\u{202E}c");
        assert!(!s.contains('\x1b'));
        assert!(!s.contains('\u{202E}'));
        assert!(s.contains("\\u{1b}"));
    }
}
