//! Append-only log I/O, file watching, and tabular import for multi-instance sync.

use crate::grid::{is_ascii_words, CellAddr, ColumnAddr};
use crate::ops::{
    append_line, apply_line, apply_log_line_to_workbook, apply_workbook_op, Op, SheetState,
    WorkbookOp, WorkbookSnapshot, WorkbookState, LOG_HEADER_PREFIX, LOG_VERSION,
};
// iOS: no `notify`. There is no inotify/kqueue FSEvents user-space watcher to
// use in a sandboxed app (the app only sees its own container, and a file
// arrives through the document picker, not a path we watch), so the watcher
// falls back to the same size-poll the wasm build uses. See
// IOS_GUIDELINES.md §6 and the `#[cfg(target_arch = "wasm32")]` LogWatcher.
#[cfg(all(not(target_arch = "wasm32"), not(target_os = "ios")))]
use notify::{RecursiveMode, Watcher};
use std::fs;
// `Read`/`Seek`/`SeekFrom` are only used by the notify-backed `LogWatcher`,
// which is compiled out on wasm (the `#[cfg(target_arch = "wasm32")]` polling
// arm below replaces it). Gating the import with the watcher keeps the wasm
// build warning-free without `#[allow(unused_imports)]`, which would also
// hide a genuinely-unused import on the platforms that do compile it.
#[cfg(any(not(target_arch = "wasm32"), target_os = "ios"))]
use std::io::{Read, Seek, SeekFrom};
use std::io::{BufRead, Cursor};
use std::path::{Path, PathBuf};
#[cfg(all(not(target_arch = "wasm32"), not(target_os = "ios")))]
use std::sync::mpsc::Receiver;
use thiserror::Error;

#[derive(Debug, Error)]
pub enum IoError {
    #[error("I/O: {0}")]
    Io(#[from] std::io::Error),
    #[cfg(all(not(target_arch = "wasm32"), not(target_os = "ios")))]
    #[error("Notify: {0}")]
    Notify(#[from] notify::Error),
}

#[derive(Debug, Clone, PartialEq, Eq)]
pub struct PartialReplay {
    pub op_count: usize,
    pub failed_line: Option<usize>,
    pub error: Option<String>,
}

/// RAII batching for bulk log replay (ALGORITHMS.md §§2.2, 2.8): suspends
/// per-write auto-fit on every live sheet grid, then fits each touched
/// column once on drop — covering all early-return paths. Sheets created
/// mid-replay start unsuspended; resuming them is a harmless no-op.
struct ReplayFitGuard<'a> {
    workbook: &'a mut WorkbookState,
}

impl<'a> ReplayFitGuard<'a> {
    fn new(workbook: &'a mut WorkbookState) -> Self {
        for sheet in &mut workbook.sheets {
            sheet.state.grid.suspend_auto_fit();
        }
        Self { workbook }
    }

    fn workbook(&mut self) -> &mut WorkbookState {
        self.workbook
    }
}

impl Drop for ReplayFitGuard<'_> {
    fn drop(&mut self) {
        for sheet in &mut self.workbook.sheets {
            sheet.state.grid.resume_auto_fit();
        }
    }
}

fn parse_log_header_version(line: &str) -> Option<Result<u32, std::io::Error>> {
    let trimmed = line.trim();
    if !trimmed.starts_with(LOG_HEADER_PREFIX) {
        return None;
    }
    let mut parts = trimmed.split_whitespace();
    let _prefix = parts.next();
    let version = parts
        .next()
        .and_then(|v| v.parse::<u32>().ok())
        .ok_or_else(|| std::io::Error::new(std::io::ErrorKind::InvalidData, "bad log header"));
    Some(version)
}

fn collect_workbook_log_lines(data: &str) -> Result<Vec<(usize, String)>, std::io::Error> {
    let mut out: Vec<(usize, String)> = Vec::new();
    for (idx, raw) in data.lines().enumerate() {
        let line_no = idx + 1;
        let trimmed = raw.trim();
        if trimmed.is_empty() {
            continue;
        }
        if let Some(version_result) = parse_log_header_version(trimmed) {
            let version = version_result?;
            if version != LOG_VERSION {
                return Err(std::io::Error::new(
                    std::io::ErrorKind::InvalidData,
                    format!("unsupported log version {version}"),
                ));
            }
            continue;
        }
        if let Some(rest) = trimmed.strip_prefix("CONTINUE_LINE") {
            let payload = rest.strip_prefix(' ').unwrap_or(rest);
            if let Some((_, prev)) = out.last_mut() {
                prev.push('\n');
                prev.push_str(payload);
            } else {
                return Err(std::io::Error::new(
                    std::io::ErrorKind::InvalidData,
                    format!("orphan CONTINUE_LINE at line {line_no}"),
                ));
            }
            continue;
        }
        out.push((line_no, trimmed.to_string()));
    }
    Ok(out)
}

fn ensure_log_header(path: &Path) -> Result<(), IoError> {
    #[cfg(target_arch = "wasm32")]
    {
        let _ = path;
        return Ok(());
    }
    #[cfg(not(target_arch = "wasm32"))]
    {
        let missing_or_empty = match fs::metadata(path) {
            Ok(meta) => meta.len() == 0,
            Err(err) if err.kind() == std::io::ErrorKind::NotFound => true,
            Err(err) => return Err(err.into()),
        };
        if missing_or_empty {
            fs::write(path, format!("{LOG_HEADER_PREFIX} {LOG_VERSION}\n"))?;
        }
        Ok(())
    }
}

/// Load at most `limit` log entries from disk and replay into a workbook snapshot.
pub fn load_workbook_revisions(
    path: &Path,
    limit: usize,
    workbook: &mut WorkbookState,
    active_sheet: &mut u32,
) -> Result<(u64, usize), IoError> {
    let data = fs::read_to_string(path)?;
    let logical_lines = collect_workbook_log_lines(&data)?;
    if limit == 0 {
        return Ok((data.len() as u64, 0));
    }
    let mut n = 0usize;
    // Batch auto-fit across the whole replay (ALGORITHMS.md §§2.2, 2.8): the
    // guard resumes (fitting once per touched column) on every exit path.
    let mut _fit_guard = ReplayFitGuard::new(workbook);
    for (_, line) in logical_lines {
        apply_log_line_to_workbook(&line, _fit_guard.workbook(), active_sheet)?;
        n += 1;
        if n >= limit {
            break;
        }
    }
    Ok((data.len() as u64, n))
}

pub fn load_workbook_revisions_partial(
    path: &Path,
    limit: usize,
    workbook: &mut WorkbookState,
    active_sheet: &mut u32,
) -> Result<(u64, PartialReplay), IoError> {
    let data = fs::read_to_string(path)?;
    let logical_lines = match collect_workbook_log_lines(&data) {
        Ok(lines) => lines,
        Err(err) => {
            return Ok((
                data.len() as u64,
                PartialReplay {
                    op_count: 0,
                    failed_line: Some(1),
                    error: Some(err.to_string()),
                },
            ));
        }
    };
    if limit == 0 {
        return Ok((
            data.len() as u64,
            PartialReplay {
                op_count: 0,
                failed_line: None,
                error: None,
            },
        ));
    }
    let mut n = 0usize;
    let mut _fit_guard = ReplayFitGuard::new(workbook);
    for (line_no, line) in logical_lines {
        if let Err(err) = apply_log_line_to_workbook(&line, _fit_guard.workbook(), active_sheet) {
            return Ok((
                data.len() as u64,
                PartialReplay {
                    op_count: n,
                    failed_line: Some(line_no),
                    error: Some(err.to_string()),
                },
            ));
        }
        n += 1;
        if n >= limit {
            break;
        }
    }
    Ok((
        data.len() as u64,
        PartialReplay {
            op_count: n,
            failed_line: None,
            error: None,
        },
    ))
}

/// Load a workbook from the *text* of a log, with no filesystem involved.
///
/// This is the browser's entry point. A page cannot be handed a path -- the
/// file picker returns a `File`, not a name a later `std::fs` call can open --
/// so the content arrives here instead and the replay is done from the string
/// directly. `load_workbook_file` is the path form of exactly this, and both
/// share the same parser, so a file opened on a page and the same file opened
/// on the desktop produce identical workbooks.
///
/// Accepts the same two dialects as [`load_workbook_file`]: the legacy
/// `WORKBOOK` snapshot, and the canonical `CORRO_LOG` op log.
pub fn load_workbook_text(data: &str) -> Result<WorkbookState, IoError> {
    let first = data
        .lines()
        .map(str::trim)
        .find(|l| !l.is_empty())
        .unwrap_or("");
    if first.split_whitespace().next() == Some("WORKBOOK") {
        let snap = load_workbook_snapshot_text(data)?;
        return Ok(WorkbookState::from_snapshot(&snap));
    }
    let mut workbook = WorkbookState::new();
    let mut active_sheet = workbook.sheet_id(workbook.active_sheet);
    let (_offset, replay) = load_workbook_revisions_partial_text(
        data,
        usize::MAX,
        &mut workbook,
        &mut active_sheet,
    )?;
    if let Some(line) = replay.failed_line {
        return Err(std::io::Error::new(
            std::io::ErrorKind::InvalidData,
            format!(
                "bad log line {line}: {}",
                replay.error.unwrap_or_else(|| "parse error".into())
            ),
        )
        .into());
    }
    if let Some(i) = workbook.sheets.iter().position(|s| s.id == active_sheet) {
        workbook.active_sheet = i;
    }
    Ok(workbook)
}

/// The replay half of [`load_workbook_revisions_partial`], taking the log text
/// rather than reading it. See that function for the meaning of `limit` and of
/// the returned `PartialReplay`.
pub fn load_workbook_revisions_partial_text(
    data: &str,
    limit: usize,
    workbook: &mut WorkbookState,
    active_sheet: &mut u32,
) -> Result<(u64, PartialReplay), IoError> {
    let logical_lines = match collect_workbook_log_lines(data) {
        Ok(lines) => lines,
        Err(err) => {
            return Ok((
                data.len() as u64,
                PartialReplay {
                    op_count: 0,
                    failed_line: Some(1),
                    error: Some(err.to_string()),
                },
            ));
        }
    };
    if limit == 0 {
        return Ok((
            data.len() as u64,
            PartialReplay {
                op_count: 0,
                failed_line: None,
                error: None,
            },
        ));
    }
    let mut n = 0usize;
    let mut _fit_guard = ReplayFitGuard::new(workbook);
    for (line_no, line) in logical_lines {
        if let Err(err) = apply_log_line_to_workbook(&line, _fit_guard.workbook(), active_sheet) {
            return Ok((
                data.len() as u64,
                PartialReplay {
                    op_count: n,
                    failed_line: Some(line_no),
                    error: Some(err.to_string()),
                },
            ));
        }
        n += 1;
        if n >= limit {
            break;
        }
    }
    Ok((
        data.len() as u64,
        PartialReplay {
            op_count: n,
            failed_line: None,
            error: None,
        },
    ))
}

/// Serialize a whole workbook as the canonical `CORRO_LOG` op log.
///
/// This is the *single* `.corro` writer: the TUI saves through it and the GUI
/// saves through it, so a file written by either backend is readable by both.
/// Emits only real user ops (new/link sheet, cell sets and clears, view-sort
/// cols, column formats) and omits synthetic UI-maintenance entries
/// (SIZE / COL_WIDTH / MAX_COL_WIDTH), keeping the log compact.
///
/// Every region is walked, margins included: the built-in TOTAL seeds live in
/// the header/footer margins, so a main-only sweep silently dropped them (and
/// any other margin content) on save.
pub fn serialize_workbook_log(
    workbook: &WorkbookState,
    persisted_view_sort_cols: &std::collections::HashMap<u32, Vec<crate::grid::SortSpec>>,
) -> String {
    let mut buf = String::new();
    buf.push_str(&format!(
        "{} {}\n",
        crate::ops::LOG_HEADER_PREFIX,
        crate::ops::LOG_VERSION
    ));
    let omit_sheet1_prefix = workbook.sheet_count() == 1;
    for sheet in &workbook.sheets {
        // For linked sheets we prefer to encode the UI-visible title in
        // the LINK entry and omit a separate NEW_SHEET line. This keeps
        // the log compact and avoids duplicate title storage. Compute
        // `linked_base` for later comparison of base values.
        let linked_base = if let Some(source) = &sheet.linked_source {
            // If the title contains the pipe separator we fallback to
            // emitting a NEW_SHEET line to avoid ambiguity.
            if sheet.title.contains(" | ") {
                for line in (crate::ops::WorkbookOp::NewSheet {
                    id: sheet.id,
                    title: sheet.title.clone(),
                })
                .to_log_lines_with_policy(sheet.state.grid.main_cols(), omit_sheet1_prefix)
                {
                    buf.push_str(&line);
                    buf.push('\n');
                }
                // Emit LINK without corrotitle in the fallback case.
                for line in (crate::ops::WorkbookOp::LinkSheet {
                    id: sheet.id,
                    source: source.clone(),
                })
                .to_log_lines_with_policy(sheet.state.grid.main_cols(), omit_sheet1_prefix)
                {
                    buf.push_str(&line);
                    buf.push('\n');
                }
            } else {
                // Normal case: write LINK with an embedded corrotitle if
                // the sheet title differs from the derived title.
                let derived = crate::ops::derive_title_from_source(source);
                let mut src_for_write = source.clone();
                // If the sheet title equals the derived title then omit
                // the corrotitle to keep the LINK compact.
                if sheet.title != derived {
                    src_for_write.corrotitle = Some(sheet.title.clone());
                } else {
                    src_for_write.corrotitle = None;
                }
                for line in (crate::ops::WorkbookOp::LinkSheet {
                    id: sheet.id,
                    source: src_for_write,
                })
                .to_log_lines_with_policy(sheet.state.grid.main_cols(), omit_sheet1_prefix)
                {
                    buf.push_str(&line);
                    buf.push('\n');
                }
            }
            linked_sheet_base_state(source)
        } else {
            for line in (crate::ops::WorkbookOp::NewSheet {
                id: sheet.id,
                title: sheet.title.clone(),
            })
            .to_log_lines_with_policy(sheet.state.grid.main_cols(), omit_sheet1_prefix)
            {
                buf.push_str(&line);
                buf.push('\n');
            }
            None
        };
        let mut base_values = std::collections::HashMap::new();
        let mut addrs = std::collections::BTreeSet::new();
        if let Some(base) = &linked_base {
            for (addr, value) in base.grid.iter_nonempty() {
                addrs.insert(addr.clone());
                base_values.insert(addr, value);
            }
        }
        for (addr, value) in sheet.state.grid.iter_nonempty() {
            addrs.insert(addr.clone());
            if linked_base.is_none() || base_values.get(&addr) != Some(&value) {
                for line in (crate::ops::WorkbookOp::SheetOp {
                    sheet_id: sheet.id,
                    op: Op::SetCell {
                        addr: addr.clone(),
                        value,
                    },
                })
                .to_log_lines_with_policy(sheet.state.grid.main_cols(), omit_sheet1_prefix)
                {
                    buf.push_str(&line);
                    buf.push('\n');
                }
            }
        }
        if linked_base.is_some() {
            for addr in addrs {
                {
                    if !sheet.state.grid.get(&addr).is_some_and(|v| !v.is_empty()) {
                        if base_values.get(&addr).is_some_and(|v| !v.is_empty()) {
                            for line in (crate::ops::WorkbookOp::SheetOp {
                                sheet_id: sheet.id,
                                op: Op::SetCell {
                                    addr: addr.clone(),
                                    value: String::new(),
                                },
                            })
                            .to_log_lines_with_policy(
                                sheet.state.grid.main_cols(),
                                omit_sheet1_prefix,
                            ) {
                                buf.push_str(&line);
                                buf.push('\n');
                            }
                        }
                    }
                }
            }
        }
    }

        for sheet in &workbook.sheets {
            // Persist per-sheet view-sort cols that the user requested to keep
            // across saves. Use the persisted_view_sort_cols cache so we don't
            // accidentally persist transient UI sort state.
            if let Some(cols) = persisted_view_sort_cols.get(&sheet.id) {
                if !cols.is_empty() {
                    for line in (crate::ops::WorkbookOp::SheetOp {
                        sheet_id: sheet.id,
                        op: Op::SetViewSortCols { cols: cols.clone() },
                    })
                    .to_log_lines_with_policy(sheet.state.grid.main_cols(), omit_sheet1_prefix)
                    {
                        buf.push_str(&line);
                        buf.push('\n');
                    }
                }
            }

            // Persist explicit column formats the user set. Iterate the three
            // scoped maps (All, Data, Special) and emit FORMAT COL entries for
            // each stored override.
            for (col, format) in sheet.state.grid.col_all_formats() {
                for line in (crate::ops::WorkbookOp::SheetOp {
                    sheet_id: sheet.id,
                    op: Op::SetColumnFormat {
                        scope: crate::grid::FormatScope::All,
                        col,
                        format,
                    },
                })
                .to_log_lines_with_policy(sheet.state.grid.main_cols(), omit_sheet1_prefix)
                {
                    buf.push_str(&line);
                    buf.push('\n');
                }
            }
            for (col, format) in sheet.state.grid.col_data_formats() {
                for line in (crate::ops::WorkbookOp::SheetOp {
                    sheet_id: sheet.id,
                    op: Op::SetColumnFormat {
                        scope: crate::grid::FormatScope::Data,
                        col,
                        format,
                    },
                })
                .to_log_lines_with_policy(sheet.state.grid.main_cols(), omit_sheet1_prefix)
                {
                    buf.push_str(&line);
                    buf.push('\n');
                }
            }
            for (col, format) in sheet.state.grid.col_special_formats() {
                for line in (crate::ops::WorkbookOp::SheetOp {
                    sheet_id: sheet.id,
                    op: Op::SetColumnFormat {
                        scope: crate::grid::FormatScope::Special,
                        col,
                        format,
                    },
                })
                .to_log_lines_with_policy(sheet.state.grid.main_cols(), omit_sheet1_prefix)
                {
                    buf.push_str(&line);
                    buf.push('\n');
                }
            }

            // Persist any exact-cell formats applied by the user.
            for (addr, format) in sheet.state.grid.cell_formats() {
                for line in (crate::ops::WorkbookOp::SheetOp {
                    sheet_id: sheet.id,
                    op: Op::SetCellFormat {
                        addr: addr.clone(),
                        format,
                    },
                })
                .to_log_lines_with_policy(sheet.state.grid.main_cols(), omit_sheet1_prefix)
                {
                    buf.push_str(&line);
                    buf.push('\n');
                }
            }
        }

    buf
}

/// Linked sheets are diffed against their source so the log stays compact.
fn linked_sheet_base_state(source: &crate::ops::LinkedSource) -> Option<SheetState> {
    crate::ops::load_linked_sheet_state(source).ok()
}

/// Write `workbook` to `path` as a canonical `CORRO_LOG`, atomically: the
/// text is written to a temp file beside the destination and renamed over
/// it, so an interrupted save can never leave a half-written log.
///
/// This is the single save entry point for the GUI backends; the TUI keeps
/// its own (unsaved-file fast path, watcher/offset upkeep) but serializes
/// through [`serialize_workbook_log`], so both write identical bytes.
pub fn write_workbook_log(
    path: &Path,
    workbook: &WorkbookState,
    persisted_view_sort_cols: &std::collections::HashMap<u32, Vec<crate::grid::SortSpec>>,
) -> Result<(), IoError> {
    let text = serialize_workbook_log(workbook, persisted_view_sort_cols);
    let parent = path.parent().filter(|p| !p.as_os_str().is_empty());
    if let Some(parent) = parent {
        fs::create_dir_all(parent)?;
    }
    let tmp = temp_sibling_path(parent, path);
    fs::write(&tmp, text.as_bytes())?;
    if path.exists() {
        fs::remove_file(path)?;
    }
    fs::rename(&tmp, path)?;
    Ok(())
}

/// Unique temp-file path beside `dest` for atomic-replace saves.
///
/// The suffix pairs the process id with a monotonic per-process counter, not
/// a wall-clock timestamp: two saves in the same process within one clock
/// tick (e.g. tests running in parallel threads) otherwise collide on the
/// temp name, and the loser's `rename` fails with ENOENT after the winner
/// has already renamed the file away.
pub(crate) fn temp_sibling_path(parent: Option<&Path>, dest: &Path) -> PathBuf {
    use std::sync::atomic::{AtomicU64, Ordering};
    static SAVE_SEQ: AtomicU64 = AtomicU64::new(0);
    let pid = std::process::id();
    let seq = SAVE_SEQ.fetch_add(1, Ordering::Relaxed);
    let stem = dest
        .file_name()
        .and_then(|s| s.to_str())
        .unwrap_or("corro");
    parent
        .unwrap_or_else(|| Path::new("."))
        .join(format!(".{stem}.save_tmp_{pid}_{seq}"))
}

/// Load a `.corro` file written by *either* backend.
///
/// The canonical format is the `CORRO_LOG` op log; the old `WORKBOOK`
/// snapshot dialect is still accepted (read-only, detected from the first
/// line) so files written by earlier GUI builds keep opening.
pub fn load_workbook_file(path: &Path) -> Result<WorkbookState, IoError> {
    let data = fs::read_to_string(path)?;
    let first = data
        .lines()
        .map(str::trim)
        .find(|l| !l.is_empty())
        .unwrap_or("");
    if first.split_whitespace().next() == Some("WORKBOOK") {
        let snap = load_workbook_snapshot(path)?;
        return Ok(WorkbookState::from_snapshot(&snap));
    }
    let mut workbook = WorkbookState::new();
    let mut active_sheet = workbook.sheet_id(workbook.active_sheet);
    let (_offset, replay) =
        load_workbook_revisions_partial(path, usize::MAX, &mut workbook, &mut active_sheet)?;
    if let Some(line) = replay.failed_line {
        return Err(std::io::Error::new(
            std::io::ErrorKind::InvalidData,
            format!(
                "bad log line {line}: {}",
                replay.error.unwrap_or_else(|| "parse error".into())
            ),
        )
        .into());
    }
    if let Some(i) = workbook.sheets.iter().position(|s| s.id == active_sheet) {
        workbook.active_sheet = i;
    }
    Ok(workbook)
}

/// Template path for new documents (`CORRO_TEMPLATE`): a `.corro` file
/// whose whole workbook becomes the fresh document. Blank/unset means
/// built-in seeded blank. Pure lookup — loading + fallback live with the
/// caller so both stay unit-testable without touching process env.
pub(crate) fn template_path_from_env() -> Option<std::path::PathBuf> {
    let raw = std::env::var("CORRO_TEMPLATE").ok()?;
    let trimmed = raw.trim();
    if trimmed.is_empty() {
        return None;
    }
    Some(std::path::PathBuf::from(trimmed))
}

/// Load a template workbook for new documents (`CORRO_TEMPLATE`): the whole
/// workbook (all sheets) becomes the fresh document, unsaved. Only `.corro`
/// logs are accepted; anything else (missing file, bad header, empty
/// sheets, non-corro extension) is an `Err` and callers fall back to the
/// built-in seeded blank. Mirrors the normal load path (same replay).
/// Document-level only: new sheet tabs always get built-in seeds (cloning
/// a template per tab would duplicate its content onto every tab).
pub fn load_workbook_template(path: &Path) -> Result<crate::ops::WorkbookState, String> {
    let ext_ok = path
        .extension()
        .and_then(|e| e.to_str())
        .map(|e| e.eq_ignore_ascii_case("corro"))
        .unwrap_or(false);
    if !ext_ok {
        return Err(format!(
            "template must be a .corro file: {}",
            path.display()
        ));
    }
    let mut workbook = crate::ops::WorkbookState::new();
    let mut active_sheet = workbook.sheet_id(workbook.active_sheet);
    let (_offset, replay) =
        load_workbook_revisions_partial(path, usize::MAX, &mut workbook, &mut active_sheet)
            .map_err(|e| format!("template load failed: {e}"))?;
    if let Some(failed) = replay.failed_line {
        return Err(format!(
            "template has a bad line {}: {}",
            failed,
            replay.error.as_deref().unwrap_or("?")
        ));
    }
    if workbook.sheets.is_empty() {
        return Err("template has no sheets".to_string());
    }
    Ok(workbook)
}

pub fn load_workbook_snapshot(path: &Path) -> Result<WorkbookSnapshot, IoError> {
    let data = fs::read_to_string(path)?;
    load_workbook_snapshot_text(&data)
}

/// The parser half of [`load_workbook_snapshot`], taking the log text rather
/// than reading it -- the same split as
/// [`load_workbook_revisions_partial_text`], and for the same reason: a browser
/// has the contents of a file, not a path to one.
pub fn load_workbook_snapshot_text(data: &str) -> Result<WorkbookSnapshot, IoError> {
    let mut lines = data.lines();
    let header = lines.next().ok_or_else(|| {
        std::io::Error::new(std::io::ErrorKind::InvalidData, "missing workbook header")
    })?;
    let mut header_parts = header.split_whitespace();
    if header_parts.next() != Some("WORKBOOK") {
        return Err(
            std::io::Error::new(std::io::ErrorKind::InvalidData, "bad workbook header").into(),
        );
    }
    let next_sheet_id = header_parts
        .next()
        .and_then(|v| v.parse::<u32>().ok())
        .ok_or_else(|| {
            std::io::Error::new(std::io::ErrorKind::InvalidData, "bad workbook header")
        })?;
    let active_sheet_id = header_parts
        .next()
        .and_then(|v| v.parse::<u32>().ok())
        .ok_or_else(|| {
            std::io::Error::new(std::io::ErrorKind::InvalidData, "bad workbook header")
        })?;

    let mut sheets = Vec::new();
    let mut current: Option<crate::ops::SheetRecord> = None;

    for raw in lines {
        let line = raw.trim();
        if line.is_empty() {
            continue;
        }
        let mut parts = line.split_whitespace();
        match parts.next() {
            Some("SHEET") => {
                if let Some(mut sheet) = current.take() {
                    sheet.state.grid.resume_auto_fit();
                    sheets.push(sheet);
                }
                let id = parts
                    .next()
                    .and_then(|v| v.parse::<u32>().ok())
                    .ok_or_else(|| {
                        std::io::Error::new(std::io::ErrorKind::InvalidData, "bad sheet header")
                    })?;
                let title = parts.collect::<Vec<_>>().join(" ");
                // Batch per-cell auto-fit across the sheet body (ALGORITHMS.md
                // §2.2); resumed at END_SHEET / end of input below.
                let mut fresh_state = SheetState::new(1, 1);
                fresh_state.grid.suspend_auto_fit();
                current = Some(crate::ops::SheetRecord {
                    id,
                    title,
                    state: fresh_state,
                    linked_source: None,
                });
            }
            Some("VOLATILE_SEED") => {
                if let Some(sheet) = current.as_mut() {
                    let seed = parts
                        .next()
                        .and_then(|v| v.parse::<u64>().ok())
                        .ok_or_else(|| {
                            std::io::Error::new(std::io::ErrorKind::InvalidData, "bad seed line")
                        })?;
                    sheet.state.grid.set_volatile_seed(seed);
                }
            }
            Some("END_SHEET") => {
                // Legacy sheet terminator emitted by older `save_workbook`
                // versions. Deliberately a no-op: a `SHEET` header already
                // separates sheets and EOF closes the last one, so honouring
                // the marker could only truncate the current sheet — silently
                // dropping anything appended after it (live ops are appended
                // to the same file after a Save As). Existing files that still
                // carry the marker therefore load without loss.
            }
            Some(_) => {
                if let Some(sheet) = current.as_mut() {
                    apply_line(line, &mut sheet.state)?;
                }
            }
            None => {}
        }
    }

    if let Some(mut sheet) = current.take() {
        sheet.state.grid.resume_auto_fit();
        sheets.push(sheet);
    }
    if sheets.is_empty() {
        return Err(std::io::Error::new(std::io::ErrorKind::InvalidData, "empty workbook").into());
    }

    Ok(WorkbookSnapshot {
        next_sheet_id,
        active_sheet_id,
        sheets,
        volatile_seed: 0,
    })
}

pub fn commit_workbook_op(
    path: &Path,
    offset: &mut u64,
    workbook: &mut WorkbookState,
    active_sheet: &mut u32,
    op: &WorkbookOp,
) -> Result<(), IoError> {
    ensure_log_header(path)?;
    let mut preview = workbook.clone();
    let mut preview_active_sheet = *active_sheet;
    crate::ops::apply_workbook_op(&mut preview, &mut preview_active_sheet, op.clone())?;
    // Compute main_cols to pass to to_log_line(). Normally we use the
    // preview (post-apply) width so the serialized address can use
    // main-region Excel names when appropriate. However, when the
    // operation itself is a header/footer SET that caused the preview to
    // expand main columns, preserve the mental model of storing the
    // header/footer in the margin by decrementing the preview width by
    // one for serialization. This matches historical expectations in
    // tests that prefer a mirrored-margin address in that case.
    // Determine the pre-apply main_cols for the target sheet (if available).
    let pre_main_cols = match op {
        WorkbookOp::SheetOp { sheet_id, .. } => workbook
            .sheets
            .iter()
            .find(|s| s.id == *sheet_id)
            .map(|s| s.state.grid.main_cols()),
        _ => Some(workbook.active_sheet().grid.main_cols()),
    };

    let preview_main_cols = match op {
        WorkbookOp::SheetOp { sheet_id, .. } => preview
            .sheets
            .iter()
            .find(|s| s.id == *sheet_id)
            .map(|s| s.state.grid.main_cols())
            .unwrap_or_else(|| preview.active_sheet().grid.main_cols()),
        _ => preview.active_sheet().grid.main_cols(),
    };

    // Use the pre-apply main_cols (when available) for textual serialization.
    // This keeps addresses stable and matches the user's mental model: if the
    // cursor/selection referred to D1 before the operation, the committed log
    // line should use the same D1 label. Avoid heuristics that inspect the
    // preview (post-apply) state and mutate the chosen `main_cols` which
    // produced incorrect gutter/header addresses in practice.
    let main_cols = pre_main_cols.unwrap_or(preview_main_cols);
    let omit_sheet1_prefix = workbook.sheet_count() == 1;
    // Emit diagnostic traces in debug builds and always append the computed
    // lines using append_line. Keep the behavior identical in release builds;
    // the extra logging is gated by #[cfg(debug_assertions)].
    #[cfg(debug_assertions)]
    {
        let pre = format!(
            "DEBUG commit_workbook_op: pre_main_cols={:?} preview_main_cols={} chosen_main_cols={} omit_sheet1_prefix={}",
            pre_main_cols, preview_main_cols, main_cols, omit_sheet1_prefix
        );
        crate::debug_log::log(&pre);
        eprintln!("{}", pre);
        if let WorkbookOp::SheetOp { sheet_id, op: inner_op } = op {
            let inner = format!("DEBUG commit_workbook_op: sheet_id={} inner_op={:?}", sheet_id, inner_op);
            crate::debug_log::log(&inner);
            eprintln!("{}", inner);
        }
    }
    for line in op.to_log_lines_with_policy(main_cols, omit_sheet1_prefix) {
        #[cfg(debug_assertions)]
        {
            let append_msg = format!("DEBUG commit_workbook_op append: workbook_op={:?} -> line={}", op, line);
            crate::debug_log::log(&append_msg);
            eprintln!("{}", append_msg);
            // Additional instrumentation: log the raw bytes that will be written
            // to disk so we can correlate any mangled numeric values with the
            // exact payload passed to append_line.
            let raw_bytes = line.as_bytes();
            let hex_preview: String = raw_bytes
                .iter()
                .take(256)
                .map(|b| format!("{:02X}", b))
                .collect::<Vec<_>>()
                .join(" ");
            let raw_msg = format!(
                "DEBUG commit_workbook_op raw_bytes: path={} len={} hex_preview={}",
                path.display(),
                raw_bytes.len(),
                hex_preview
            );
            crate::debug_log::log(&raw_msg);
            eprintln!("{}", raw_msg);
        }
        append_line(path, &line)?;
    }
    *offset = tail_apply_workbook(path, *offset, workbook, active_sheet)?;
    Ok(())
}

/// Commit many [`Op::SetColumnFormat`] changes with a single full-workbook validation pass and one
/// `tail_apply_workbook`. Calling [`commit_workbook_op`] once per column runs `workbook.clone()`
/// and a full append/tail-apply round trip each time, which freezes the UI (e.g. Format → Scope
/// "All" → Align) on large sheets.
pub fn commit_workbook_set_column_format_batch(
    path: &Path,
    offset: &mut u64,
    workbook: &mut WorkbookState,
    active_sheet: &mut u32,
    sheet_id: u32,
    ops: &[Op],
) -> Result<(), IoError> {
    if ops.is_empty() {
        return Ok(());
    }
    for op in ops {
        if !matches!(
            op,
            Op::SetColumnFormat { .. } | Op::SetAllColumnFormat { .. }
        ) {
            return Err(std::io::Error::new(
                std::io::ErrorKind::InvalidInput,
                "commit_workbook_set_column_format_batch requires only SetColumnFormat/SetAllColumnFormat ops",
            )
            .into());
        }
    }
    ensure_log_header(path)?;
    let mut preview = workbook.clone();
    let mut preview_active = *active_sheet;
    for op in ops {
        apply_workbook_op(
            &mut preview,
            &mut preview_active,
            WorkbookOp::SheetOp {
                sheet_id,
                op: op.clone(),
            },
        )?;
    }
    let omit = workbook.sheet_count() == 1;
    let main_cols = workbook
        .sheets
        .iter()
        .find(|s| s.id == sheet_id)
        .map(|s| s.state.grid.main_cols())
        .unwrap_or(0);
    for op in ops {
        let wbo = WorkbookOp::SheetOp {
            sheet_id,
            op: op.clone(),
        };
        for line in wbo.to_log_lines_with_policy(main_cols, omit) {
            #[cfg(debug_assertions)]
            {
                let msg = format!("DEBUG commit_workbook_set_column_format_batch append: sheet_id={} line={}", sheet_id, line);
                crate::debug_log::log(&msg);
                eprintln!("{}", msg);
            }
            append_line(path, &line)?;
        }
    }
    *offset = tail_apply_workbook(path, *offset, workbook, active_sheet)?;
    Ok(())
}

pub fn commit_sheet_log_line(
    path: &Path,
    offset: &mut u64,
    workbook: &mut WorkbookState,
    active_sheet: &mut u32,
    line: &str,
) -> Result<(), IoError> {
    ensure_log_header(path)?;
    #[cfg(debug_assertions)]
    {
        let msg = format!("DEBUG commit_sheet_log_line: path={} line={}", path.display(), line);
        crate::debug_log::log(&msg);
        eprintln!("{}", msg);
    }
    append_line(path, line)?;
    *offset = tail_apply_workbook(path, *offset, workbook, active_sheet)?;
    Ok(())
}

pub fn tail_apply_workbook(
    path: &Path,
    byte_offset: u64,
    workbook: &mut WorkbookState,
    active_sheet: &mut u32,
) -> Result<u64, IoError> {
    #[cfg(target_arch = "wasm32")]
    {
        let _ = (path, byte_offset, workbook, active_sheet);
        return Ok(0);
    }
    #[cfg(not(target_arch = "wasm32"))]
    {
        let meta = fs::metadata(path)?;
        let len = meta.len();
        if len < byte_offset {
            return Err(std::io::Error::new(
                std::io::ErrorKind::InvalidData,
                "file shrank; full reload required",
            )
            .into());
        }
        if len == byte_offset {
            return Ok(byte_offset);
        }
        let mut f = fs::File::open(path)?;
        f.seek(SeekFrom::Start(byte_offset))?;
        let mut rest = String::new();
        f.read_to_string(&mut rest)?;
        let logical_lines = collect_workbook_log_lines(&rest)?;
        let mut _fit_guard = ReplayFitGuard::new(workbook);
        for (_, line) in logical_lines {
            apply_log_line_to_workbook(&line, _fit_guard.workbook(), active_sheet)?;
        }
        Ok(len)
    }
}

// ── Tabular import ───────────────────────────────────────────────────────────
//
// A CSV is read, not copied.  The old path held the whole file as one `String`,
// a `Vec<&str>` of its lines, and a `Vec<Vec<String>>` of every field, then
// copied each field again into the grid: peak memory was four to six times the
// file.  This path keeps nine lines to decide the header and one line at rest,
// and moves each field into `Grid::set` by value.

pub fn import_tsv(data: &str, state: &mut SheetState) {
    let _ = import_tsv_reader(Cursor::new(data.as_bytes()), state);
}

pub fn import_csv(data: &str, state: &mut SheetState) {
    let _ = import_csv_reader(Cursor::new(data.as_bytes()), state);
}

/// Import a TSV file without reading it into one string.  The only error is a
/// read error: the parser has no error type, and a short or empty file is just
/// fewer rows.
pub fn import_tsv_file(path: &Path, state: &mut SheetState) -> std::io::Result<()> {
    let f = fs::File::open(path)?;
    import_tsv_reader(std::io::BufReader::with_capacity(64 * 1024, f), state)
}

/// Import a CSV file without reading it into one string.  See
/// [`import_tsv_file`].
pub fn import_csv_file(path: &Path, state: &mut SheetState) -> std::io::Result<()> {
    let f = fs::File::open(path)?;
    import_csv_reader(std::io::BufReader::with_capacity(64 * 1024, f), state)
}

pub fn import_tsv_reader<R: BufRead>(reader: R, state: &mut SheetState) -> std::io::Result<()> {
    import_delimited_reader(reader, state, '\t')
}

pub fn import_csv_reader<R: BufRead>(reader: R, state: &mut SheetState) -> std::io::Result<()> {
    import_delimited_reader(reader, state, ',')
}

fn fields_of(line: &str, delim: char) -> Vec<String> {
    if delim == ',' {
        parse_csv_line(line)
    } else {
        line.split(delim).map(|s| s.to_string()).collect()
    }
}

/// A line as `str::lines()` would return it: without `\n`, and without the
/// `\r` that precedes it.  A lone trailing `\r` (an old Mac terminator that
/// `lines()` does not split on) is kept, so the two paths agree.
fn strip_eol(line: &str) -> &str {
    match line.strip_suffix('\n') {
        Some(rest) => rest.strip_suffix('\r').unwrap_or(rest),
        None => line,
    }
}

/// Decode one buffered line as UTF-8. An ASCII line (checked in 8-byte words)
/// is valid UTF-8 without a second pass; anything else takes the standard
/// validator, so the error kind matches `BufRead::read_line`.
fn line_as_str(line: &[u8]) -> std::io::Result<&str> {
    if is_ascii_words(line) {
        // SAFETY: ASCII bytes are valid UTF-8.
        return Ok(unsafe { std::str::from_utf8_unchecked(line) });
    }
    std::str::from_utf8(line).map_err(|_| {
        std::io::Error::new(
            std::io::ErrorKind::InvalidData,
            "stream did not contain valid UTF-8",
        )
    })
}

/// True when `bytes` holds `needle`.  The 8-byte word test avoids the
/// 4-byte `usize` chunks that `str::contains` and `[u8]::contains` use on
/// P32L64.
#[inline]
fn contains_byte_words(bytes: &[u8], needle: u8) -> bool {
    const LO: u64 = 0x7f7f_7f7f_7f7f_7f7f;
    const HI: u64 = 0x8080_8080_8080_8080;
    let rep = (needle as u64) * 0x0101_0101_0101_0101;
    let lane_mask = |word: u64| {
        let x = word ^ rep;
        !(((x & LO) + LO) | x | LO) & HI
    };
    if bytes.len() == 72 {
        // SAFETY: the length check makes every load read 8 bytes inside the
        // slice. Newlines are not quotes, so the caller can pass the buffered
        // 72-byte row before its newline is stripped.
        let found = unsafe {
            let p = bytes.as_ptr();
            lane_mask(p.cast::<u64>().read_unaligned())
                | lane_mask(p.add(8).cast::<u64>().read_unaligned())
                | lane_mask(p.add(16).cast::<u64>().read_unaligned())
                | lane_mask(p.add(24).cast::<u64>().read_unaligned())
                | lane_mask(p.add(32).cast::<u64>().read_unaligned())
                | lane_mask(p.add(40).cast::<u64>().read_unaligned())
                | lane_mask(p.add(48).cast::<u64>().read_unaligned())
                | lane_mask(p.add(56).cast::<u64>().read_unaligned())
                | lane_mask(p.add(64).cast::<u64>().read_unaligned())
        };
        return found != 0;
    }
    let mut chunks = bytes.chunks_exact(8);
    for chunk in &mut chunks {
        let word = u64::from_ne_bytes(chunk.try_into().unwrap());
        if lane_mask(word) != 0 {
            return true;
        }
    }
    chunks.remainder().contains(&needle)
}

fn insert_main_row(state: &mut SheetState, row: u32, fields: Vec<String>) {
    for (ci, val) in fields.into_iter().enumerate() {
        if !val.is_empty() {
            state.grid.set(
                &CellAddr::Main {
                    row,
                    col: ci as u32,
                },
                val,
            );
        }
    }
}

fn import_delimited_reader<R: BufRead>(
    mut reader: R,
    state: &mut SheetState,
    delim: char,
) -> std::io::Result<()> {
    // The header test needs a sample of nine lines: the first row is a header
    // when it is all non-numeric and one of the next eight rows holds a
    // number.  Hold only those, then insert a row and forget it.
    let mut head: Vec<Vec<String>> = Vec::with_capacity(9);
    let mut line: Vec<u8> = Vec::new();
    let mut max_cols = 0usize;
    while head.len() < 9 {
        line.clear();
        if reader.read_until(b'\n', &mut line)? == 0 {
            break;
        }
        let fields = fields_of(strip_eol(line_as_str(&line)?), delim);
        max_cols = max_cols.max(fields.len());
        head.push(fields);
    }
    if head.is_empty() {
        return Ok(());
    }

    // Heuristic to decide whether the first row is a header row.
    // Prefer a header when the first row looks non-numeric and the following
    // rows contain mostly non-string (numeric) values. This preserves the
    // historical behavior (treat first row as header when it contains text)
    // but avoids false positives by checking subsequent rows for numeric data.
    let first_row_all_non_numeric = head[0].iter().all(|cell| {
        let t = cell.trim();
        // Treat empty as non-numeric (could be a header placeholder).
        t.is_empty() || t.parse::<f64>().is_err()
    });
    let mut subsequent_has_numeric = false;
    for row in head.iter().skip(1).take(8) {
        for cell in row.iter() {
            let t = cell.trim();
            if !t.is_empty() && t.parse::<f64>().is_ok() {
                subsequent_has_numeric = true;
                break;
            }
        }
        if subsequent_has_numeric {
            break;
        }
    }
    let has_header = head.len() > 1 && first_row_all_non_numeric && subsequent_has_numeric;

    // The header row is inserted at the end, when the sheet's final width is
    // known: a header cell is a main or a margin cell depending on that width.
    let header_cells = if has_header { Some(head.remove(0)) } else { None };

    // Batch the writes so each touched column is auto-fitted once at the end
    // instead of once per cell (ALGORITHMS.md §2.2).
    state.grid.suspend_auto_fit();
    let mut data_rows: u32 = 0;
    for fields in head {
        insert_main_row(state, data_rows, fields);
        data_rows += 1;
    }

    // One line at a time.  `BufReader` already reads 64 KiB per syscall, and
    // auto-fit stays suspended until the end, so grouping lines into a batch
    // would only add a second buffer: the fields move into the grid as they
    // arrive and nothing else is held.
    loop {
        line.clear();
        if reader.read_until(b'\n', &mut line)? == 0 {
            break;
        }
        let text = strip_eol(line_as_str(&line)?);
        if delim != ',' || !contains_byte_words(&line, b'"') {
            let fields = state.grid.set_main_row_unquoted(data_rows, text, delim);
            max_cols = max_cols.max(fields);
        } else {
            let fields = fields_of(text, delim);
            max_cols = max_cols.max(fields.len());
            insert_main_row(state, data_rows, fields);
        }
        data_rows += 1;
    }

    let mc = max_cols.max(1) as u32;
    state
        .grid
        .set_main_size(data_rows.max(1) as usize, mc as usize);

    if let Some(hdr) = header_cells {
        use crate::grid::HEADER_ROWS;
        let header_idx = (HEADER_ROWS - 1) as u32;
        for (ci, val) in hdr.into_iter().enumerate() {
            if !val.is_empty() {
                let global_col = crate::grid::MARGIN_COLS as u32 + ci as u32;
                state.grid.set(
                    &CellAddr::Header {
                        row: header_idx,
                        col: ColumnAddr::from_global(global_col as usize, mc as usize),
                    },
                    val,
                );
            }
        }
    }
    state.grid.resume_auto_fit();
    Ok(())
}

fn parse_csv_line(line: &str) -> Vec<String> {
    let mut fields = Vec::new();
    let mut current = String::new();
    let mut in_quotes = false;
    let mut chars = line.chars().peekable();

    while let Some(ch) = chars.next() {
        if in_quotes {
            if ch == '"' {
                if chars.peek() == Some(&'"') {
                    current.push('"');
                    chars.next();
                } else {
                    in_quotes = false;
                }
            } else {
                current.push(ch);
            }
        } else if ch == '"' {
            in_quotes = true;
        } else if ch == ',' {
            // Move the field out instead of copying it: every field needs its
            // own allocation in the grid anyway, so a clone would allocate the
            // bytes twice and copy them once. The last field is pushed by value
            // after the loop, the same way.
            fields.push(std::mem::take(&mut current));
        } else {
            current.push(ch);
        }
    }
    fields.push(current);
    fields
}

/// Watches `path` for changes; poll [`LogWatcher::poll_dirty`].
#[cfg(all(not(target_arch = "wasm32"), not(target_os = "ios"), not(p32l64)))]
pub struct LogWatcher {
    _watcher: notify::RecommendedWatcher,
    pub path: PathBuf,
    rx: Receiver<notify::Result<notify::Event>>,
}

#[cfg(all(not(target_arch = "wasm32"), not(target_os = "ios"), not(p32l64)))]
impl LogWatcher {
    pub fn new(path: PathBuf) -> Result<Self, IoError> {
        let (tx, rx) = std::sync::mpsc::channel();
        let mut watcher = notify::recommended_watcher(move |ev| {
            let _ = tx.send(ev);
        })?;
        watcher.watch(&path, RecursiveMode::NonRecursive)?;
        Ok(LogWatcher {
            _watcher: watcher,
            path,
            rx,
        })
    }

    /// Non-blocking drain: returns true if any modify/create event arrived.
    pub fn poll_dirty(&self) -> bool {
        let mut dirty = false;
        while let Ok(Ok(ev)) = self.rx.try_recv() {
            match ev.kind {
                notify::EventKind::Modify(_) | notify::EventKind::Create(_) => dirty = true,
                _ => {}
            }
        }
        dirty
    }
}

/// WASM and iOS fallback: polls file size instead of using notify. iOS has no
/// user-space recursive watcher available to a sandboxed app, and the file it
/// cares about is inside the app container, so a size poll is both simpler and
/// sufficient (the same reasoning as wasm).
#[cfg(any(target_arch = "wasm32", target_os = "ios", p32l64))]
pub struct LogWatcher {
    pub path: PathBuf,
    offset: u64,
}

#[cfg(any(target_arch = "wasm32", target_os = "ios", p32l64))]
impl LogWatcher {
    pub fn new(path: PathBuf) -> Result<Self, IoError> {
        let offset = if path.exists() {
            std::fs::metadata(&path).map(|m| m.len()).unwrap_or(0)
        } else {
            0
        };
        Ok(LogWatcher { path, offset })
    }

    pub fn poll_dirty(&self) -> bool {
        std::fs::metadata(&self.path)
            .map(|m| m.len() > self.offset)
            .unwrap_or(false)
    }
}

#[cfg(test)]
mod tests {
    use super::*;
use crate::grid::{CellAddr, ColumnAddr};
    use std::path::PathBuf;

    fn docs_test_path(name: &str) -> PathBuf {
        PathBuf::from(env!("CARGO_MANIFEST_DIR"))
            .join("docs/tests")
            .join(name)
    }
    use crate::ops::{Op, SheetRecord, SheetState};
    use tempfile::NamedTempFile;

    #[test]
    fn template_loads_workbook_content() {
        use std::sync::atomic::{AtomicU64, Ordering};
        static N: AtomicU64 = AtomicU64::new(0);
        let path = std::env::temp_dir().join(format!(
            "corro-tmpl-ok-{}-{}.corro",
            std::process::id(),
            N.fetch_add(1, Ordering::SeqCst)
        ));
        std::fs::write(&path, "CORRO_LOG 1\nSET A1 hi\n").unwrap();
        let wb = load_workbook_template(&path).expect("valid template loads");
        let _ = std::fs::remove_file(&path);
        let val = wb.active_sheet().grid.get(&CellAddr::Main { row: 0, col: 0 });
        assert_eq!(val.as_deref(), Some("hi"));
    }

    #[test]
    fn template_rejects_missing_bad_and_wrong_extension() {
        use std::sync::atomic::{AtomicU64, Ordering};
        static M: AtomicU64 = AtomicU64::new(0);
        let missing = std::env::temp_dir().join(format!(
            "corro-tmpl-missing-{}-{}.corro",
            std::process::id(),
            M.fetch_add(1, Ordering::SeqCst)
        ));
        let _ = std::fs::remove_file(&missing);
        assert!(load_workbook_template(&missing).is_err());
        let bad = std::env::temp_dir().join(format!(
            "corro-tmpl-bad-{}-{}.corro",
            std::process::id(),
            M.fetch_add(1, Ordering::SeqCst)
        ));
        std::fs::write(&bad, "CORRO_LOG 1\n!!! not an op !!!\n").unwrap();
        assert!(load_workbook_template(&bad).is_err());
        let _ = std::fs::remove_file(&bad);
        let txt = std::env::temp_dir().join(format!(
            "corro-tmpl-wrong-{}-{}.txt",
            std::process::id(),
            M.fetch_add(1, Ordering::SeqCst)
        ));
        std::fs::write(&txt, "CORRO_LOG 1\nSET A1 hi\n").unwrap();
        assert!(load_workbook_template(&txt).is_err());
        let _ = std::fs::remove_file(&txt);
    }

    #[test]
    fn commit_workbook_op_roundtrip() {
        let path = NamedTempFile::new().unwrap();
        let mut workbook = WorkbookState::new();
        workbook.sheets[0].state.grid.set_main_size(2, 2);
        let mut offset = 0u64;
        let mut active_sheet = workbook.sheet_id(workbook.active_sheet);
        let op = Op::SetCell {
            addr: CellAddr::Main { row: 0, col: 0 },
            value: "42".into(),
        };
        commit_workbook_op(
            path.path(),
            &mut offset,
            &mut workbook,
            &mut active_sheet,
            &WorkbookOp::SheetOp { sheet_id: 1, op },
        )
        .unwrap();
        assert_eq!(offset, fs::metadata(path.path()).unwrap().len());
        assert_eq!(
            workbook
                .sheet_mut_by_id(1)
                .unwrap()
                .grid
                .get(&CellAddr::Main { row: 0, col: 0 })
                .as_deref(),
            Some("42")
        );
    }

    #[test]
    fn log_watcher_detects_append_and_tail() {
        use std::io::Write;
        use std::fs::OpenOptions;
        use std::time::Duration;

        let tmp = NamedTempFile::new().unwrap();
        let path = tmp.path().to_path_buf();
        // Write header
        fs::write(&path, format!("{LOG_HEADER_PREFIX} {LOG_VERSION}\n")).unwrap();
        let w = LogWatcher::new(path.clone()).unwrap();
        let offset = fs::metadata(&path).unwrap().len();

        // Append a SET line as an external writer
        {
            let mut f = OpenOptions::new().append(true).open(&path).unwrap();
            writeln!(f, "SET A1 external").unwrap();
            f.sync_all().unwrap();
        }

        // Wait up to ~1s for detection via watcher or file size
        let mut detected = false;
        for _ in 0..100 {
            if w.poll_dirty() {
                detected = true;
                break;
            }
            let meta = fs::metadata(&path).unwrap();
            if meta.len() > offset {
                detected = true;
                break;
            }
            std::thread::sleep(Duration::from_millis(10));
        }
        assert!(detected, "append not detected");

        // tail_apply_workbook should advance offset and apply the change
        let mut workbook = WorkbookState::new();
        let mut active = workbook.sheet_id(workbook.active_sheet);
        let new_off = tail_apply_workbook(&path, offset, &mut workbook, &mut active).unwrap();
        assert!(new_off > offset);
        let sheet = workbook.sheet_mut_by_id(1).unwrap();
        assert_eq!(
            sheet.grid.get(&CellAddr::Main { row: 0, col: 0 }).as_deref(),
            Some("external")
        );
    }

    #[test]
    fn log_watcher_detects_atomic_replace_and_tail() {
        use std::io::Write;
        use std::time::Duration;

        let tmp = NamedTempFile::new().unwrap();
        let path = tmp.path().to_path_buf();
        // Write header
        fs::write(&path, format!("{LOG_HEADER_PREFIX} {LOG_VERSION}\n")).unwrap();
        let w = LogWatcher::new(path.clone()).unwrap();
        let offset = fs::metadata(&path).unwrap().len();

        // Create a replacement file in same dir then rename over
        let dir = path.parent().unwrap();
        let mut rep = NamedTempFile::new_in(dir).unwrap();
        write!(rep, "{LOG_HEADER_PREFIX} {LOG_VERSION}\nSET A1 replaced\n").unwrap();
        rep.as_file().sync_all().unwrap();
        std::fs::rename(rep.path(), &path).unwrap();

        // Wait up to ~1s for detection via watcher or file size
        let mut detected = false;
        for _ in 0..100 {
            if w.poll_dirty() {
                detected = true;
                break;
            }
            let meta = fs::metadata(&path).unwrap();
            if meta.len() > offset {
                detected = true;
                break;
            }
            std::thread::sleep(Duration::from_millis(10));
        }
        assert!(detected, "replace not detected");

        // tail_apply_workbook should advance offset and apply the change
        let mut workbook = WorkbookState::new();
        let mut active = workbook.sheet_id(workbook.active_sheet);
        let new_off = tail_apply_workbook(&path, offset, &mut workbook, &mut active).unwrap();
        assert!(new_off > offset);
        let sheet = workbook.sheet_mut_by_id(1).unwrap();
        assert_eq!(
            sheet.grid.get(&CellAddr::Main { row: 0, col: 0 }).as_deref(),
            Some("replaced")
        );
    }

    #[test]
    fn commit_workbook_op_uses_post_apply_width_for_header_refs() {
        let path = NamedTempFile::new().unwrap();
        let mut workbook = WorkbookState::new();
        let sheet_id = workbook.sheet_id(workbook.active_sheet);
        workbook.sheets[0].state.grid.set_main_size(1, 1);
        let mut offset = 0u64;
        let mut active_sheet = sheet_id;
        let op = WorkbookOp::SheetOp {
            sheet_id,
            op: Op::SetCell {
addr: CellAddr::Header {
                        row: (crate::grid::HEADER_ROWS - 1) as u32,
                        col: ColumnAddr::Right(0),
                    },
                value: "x".into(),
            },
        };

        commit_workbook_op(
            path.path(),
            &mut offset,
            &mut workbook,
            &mut active_sheet,
            &op,
        )
        .unwrap();

        let written = fs::read_to_string(path.path()).unwrap();
        assert!(written.contains(&format!("{LOG_HEADER_PREFIX} {LOG_VERSION}")));
        assert!(
            written.contains("SET $1:]A~1 x") || written.contains("SET ]A~1 x"),
            "{written}"
        );
    }

    #[test]
    fn workbook_loader_accepts_unqualified_sheet1_lines() {
        let path = NamedTempFile::new().unwrap();
        let log = concat!("CORRO_LOG 1\n", "SET A1 a\n", "SET A2 b\n");
        fs::write(path.path(), log).unwrap();

        let mut workbook = WorkbookState::new();
        let mut active_sheet = workbook.sheet_id(workbook.active_sheet);
        let (off, replay) = load_workbook_revisions_partial(
            path.path(),
            usize::MAX,
            &mut workbook,
            &mut active_sheet,
        )
        .unwrap();
        assert!(off > 0);
        assert_eq!(replay.failed_line, None);
        let sheet = workbook.sheet_mut_by_id(1).unwrap();
        assert_eq!(
            sheet
                .grid
                .get(&CellAddr::Main { row: 0, col: 0 })
                .as_deref(),
            Some("a")
        );
        assert_eq!(
            sheet
                .grid
                .get(&CellAddr::Main { row: 1, col: 0 })
                .as_deref(),
            Some("b")
        );
    }

    #[test]
    fn load_workbook_revisions_zero_loads_nothing() {
        let path = docs_test_path("main.corro");
        let mut workbook = WorkbookState::new();
        let mut active_sheet = workbook.sheet_id(workbook.active_sheet);
        let (off, n) = load_workbook_revisions(&path, 0, &mut workbook, &mut active_sheet).unwrap();

        assert!(off > 0);
        assert_eq!(n, 0);
        assert_eq!(
            workbook
                .sheet_mut_by_id(1)
                .unwrap()
                .grid
                .get(&CellAddr::Main { row: 0, col: 0 }),
            None
        );
    }

    #[test]
    fn load_workbook_revisions_limits_replay() {
        let path = docs_test_path("main.corro");
        let mut workbook = WorkbookState::new();
        let mut active_sheet = workbook.sheet_id(workbook.active_sheet);
        let (off, n) = load_workbook_revisions(&path, 2, &mut workbook, &mut active_sheet).unwrap();

        assert!(off > 0);
        assert_eq!(n, 2);
        let sheet = workbook.sheet_mut_by_id(1).unwrap();
        assert_eq!(
            sheet
                .grid
                .get(&CellAddr::Main { row: 0, col: 0 })
                .as_deref(),
            Some("1")
        );
        assert_eq!(
            sheet
                .grid
                .get(&CellAddr::Main { row: 1, col: 0 })
                .as_deref(),
            Some("7")
        );
        assert_eq!(sheet.grid.get(&CellAddr::Main { row: 2, col: 0 }), None);
    }

    #[test]
    fn replay_duplicate_col_doc_has_a_in_a1_and_c1() {
        let path = docs_test_path("duplicate_col.corro");
        let mut workbook = WorkbookState::new();
        let mut active_sheet = workbook.sheet_id(workbook.active_sheet);
        let (_off, _n) = load_workbook_revisions(&path, usize::MAX, &mut workbook, &mut active_sheet).unwrap();
        let sheet = workbook.sheet_mut_by_id(1).unwrap();
        assert_eq!(
            sheet
                .grid
                .get(&CellAddr::Main { row: 0, col: 0 })
                .as_deref(),
            Some("A")
        );
        assert_eq!(
            sheet
                .grid
                .get(&CellAddr::Main { row: 0, col: 2 })
                .as_deref(),
            Some("A")
        );
    }

    #[test]
    fn load_workbook_revisions_partial_reports_bad_line() {
        let tmp = NamedTempFile::new().unwrap();
        std::fs::write(tmp.path(), "CORRO_LOG 1\nSET A1 1\nBAD LINE\nSET A2 2\n").unwrap();
        let mut workbook = WorkbookState::new();
        let mut active_sheet = workbook.sheet_id(workbook.active_sheet);
        let (_, replay) = load_workbook_revisions_partial(
            tmp.path(),
            usize::MAX,
            &mut workbook,
            &mut active_sheet,
        )
        .unwrap();

        assert_eq!(replay.op_count, 1);
        assert_eq!(replay.failed_line, Some(3));
        assert!(replay
            .error
            .as_deref()
            .unwrap_or_default()
            .contains("bad sheet op line"));
        assert_eq!(
            workbook
                .sheet_mut_by_id(1)
                .unwrap()
                .grid
                .get(&CellAddr::Main { row: 0, col: 0 })
                .as_deref(),
            Some("1")
        );
    }

    #[test]
    fn load_workbook_revisions_partial_reconstructs_continue_lines() {
        let tmp = NamedTempFile::new().unwrap();
        std::fs::write(
            tmp.path(),
            "CORRO_LOG 1\nSET A1 first line\nCONTINUE_LINE second line\n",
        )
        .unwrap();
        let mut workbook = WorkbookState::new();
        let mut active_sheet = workbook.sheet_id(workbook.active_sheet);
        let (_, replay) = load_workbook_revisions_partial(
            tmp.path(),
            usize::MAX,
            &mut workbook,
            &mut active_sheet,
        )
        .unwrap();
        assert_eq!(replay.failed_line, None);
        assert_eq!(
            workbook
                .sheet_mut_by_id(1)
                .unwrap()
                .grid
                .get(&CellAddr::Main { row: 0, col: 0 })
                .as_deref(),
            Some("first line\nsecond line")
        );
    }

    #[test]
    fn commit_workbook_op_multiline_set_uses_continue_line() {
        let path = NamedTempFile::new().unwrap();
        let mut workbook = WorkbookState::new();
        let mut active_sheet = workbook.sheet_id(workbook.active_sheet);
        let mut offset = 0u64;
        let op = WorkbookOp::SheetOp {
            sheet_id: 1,
            op: Op::SetCell {
                addr: CellAddr::Main { row: 0, col: 0 },
                value: "first\nsecond".into(),
            },
        };
        commit_workbook_op(
            path.path(),
            &mut offset,
            &mut workbook,
            &mut active_sheet,
            &op,
        )
        .unwrap();
        let written = fs::read_to_string(path.path()).unwrap();
        assert!(written.contains("SET A1 first"), "{written}");
        assert!(written.contains("CONTINUE_LINE second"), "{written}");
    }

    #[test]
    fn concurrent_saves_do_not_collide_on_the_temp_name() {
        // Regression: the temp name used to be pid + wall-clock nanos, so two
        // saves in the same process within one clock tick picked the same
        // path; the loser's rename then failed ENOENT after the winner had
        // already renamed it away. Serial saves from parallel threads must
        // all succeed and each destination must hold its own workbook.
        use std::sync::{Arc, Barrier};

        let dir = std::env::temp_dir().join(format!("corro-save-race-{}", std::process::id()));
        let _ = fs::remove_dir_all(&dir);
        fs::create_dir_all(&dir).unwrap();

        const N: usize = 16;
        let barrier = Arc::new(Barrier::new(N));
        let mut handles = Vec::new();
        for i in 0..N {
            let dir = dir.clone();
            let barrier = Arc::clone(&barrier);
            handles.push(std::thread::spawn(move || {
                let mut wb = WorkbookState::new_seeded();
                wb.active_sheet_mut()
                    .grid
                    .set(&CellAddr::Main { row: 0, col: 0 }, i.to_string());
                let dest = dir.join(format!("out{i}.corro"));
                barrier.wait();
                write_workbook_log(&dest, &wb, &Default::default())
                    .unwrap_or_else(|e| panic!("save {i} failed: {e}"));
                let back = load_workbook_file(&dest).unwrap();
                let got = back
                    .active_sheet()
                    .grid
                    .get(&CellAddr::Main { row: 0, col: 0 });
                assert_eq!(got.as_deref(), Some(i.to_string().as_str()));
            }));
        }
        for h in handles {
            h.join().unwrap();
        }
        // No temp files may be left behind.
        let leftovers: Vec<_> = fs::read_dir(&dir)
            .unwrap()
            .filter_map(|e| e.ok())
            .map(|e| e.file_name().to_string_lossy().into_owned())
            .filter(|n| n.contains("save_tmp"))
            .collect();
        assert!(leftovers.is_empty(), "temp files leaked: {leftovers:?}");
        let _ = fs::remove_dir_all(&dir);
    }

    #[test]
    fn save_and_load_workbook_log_roundtrip() {
        // Multi-sheet round trip through the canonical CORRO_LOG writer +
        // the dual-dialect reader (`load_workbook_file`).
        let path = NamedTempFile::new().unwrap();
        let mut workbook = WorkbookState {
            sheets: vec![
                SheetRecord {
                    id: 1,
                    title: "Sheet1".into(),
                    state: SheetState::new(1, 1),
                    linked_source: None,
                },
                SheetRecord {
                    id: 2,
                    title: "Sheet2".into(),
                    state: SheetState::new(1, 1),
                    linked_source: None,
                },
            ],
            active_sheet: 1,
            next_sheet_id: 3,
        };
        workbook.sheets[1]
            .state
            .grid
            .set(&CellAddr::Main { row: 0, col: 0 }, "hello".into());

        write_workbook_log(path.path(), &workbook, &Default::default()).unwrap();
        let written = fs::read_to_string(path.path()).unwrap();
        assert!(
            written.starts_with(&format!("{} {}\n", LOG_HEADER_PREFIX, LOG_VERSION)),
            "saves must be CORRO_LOG, got:\n{written}"
        );
        assert!(!written.contains("END_SHEET"), "no sheet terminator: {written}");

        let loaded = load_workbook_file(path.path()).unwrap();
        assert_eq!(loaded.sheets.len(), 2, "both sheets survive");
        assert_eq!(loaded.sheets[1].title, "Sheet2");
        assert_eq!(loaded.next_sheet_id, 3);
        assert_eq!(
            loaded.sheets[1]
                .state
                .grid
                .get(&CellAddr::Main { row: 0, col: 0 })
                .as_deref(),
            Some("hello")
        );
    }

    #[test]
    fn load_workbook_file_still_reads_legacy_snapshot_dialect() {
        // Files written by older GUI builds (WORKBOOK snapshot + END_SHEET)
        // must keep opening, including content after the legacy terminator.
        let path = NamedTempFile::new().unwrap();
        fs::write(
            path.path(),
            "WORKBOOK 2 1\nSHEET 1 Sheet1\nVOLATILE_SEED 0\nSET A1 1\nEND_SHEET\nSET B1 2\n",
        )
        .unwrap();
        let loaded = load_workbook_file(path.path()).unwrap();
        let grid = &loaded.active_sheet().grid;
        assert_eq!(grid.get(&CellAddr::Main { row: 0, col: 0 }).as_deref(), Some("1"));
        assert_eq!(
            grid.get(&CellAddr::Main { row: 0, col: 1 }).as_deref(),
            Some("2"),
            "content after a legacy END_SHEET must not be dropped"
        );
    }

    #[test]
    fn serialize_workbook_log_includes_margin_total_seeds() {
        // The built-in TOTAL seeds live in the margins; a main-only sweep
        // dropped them on every save.
        let wb = WorkbookState::new_seeded();
        let text = serialize_workbook_log(&wb, &Default::default());
        assert!(
            text.contains("[A_1") && text.contains("]A~1"),
            "margin TOTAL seeds must be written, got:\n{text}"
        );
        assert!(text.contains("TOTAL"), "seed values must be written");
    }

    #[test]
    fn workbook_replay_test5_corro_reports_first_failing_line() {
        let data = fs::read_to_string(docs_test_path("main.corro")).unwrap();
        let mut workbook = WorkbookState::new();
        let mut active_sheet = workbook.sheet_id(workbook.active_sheet);
        for (idx, line) in data.lines().enumerate() {
            let t = line.trim();
            if t.is_empty() {
                continue;
            }
            apply_log_line_to_workbook(t, &mut workbook, &mut active_sheet)
                .unwrap_or_else(|e| panic!("line {}: {} ({e})", idx + 1, t));
        }
    }

    #[test]
    fn import_tsv_basic() {
        let mut state = SheetState::new(1, 1);
        import_tsv("Name\tAge\nAlice\t30\nBob\t25\n", &mut state);
        assert_eq!(state.grid.main_rows(), 2);
        assert_eq!(state.grid.main_cols(), 2);
        assert_eq!(
            state
                .grid
                .get(&CellAddr::Main { row: 0, col: 0 })
                .as_deref(),
            Some("Alice")
        );
        assert_eq!(
            state
                .grid
                .get(&CellAddr::Main { row: 1, col: 1 })
                .as_deref(),
            Some("25")
        );
    }

    #[test]
    fn line_scanner_word_paths_for_72_byte_rows() {
        let mut row = b"12345678,12345678,12345678,12345678,12345678,12345678,12345678,12345678\n".to_vec();
        assert_eq!(row.len(), 72);
        assert!(is_ascii_words(&row));
        assert!(!contains_byte_words(&row, b'"'));
        assert!(contains_byte_words(&row, b'2'));
        assert!(!contains_byte_words(&row, b'x'));
        row[64] = b'"';
        assert!(contains_byte_words(&row, b'"'));
        row[64] = 0x80;
        assert!(!is_ascii_words(&row));
    }

    #[test]
    fn import_tsv_no_header_when_followups_all_strings() {
        let mut state = SheetState::new(1, 1);
        // First row looks textual but subsequent rows are also textual -> treat as data
        import_tsv("a\tb\nc\td\n", &mut state);
        assert_eq!(state.grid.main_rows(), 2);
        assert_eq!(state.grid.main_cols(), 2);
        assert_eq!(
            state
                .grid
                .get(&CellAddr::Main { row: 0, col: 0 })
                .as_deref(),
            Some("a")
        );
        // No header cell should have been stored for the leftmost main column
        use crate::grid::HEADER_ROWS;
        assert_eq!(
            state
                .grid
                .get(&CellAddr::Header { row: (HEADER_ROWS - 1) as u32, col: ColumnAddr::Main(0) }),
            None
        );
    }

    #[test]
    fn import_csv_quoted() {
        let mut state = SheetState::new(1, 1);
        import_csv("a,\"b,c\",d\n1,2,3\n", &mut state);
        assert_eq!(state.grid.main_rows(), 1);
        assert_eq!(state.grid.main_cols(), 3);
        assert_eq!(
            state
                .grid
                .get(&CellAddr::Main { row: 0, col: 1 })
                .as_deref(),
            Some("2")
        );
    }

    /// The streaming file import must store exactly what the string import
    /// stores. Both run the same reader over a `Cursor`, so any difference is
    /// a bug in the file path (buffering, batch edges, header placement).
    ///
    /// The first line is a header, which the reader holds back and inserts
    /// after the width is known; the 300 data lines after it run through the
    /// streaming loop. A temp file keeps the test free of fixture paths, so it
    /// runs in CI.
    #[test]
    fn streamed_file_import_matches_string_import() {
        use crate::grid::HEADER_ROWS;
        use std::io::Write;

        const DATA_ROWS: usize = 300;

        for (delim, label) in [('\t', "tsv"), (',', "csv")] {
            let mut text = String::new();
            text.push_str(&["name", "value", "note"].join(&delim.to_string()));
            text.push('\n');
            for i in 0..DATA_ROWS {
                text.push_str(&format!(
                    "row {i}{delim}{}{delim}note {i}\n",
                    i * 7
                ));
            }

            let mut from_text = SheetState::new(1, 1);
            if delim == '\t' {
                import_tsv(&text, &mut from_text);
            } else {
                import_csv(&text, &mut from_text);
            }

            let mut tmp = NamedTempFile::new().unwrap();
            tmp.write_all(text.as_bytes()).unwrap();
            tmp.flush().unwrap();

            let mut from_file = SheetState::new(1, 1);
            if delim == '\t' {
                import_tsv_file(tmp.path(), &mut from_file).unwrap();
            } else {
                import_csv_file(tmp.path(), &mut from_file).unwrap();
            }

            assert_eq!(from_file.grid.main_rows(), DATA_ROWS, "row count ({label})");
            assert_eq!(from_file.grid.main_cols(), 3, "column count ({label})");
            // The header row must land in the header band, not in the data.
            assert_eq!(
                from_file
                    .grid
                    .get(&CellAddr::Header {
                        row: (HEADER_ROWS - 1) as u32,
                        col: ColumnAddr::Main(0),
                    })
                    .as_deref(),
                Some("name"),
                "header row ({label})"
            );

            let mut text_cells: Vec<(CellAddr, String)> = from_text.grid.iter_nonempty().collect();
            let mut file_cells: Vec<(CellAddr, String)> = from_file.grid.iter_nonempty().collect();
            text_cells.sort();
            file_cells.sort();
            assert_eq!(
                file_cells, text_cells,
                "file path and string path differ ({label})"
            );
        }
    }
}
