//! Viewport helpers and cell-formatting functions used by the TUI.
//!
//! This module provides the core viewport-algorithm building blocks
//! (`main_col_window`, `right_nonblank_end`) and display helpers
//! (`format_cell_display`, `normalize_inline_text`, …). It is imported
//! into `crate::ui` via `use crate::ui_core::*`.

use crate::agg::helpers::{
    data_main_col_count, footer_row_agg_func, footer_special_col_aggregate,
    left_margin_agg_func, left_margin_main_col_aggregate, left_margin_special_col_aggregate,
    previous_raw_block, right_col_agg_func, row_total_block_start,
};
use crate::formula::cell_effective_display;
use crate::grid::{
    CellAddr, GridBox as Grid, MainRange, NumberFormat, SheetCursor, TextAlign,
    FOOTER_ROWS, HEADER_ROWS, MARGIN_COLS,
};
use crate::ops::{AggFunc, AggregateDef, SheetState};

// ---------------------------------------------------------------------------
// Re-exports from addr.rs (convenience aliases)
// ---------------------------------------------------------------------------

pub use crate::addr::ui_column_fragment as col_header_label;
pub use crate::addr::ui_row_label as sheet_row_label;

/// Typed-prompt actions that write files (`save_as`, `export_*`). Native
/// file dialogs on GUI backends already ask before replacing; the typed
/// TUI paths (ratatui modes, pancurses prompt) must ask themselves.
/// Returns the target path when `text` names an existing regular file
/// (the write would silently replace it); None otherwise — empty text
/// (clipboard), missing path, directory, or a non-writing action.
/// Callers resolve aliases first (e.g. ratatui Save appends `.corro`);
/// this checks exactly the path it is given.
/// A scripted *edit* a window performs during a live session.
///
/// `--movie` replays a finished log; a live-collaboration demo needs the
/// opposite — several windows each *making* edits, so a recording can show one
/// window's commit appearing in the other. Driving that with synthetic
/// keystrokes means calibrating pixel coordinates against the window manager
/// (brittle, and it silently writes to the wrong cell when it drifts), so the
/// app applies the edit itself through the same commit path a typed value uses.
///
/// Lives here rather than in the GUI module because the ratatui front-end needs
/// it too, and its builds do not compile the GUI module.
#[derive(Clone, Debug)]
pub struct EditStep {
    /// Main-row index (0 = first data row) and main-column index.
    pub row: u32,
    pub col: u32,
    pub value: String,
    /// Milliseconds after the session starts to perform this edit.
    pub at_ms: u64,
}

/// Parse `CORRO_EDIT_SCRIPT`: `MS:ADDR=VALUE` steps separated by `,` or newlines
/// (e.g. `500:A5=111,2000:B2=5`). Unparsable items are skipped, so a typo in a
/// demo script degrades to fewer edits rather than a crash.
pub fn edit_script_from_env() -> Vec<EditStep> {
    let Ok(raw) = std::env::var("CORRO_EDIT_SCRIPT") else {
        return Vec::new();
    };
    let mut out = Vec::new();
    for item in raw.split([',', '\n']).map(str::trim).filter(|s| !s.is_empty()) {
        let Some((when, rest)) = item.split_once(':') else {
            continue;
        };
        let Some((addr, value)) = rest.split_once('=') else {
            continue;
        };
        let Ok(at_ms) = when.trim().parse::<u64>() else {
            continue;
        };
        let addr = addr.trim();
        let col_part: String = addr.chars().take_while(|c| c.is_ascii_alphabetic()).collect();
        let row_part: String = addr.chars().skip_while(|c| c.is_ascii_alphabetic()).collect();
        if col_part.is_empty() || row_part.is_empty() {
            continue;
        }
        let mut col = 0u32;
        for ch in col_part.chars() {
            col = col * 26 + (ch.to_ascii_uppercase() as u32 - 'A' as u32 + 1);
        }
        let Ok(row_1based) = row_part.parse::<u32>() else {
            continue;
        };
        out.push(EditStep {
            row: row_1based.saturating_sub(1),
            col: col.saturating_sub(1),
            value: value.to_string(),
            at_ms,
        });
    }
    out.sort_by_key(|s| s.at_ms);
    out
}

/// One stop on a scripted menu tour.
///
/// `--movie` replays a workbook log; a menu tour is a different kind of demo —
/// "the user opens each menu and picks an item". Expressing that as a `.corro`
/// op would mean a new op kind in the log format (and every backend's parser);
/// it is a presentation concern, so it lives with the other scripted-session
/// types instead.
#[derive(Clone, Debug)]
pub struct MenuTourStep {
    /// Milliseconds after the tour starts.
    pub at_ms: u64,
    /// Menu-bar section to open, e.g. "File" (its mnemonic is pressed).
    pub section: String,
    /// Leaf item to activate, e.g. "Sort view".
    pub item: String,
    /// Zero-based index of the item within the opened popover, so the pointer
    /// can be aimed at the row it is about to activate.
    pub item_index: u32,
}

/// Parse `CORRO_MENU_TOUR`: `MS:Section>Item#index` steps separated by `,` or
/// newlines, e.g. `0:File>New#0,3000:Edit>Cut#0`.
///
/// Unparsable items are skipped, so a typo in a demo script degrades to fewer
/// stops rather than a crash — the same contract as `edit_script_from_env`.
pub fn menu_tour_from_env() -> Vec<MenuTourStep> {
    let Ok(raw) = std::env::var("CORRO_MENU_TOUR") else {
        return Vec::new();
    };
    let mut out = Vec::new();
    for item in raw.split([',', '\n']).map(str::trim).filter(|s| !s.is_empty()) {
        let Some((when, rest)) = item.split_once(':') else {
            continue;
        };
        let Ok(at_ms) = when.trim().parse::<u64>() else {
            continue;
        };
        let (path, index) = match rest.rsplit_once('#') {
            Some((p, i)) => (p, i.trim().parse::<u32>().unwrap_or(0)),
            None => (rest, 0),
        };
        let Some((section, leaf)) = path.split_once('>') else {
            continue;
        };
        out.push(MenuTourStep {
            at_ms,
            section: section.trim().to_string(),
            item: leaf.trim().to_string(),
            item_index: index,
        });
    }
    out.sort_by_key(|s| s.at_ms);
    out
}

pub fn prompt_action_write_target(action: &str, text: &str) -> Option<std::path::PathBuf> {
    match action {
        "save_as" | "export_tsv" | "export_csv" | "export_ods" | "export_ascii" | "export_all" => {}
        _ => return None,
    }
    let trimmed = text.trim();
    if trimmed.is_empty() {
        return None;
    }
    let p = std::path::PathBuf::from(trimmed);
    p.is_file().then(|| p)
}

/// Spreadsheet file extensions the loaders accept, in dialog-filter order
/// (see `gui::load_initial`). Shared by the GUI Open/Save dialogs and
/// tests so the filter list can't drift from what actually loads.
pub const SPREADSHEET_EXTS: &[&str] = &["corro", "csv", "tsv", "ods"];

/// Export extension for a menu action name; `tsv` is the catch-all
/// (export_all writes TSV too). Drives the export dialog's filter,
/// suggested filename and appended extension.
pub fn export_ext_for_action(action: &str) -> &'static str {
    match action {
        "export_csv" => "csv",
        "export_ods" => "ods",
        "export_ascii" => "txt",
        _ => "tsv",
    }
}

/// Human name for an extension's filter row (`corro` -> `Corro workbooks`).
pub fn ext_filter_label(ext: &str) -> &'static str {
    match ext {
        "corro" => "Corro workbooks",
        "csv" => "CSV files",
        "tsv" => "TSV files",
        "ods" => "ODS files",
        "txt" => "Text files",
        _ => "Files",
    }
}

/// Force `ext` (without dot) onto `path` for Save As: a workbook saved
/// under a foreign extension will not reopen as one, so `foo.txt` becomes
/// `foo.ext` (same rule as the ratatui Save path verification).
pub fn force_extension(path: &std::path::Path, ext: &str) -> std::path::PathBuf {
    path.with_extension(ext)
}

/// Append `ext` (without dot) to `path` only when it has no extension
/// yet. Export flows use this so a dialog-typed `foo` lands on `foo.ext`
/// instead of an extensionless file; an explicitly typed extension is
/// always respected, even a surprising one.
pub fn append_extension_if_missing(path: &std::path::Path, ext: &str) -> std::path::PathBuf {
    if path
        .extension()
        .and_then(|e| e.to_str())
        .is_some_and(|e| !e.is_empty())
    {
        path.to_path_buf()
    } else {
        path.with_extension(ext)
    }
}

/// If `text` (a cell's display value) is a hyperlink, return the URL to open.
///
/// Whole trimmed cell must start with a known scheme (`http://`, `https://`,
/// `ftp://`, `mailto:`, `file://`, case-insensitive) or a bare `www.` host
/// (opened as `https://`). Anything else — including URLs buried inside
/// longer text — is not a link, so plain prose never becomes clickable.
/// Shared by every backend: link styling and follow-link target one source
/// of truth instead of per-backend prefix tables.
pub fn hyperlink_target(text: &str) -> Option<String> {
    let t = text.trim();
    // ASCII-only comparison: URLs are ASCII by construction; a non-ASCII
    // lookalike must never match (homoglyph safety). Byte-wise matching
    // allocates nothing, so per-frame render checks stay cheap (the
    // allocation happens only on an actual match).
    if t.is_empty() || !t.is_ascii() {
        return None;
    }
    let b = t.as_bytes();
    const SCHEMES: &[&str] = &["https://", "http://", "ftp://", "mailto:", "file://"];
    for scheme in SCHEMES {
        if b.len() > scheme.len() && b[..scheme.len()].eq_ignore_ascii_case(scheme.as_bytes())
        {
            return Some(t.to_string());
        }
    }
    if b.len() > 4 && b[..4].eq_ignore_ascii_case(b"www.") {
        return Some(format!("https://{t}"));
    }
    None
}

/// Build the OS command that opens `url` in the default browser, as
/// `(program, args)`. Pure (no spawn) so tests pin the platform mapping.
///
/// `CORRO_URL_OPENER` overrides the launcher for tests and locked-down
/// environments: `"<program> [extra args...]"`, whitespace-separated,
/// with the URL appended as the final argument — or substituted for a
/// `{}` placeholder when one is present (e.g. a recorder script that logs
/// `$1` to a file instead of opening a browser).
pub fn opener_command(url: &str) -> (String, Vec<String>) {
    if let Ok(spec) = std::env::var("CORRO_URL_OPENER") {
        let spec = spec.trim();
        if !spec.is_empty() {
            let mut parts: Vec<String> =
                spec.split_whitespace().map(|s| s.to_string()).collect();
            let prog = parts.remove(0);
            if parts.iter().any(|a| a.contains("{}")) {
                for a in parts.iter_mut() {
                    if a.contains("{}") {
                        *a = a.replace("{}", url);
                    }
                }
            } else {
                parts.push(url.to_string());
            }
            return (prog, parts);
        }
    }
    #[cfg(target_os = "windows")]
    {
        // `start` treats the first quoted argument as a window title, so an
        // explicit empty title keeps the URL from being swallowed.
        ("cmd".to_string(), vec!["/C".to_string(), "start".to_string(), String::new(), url.to_string()])
    }
    #[cfg(target_os = "macos")]
    {
        ("open".to_string(), vec![url.to_string()])
    }
    #[cfg(not(any(target_os = "windows", target_os = "macos")))]
    {
        ("xdg-open".to_string(), vec![url.to_string()])
    }
}

/// Spawn the URL opener detached: never blocks the UI waiting for the
/// browser (launchers like `xdg-open` wait for their child). Stdio is
/// nulled so the child can never scribble on the terminal/canvas.
pub fn open_url_detached(url: &str) -> std::io::Result<()> {
    let (prog, args) = opener_command(url);
    std::process::Command::new(prog)
        .args(args)
        .stdin(std::process::Stdio::null())
        .stdout(std::process::Stdio::null())
        .stderr(std::process::Stdio::null())
        .spawn()
        .map(|_| ())
}

/// Follow the hyperlink in the cursor cell: open the cursor cell's effective
/// display text (formulas evaluate first, so `="https://…"` follows) and
/// return the status line for it. One shared implementation behind the
/// ratatui Ctrl+O key, the Edit ▸ Follow link menu item on every backend,
/// and the GUI dispatch — the status text is byte-identical everywhere.
pub fn follow_hyperlink(grid: &Grid, cursor: SheetCursor) -> String {
    let addr = cursor.to_addr(grid);
    let text = cell_effective_display(grid, &addr);
    let label = crate::addr::cell_ref_text(&addr, grid.main_cols());
    follow_link_status(&text, &label)
}

/// Status text (and opener spawn) for following `display_text`. Pure apart
/// from the spawn itself; split out so tests pin the texts without a grid.
pub fn follow_link_status(display_text: &str, addr_label: &str) -> String {
    match hyperlink_target(display_text) {
        Some(url) => match open_url_detached(&url) {
            Ok(()) => format!("Opened {url}"),
            Err(e) => format!("Could not open {url}: {e}"),
        },
        None => format!("No hyperlink at {addr_label}"),
    }
}

/// Fresh blank workbook for File ▸ New: the `CORRO_TEMPLATE` workbook when
/// set and readable, else the built-in seeded blank (margin TOTAL seeds) —
/// exactly what launching with no file produces. Returns the workbook plus
/// a status note for the template-failure case (`None` on the clean path).
/// Shared by the ratatui New arm and the GUI dispatch so every backend
/// starts the identical document from one source of truth.
pub fn fresh_blank_workbook() -> (crate::ops::WorkbookState, Option<String>) {
    match crate::io::template_path_from_env() {
        Some(path) => match crate::io::load_workbook_template(path.as_path()) {
            Ok(wb) => (wb, None),
            Err(msg) => (
                crate::ops::WorkbookState::new_seeded(),
                Some(format!(
                    "Template {} failed ({msg}); opened blank instead",
                    path.display()
                )),
            ),
        },
        None => (crate::ops::WorkbookState::new_seeded(), None),
    }
}

/// Today's date as `YYYY-MM-DD` in local time: the Insert > Date preset.
/// Shared by the ratatui reference and the GUI dispatch so every backend
/// presets (and tests assert) byte-identical values.
pub fn today_string() -> String {
    chrono::Local::now().format("%Y-%m-%d").to_string()
}

/// Current clock time as `HH:MM:SS` in local time: the Insert > Time preset.
/// Shared like [`today_string`].
pub fn clock_string() -> String {
    chrono::Local::now().format("%H:%M:%S").to_string()
}

// ---------------------------------------------------------------------------
// Special-character picker (Insert > Special Char)
// ---------------------------------------------------------------------------

/// Canonical special-character choices for Insert > Special Char, in
/// navigation order. Shared by the ratatui picker and the GUI/pancurses
/// picker dialogs so every backend offers byte-identical items in the same
/// order; Down*n must land on the nth item here on all of them. The order
/// is the navigation contract — never reorder without updating every
/// backend's picker and the parity tests.
pub const SPECIAL_VALUE_CHOICES: [&str; 10] = ["∞", "Σ", "Ω", "π", "μ", "Δ", "√", "φ", "λ", "θ"];

/// Picker label for a choice index: `1`..=`9` then `0` (matches the digit
/// hotkey that selects it). Shared so list widgets render identical rows.
pub fn special_choice_label(idx: usize) -> Option<char> {
    match idx {
        0..=8 => char::from_digit((idx + 1) as u32, 10),
        9 => Some('0'),
        _ => None,
    }
}

/// Digit hotkey → choice index (`1`..=`9` → 0..=8, `0` → 9). Shared so every
/// backend's picker commits the same choice for the same digit.
pub fn special_choice_index_for_digit(digit: char) -> Option<usize> {
    match digit {
        '1'..='9' => Some((digit as u8 - b'1') as usize),
        '0' => Some(9),
        _ => None,
    }
}

/// One clamped navigation step from `idx` (`delta` is +1/-1 for Down/Up).
/// Shared by the ratatui picker arm and the GUI/pancurses picker state so
/// arrow navigation can never drift between backends.
pub fn special_step_index(idx: usize, delta: i32) -> usize {
    let next = idx as i32 + delta;
    next.clamp(0, SPECIAL_VALUE_CHOICES.len() as i32 - 1) as usize
}

/// List-widget row texts (`"1: ∞"` … `"0: θ"`), in navigation order.
/// Every backend's picker renders exactly these rows.
pub fn special_labelled_choices() -> [String; 10] {
    std::array::from_fn(|i| {
        format!("{}: {}", special_choice_label(i).unwrap_or('?'), SPECIAL_VALUE_CHOICES[i])
    })
}

// ---------------------------------------------------------------------------
// Margin aggregate picker (clicking a TOTAL/MAX/… key offers the function list)
// ---------------------------------------------------------------------------

/// Canonical margin-aggregate choices, in navigation order, paired with the
/// directive text the picker writes. Preferred on-sheet form is `==KEYWORD`
/// (see `ops::margin_key_agg_func`): it aggregates while staying distinct
/// from spreadsheet formulas like `=MIN(A1)`.
///
/// The last entry is a canned column template rather than an aggregate: it
/// writes the literal control formula `=A*B -- AB`, which the margin header
/// turns into a per-row template (see `formula::templated_formula`).
///
/// Order is the navigation contract (Down*n lands on the nth row) — never
/// reorder without updating every backend's picker and the parity tests.
pub const AGG_CHOICES: [(&str, &str); 7] = [
    ("TOTAL", "==TOTAL"),
    ("MAX", "==MAX"),
    ("MIN", "==MIN"),
    ("AVERAGE", "==AVERAGE"),
    ("COUNT", "==COUNT"),
    ("MEDIAN", "==MEDIAN"),
    ("=A*B -- AB", "=A*B -- AB"),
];

/// Directive text for choice `idx` (what the picker writes into the cell).
pub fn agg_choice_directive(idx: usize) -> Option<&'static str> {
    AGG_CHOICES.get(idx).map(|(_, directive)| *directive)
}

/// Display label for choice `idx` (the function word, without the `==`).
pub fn agg_choice_label(idx: usize) -> Option<&'static str> {
    AGG_CHOICES.get(idx).map(|(label, _)| *label)
}

/// Picker row `idx` as `"1: TOTAL"` … — every backend renders these rows.
pub fn agg_choice_row(idx: usize) -> Option<String> {
    let (label, _) = AGG_CHOICES.get(idx)?;
    Some(format!("{}: {label}", idx + 1))
}

/// Whether a picker directive is the canned column **template** rather than
/// an aggregate. Exactly one entry (the trailing `=A*B -- AB`) is a template:
/// it is written verbatim and interpreted by
/// [`crate::formula::templated_formula`], so it must not be expected to parse
/// as a margin aggregate.
pub fn is_template_choice_directive(directive: &str) -> bool {
    !directive.starts_with("==") && directive.trim_start().starts_with('=')
}

/// All picker rows in navigation order.
pub fn agg_labelled_choices() -> Vec<String> {
    (0..AGG_CHOICES.len())
        .filter_map(agg_choice_row)
        .collect()
}

/// Digit hotkey → choice index (`1`..=`7` → 0..=6, bounded by the list).
pub fn agg_choice_index_for_digit(digit: char) -> Option<usize> {
    match digit {
        '1'..='9' => {
            let idx = (digit as u8 - b'1') as usize;
            (idx < AGG_CHOICES.len()).then_some(idx)
        }
        _ => None,
    }
}

/// One clamped navigation step from `idx` (`delta` is +1/-1 for Down/Up).
pub fn agg_step_index(idx: usize, delta: i32) -> usize {
    let next = idx as i32 + delta;
    next.clamp(0, AGG_CHOICES.len() as i32 - 1) as usize
}

/// Whether `addr` is a cell where a margin aggregate directive is
/// meaningful: the key column of the left/footer margins and the key row of
/// the header/right margins. These are exactly the cells
/// `ops::margin_key_agg_func` reads as directives.
pub fn addr_is_margin_agg_key(addr: &CellAddr) -> bool {
    match addr {
        // Left-margin key column (row keys: `[A1`, `[A2`, … and the `[A_1`
        // corner). This is exactly what `agg::helpers::left_margin_agg_func`
        // reads.
        CellAddr::Left { col, .. } => *col == MARGIN_COLS - 1,
        // Footer key column (under the left margin: `[A_1`). Mirrors
        // `ods::footer_row_agg_func`.
        CellAddr::Footer { col, .. } => matches!(
            col,
            crate::grid::ColumnAddr::Left(c) if *c == MARGIN_COLS - 1
        ),
        // Right-margin key column header (`]A~1`, `]B~1`, …). Only the
        // RIGHT margin qualifies: a main column's header (`A~1`) is a column
        // label, not an aggregate key, and `right_col_agg_func` only ever
        // consults right-margin header cells.
        CellAddr::Header { col, .. } => matches!(col, crate::grid::ColumnAddr::Right(_)),
        // A right-margin *body* cell (`]A1`) holds the computed per-row total
        // — a value, not a key. Never a picker target.
        CellAddr::Right { .. } => false,
        CellAddr::Main { .. } => false,
    }
}

/// Current aggregate function of the margin key at `addr`, if it is one.
pub fn margin_agg_func_at(grid: &Grid, addr: &CellAddr) -> Option<AggFunc> {
    if !addr_is_margin_agg_key(addr) {
        return None;
    }
    crate::ops::margin_key_agg_func(&grid.text(addr))
}

/// Resolve the margin aggregate key that governs `cursor`, returning the
/// key's address and its current function.
///
/// * On a key cell (`]A~1` seeded `TOTAL`, `[A_1`, any `==MAX`): that cell.
/// * On a data cell: the first right-margin header key (`]A~1`, `]B~1`, …)
///   that carries a directive — these mark a margin column as per-row
///   totals. Any of them may be the one in use, so all are considered; a
///   sheet whose only key is `]B~1` must still resolve.
///
/// `None` when neither applies, so callers can explain instead of showing
/// an empty picker. Single source of truth for every backend.
pub fn resolve_margin_agg_key(grid: &Grid, cursor: &SheetCursor) -> Option<(CellAddr, AggFunc)> {
    let addr = cursor.to_addr(grid);
    // On a key cell: that cell. A blank design key (`]?~1`, `[A_1`) is still
    // a key and defaults to TOTAL.
    if let Some(func) = margin_agg_func_at(grid, &addr) {
        return Some((addr, func));
    }
    if addr_is_always_agg_key(&addr) {
        return Some((addr, AggFunc::Sum));
    }
    if !matches!(addr, CellAddr::Main { .. }) {
        return None;
    }
    // On a data cell: the right-margin key column that governs it. Prefer a
    // column that carries a directive; otherwise fall back to the first
    // right-margin column (the design's `]A` totals column), so the picker
    // is reachable even on a sheet whose keys are all still blank.
    let mc = grid.main_cols();
    let mut fallback: Option<(CellAddr, AggFunc)> = None;
    for col in 0..MARGIN_COLS {
        let global_col = MARGIN_COLS + mc + col;
        let key_addr = CellAddr::Header {
            row: (HEADER_ROWS - 1) as u32,
            col: crate::grid::ColumnAddr::Right(col),
        };
        if let Some(func) = right_col_agg_func(grid, global_col) {
            return Some((key_addr, func));
        }
        if fallback.is_none() && col == 0 {
            fallback = Some((key_addr, AggFunc::Sum));
        }
    }
    fallback
}

/// Whether `addr` is one of the design's always-offered aggregate key cells
/// (blank or not): the `]?~1` right-margin header band and the `[A_1` footer
/// corner. Mirrors `gui::agg_picker::is_always_agg_key_cell`; kept here so
/// the shared resolver stays backend-agnostic.
pub fn addr_is_always_agg_key(addr: &CellAddr) -> bool {
    match addr {
        CellAddr::Header { col, .. } => matches!(col, crate::grid::ColumnAddr::Right(_)),
        // The whole `[A_n` footer column is the aggregate **key column**:
        // `_1` may hold a label ("Grand"), `_2`/`_3`/`_4` hold TOTAL/MAX/MIN
        // (see docs/tests/subtotal.corro). Every row of it is a key, blank or
        // not — `ods::footer_row_agg_func` reads a directive from any footer
        // row in this column.
        CellAddr::Footer { col, .. } => matches!(
            col,
            crate::grid::ColumnAddr::Left(c) if *c == MARGIN_COLS - 1
        ),
        _ => false,
    }
}

/// Picker index matching the cell's current directive, so opening on a
/// `==MAX` cell highlights MAX. Falls back to 0 (TOTAL) for bare/legacy
/// labels and non-aggregate text.
pub fn agg_choice_index_for_func(func: AggFunc) -> usize {
    match func {
        AggFunc::Sum => 0,
        AggFunc::Max => 1,
        AggFunc::Min => 2,
        AggFunc::Mean => 3,
        AggFunc::Count => 4,
        AggFunc::Median => 5,
    }
}


// ---------------------------------------------------------------------------
// Constants
// ---------------------------------------------------------------------------

#[cfg(test)]
mod agg_choice_tests {
    use super::*;
    use crate::grid::{CellAddr, ColumnAddr, HEADER_ROWS, MARGIN_COLS};

    #[test]
    fn choices_and_rows_are_consistent() {
        let rows = agg_labelled_choices();
        assert_eq!(rows.len(), AGG_CHOICES.len());
        assert_eq!(rows[0], "1: TOTAL");
        assert_eq!(rows[5], "6: MEDIAN");
        for (idx, row) in rows.iter().enumerate() {
            assert_eq!(row, &agg_choice_row(idx).unwrap());
            let label = agg_choice_label(idx).unwrap();
            assert!(row.ends_with(label), "{row} must end with {label}");
        }
        assert_eq!(agg_choice_row(AGG_CHOICES.len()), None);
        assert_eq!(agg_choice_label(AGG_CHOICES.len()), None);
        assert_eq!(agg_choice_directive(AGG_CHOICES.len()), None);
    }

    #[test]
    fn digits_and_steps_clamp_to_the_choice_range() {
        assert_eq!(agg_choice_index_for_digit('1'), Some(0));
        assert_eq!(agg_choice_index_for_digit('6'), Some(5));
        assert_eq!(agg_choice_index_for_digit('7'), Some(6));
        assert_eq!(agg_choice_index_for_digit('8'), None);
        assert_eq!(agg_choice_index_for_digit('0'), None);
        assert_eq!(agg_step_index(0, -5), 0);
        assert_eq!(agg_step_index(0, 99), AGG_CHOICES.len() - 1);
    }

    /// Every *aggregate* directive the picker writes is accepted by the
    /// margin parser (the single source of truth for what a margin key
    /// means), and uses the `==` prefix that keeps it distinct from a
    /// spreadsheet formula. The canned column template (`=A*B -- AB`) is
    /// deliberately not an aggregate, so it is exempt.
    #[test]
    fn every_directive_is_a_recognised_margin_key() {
        for (label, directive) in AGG_CHOICES {
            if crate::ui_core::is_template_choice_directive(directive) {
                assert!(
                    crate::ops::margin_key_agg_func(directive).is_none(),
                    "{label}: the template must not parse as an aggregate"
                );
                continue;
            }
            assert!(
                crate::ops::margin_key_agg_func(directive).is_some(),
                "{label}: {directive} must parse as an aggregate directive"
            );
            // The `==` prefix keeps it distinct from a spreadsheet formula.
            assert!(directive.starts_with("=="), "{directive} must use `==`");
        }
    }

    #[test]
    fn key_predicate_matches_only_the_margin_key_bands() {
        let key_col = MARGIN_COLS - 1;
        assert!(addr_is_margin_agg_key(&CellAddr::Left {
            col: key_col,
            row: 2
        }));
        assert!(addr_is_margin_agg_key(&CellAddr::Footer {
            row: 0,
            col: ColumnAddr::Left(key_col)
        }));
        assert!(addr_is_margin_agg_key(&CellAddr::Header {
            row: (HEADER_ROWS - 1) as u32,
            col: ColumnAddr::Right(0)
        }));
        // The right-margin *key* is its header corner, not its body cells.
        assert!(addr_is_margin_agg_key(&CellAddr::Header {
            row: (HEADER_ROWS - 1) as u32,
            col: ColumnAddr::Right(0)
        }));
        assert!(
            !addr_is_margin_agg_key(&CellAddr::Right { col: 0, row: 0 }),
            "a right-margin body cell holds the computed total, not a key"
        );
        // A MAIN column's header (`A~1`) is a column label, not a key:
        // accepting it made the picker open on any header cell whose text
        // happened to read TOTAL/MAX.
        assert!(
            !addr_is_margin_agg_key(&CellAddr::Header {
                row: (HEADER_ROWS - 1) as u32,
                col: ColumnAddr::Main(0)
            }),
            "main-column headers are never aggregate keys"
        );
        // Likewise a footer under a main column is a value, not the `[A_1` key.
        assert!(
            !addr_is_margin_agg_key(&CellAddr::Footer {
                row: 0,
                col: ColumnAddr::Main(0)
            }),
            "only the left-margin footer column is the key"
        );
        assert!(
            !addr_is_margin_agg_key(&CellAddr::Footer {
                row: 0,
                col: ColumnAddr::Left(0)
            }),
            "only the last left-margin column is the key"
        );
        // Main body and non-key margin columns are not keys.
        assert!(!addr_is_margin_agg_key(&CellAddr::Main { row: 0, col: 0 }));
        assert!(!addr_is_margin_agg_key(&CellAddr::Left { col: 0, row: 0 }));
    }

    #[test]
    fn func_index_matches_the_choice_order() {
        assert_eq!(agg_choice_index_for_func(AggFunc::Sum), 0);
        assert_eq!(agg_choice_index_for_func(AggFunc::Max), 1);
        assert_eq!(agg_choice_index_for_func(AggFunc::Mean), 3);
        assert_eq!(agg_choice_index_for_func(AggFunc::Median), 5);
    }
}

/// Number of blank (non-content) footer rows to show below the last content row.
pub const NAV_BLANK_ROWS: usize = 2;

/// Number of blank (non-content) right-margin columns to show to the right of
/// the last content column.
pub const NAV_BLANK_COLS: usize = 2;

/// Whether a main column's header cell carries a visible label.
///
/// Any non-empty header text counts, not only a formula "template": the user
/// must see e.g. a Column D header even when every data cell is blank.
pub fn header_template_applies(grid: &crate::grid::GridBox, main_col: usize) -> bool {
    grid.get(&CellAddr::Header {
        row: (HEADER_ROWS - 1) as u32,
        col: crate::grid::ColumnAddr::Main(main_col as u32),
    })
    .as_deref()
    .is_some()
}

/// Whether a main row's left-margin key cell holds a formula (the per-row
/// template marker). Such a row is "content" for trailing-blank counting:
/// the template generates visible values even while the data cells are blank.
pub fn left_margin_template_applies(grid: &crate::grid::GridBox, main_row: usize) -> bool {
    grid.get(&CellAddr::Left {
        col: MARGIN_COLS - 1,
        row: main_row as u32,
    })
    .as_deref()
    .is_some_and(crate::formula::is_formula)
}

/// Count trailing blank main columns (a column is non-blank when it has any
/// content, a header label, or a right-margin aggregate key).
///
/// Single source of truth for the navigation/export trailing-blank rule:
/// the ratatui reference and both GUIs count them the same way, so the grid
/// grows at the same point everywhere.
pub fn trailing_blank_main_cols(grid: &crate::grid::GridBox) -> usize {
    let lm = MARGIN_COLS;
    let mc = grid.main_cols();
    match (0..mc).rev().find(|&c| {
        grid.logical_col_has_content(lm + c)
            || header_template_applies(grid, c)
            || crate::agg::helpers::right_col_agg_func(grid, lm + c).is_some()
    }) {
        None => mc,
        Some(last) => mc.saturating_sub(last + 1),
    }
}

/// Count trailing blank main rows (a row is non-blank when it has any content
/// or its left-margin key holds a row template).
pub fn trailing_blank_main_rows(grid: &crate::grid::GridBox) -> usize {
    let hr = HEADER_ROWS;
    let mr = grid.main_rows();
    match (0..mr)
        .rev()
        .find(|&r| grid.logical_row_has_content(hr + r) || left_margin_template_applies(grid, r))
    {
        None => mr,
        Some(last) => mr.saturating_sub(last + 1),
    }
}

/// Grow the grid when the cursor sits on the last main row or column and
/// trailing blanks are below the navigation threshold.
///
/// Both the GUI and pancurses backends call this before updating the cursor
/// position so the grid extends naturally as the user navigates into the
/// trailing blank area. Growth is ephemeral (never logged) — matching
/// ratatui's `move_cursor_one_row_vertical` / `move_cursor_one_col_horizontal`.
pub fn grow_grid_for_cursor(grid: &mut crate::grid::GridBox, cursor_row: usize, cursor_col: usize) {
    let hr = HEADER_ROWS;
    let lm = MARGIN_COLS;
    let mr = grid.main_rows();
    let mc = grid.main_cols();
    if cursor_row == hr + mr.saturating_sub(1) && trailing_blank_main_rows(grid) < NAV_BLANK_ROWS {
        grid.grow_main_row_at_bottom();
    }
    if cursor_col == lm + mc.saturating_sub(1) && trailing_blank_main_cols(grid) < NAV_BLANK_COLS {
        grid.grow_main_col_at_right();
    }
}

/// One selection-extension (Shift+arrow) step, as `(row, col)`, mirroring the
/// ratatui reference exactly.
///
/// Unlike plain navigation ([`grow_grid_for_cursor`], which only grows while
/// trailing blanks are below the navigation threshold), an extending selection
/// **always grows** at the bottom/right edge of the main area, so it can never
/// walk out of the body into the footer rows or the right margin. At the
/// top/left edge the step is refused for the same reason (no header/left-margin
/// entry), and a step that is not a straight move is a no-op.
///
/// This is the shared rule for the GUI/pancurses backends; keeping it next to
/// the ratatui reference (and locking it with an equivalence test) is what
/// stops the two from drifting.
pub fn grow_grid_for_selection_edge(
    grid: &mut crate::grid::GridBox,
    cursor_row: usize,
    cursor_col: usize,
    dr: isize,
    dc: isize,
) -> (usize, usize) {
    let hr = HEADER_ROWS;
    let lm = MARGIN_COLS;
    let mut row = cursor_row;
    let mut col = cursor_col;
    if dc < 0 {
        // Stay inside the body: no left-margin entry.
        if col > lm {
            col = col.saturating_sub(1);
            let mut c = crate::grid::SheetCursor { row, col };
            c.clamp(grid);
            return (c.row, c.col);
        }
        return (row, col);
    }
    if dc > 0 {
        // At the last main column, grow instead of stepping into the right
        // margin (unconditional, unlike plain navigation).
        let mc = grid.main_cols();
        if col < lm + mc.saturating_sub(1) {
            col = col.saturating_add(1);
        } else {
            grid.grow_main_col_at_right();
            col = col.saturating_add(1);
        }
    } else if dr < 0 {
        // Stay inside the body: no header entry.
        if row > hr {
            row = row.saturating_sub(1);
            let mut c = crate::grid::SheetCursor { row, col };
            c.clamp(grid);
            return (c.row, c.col);
        }
        return (row, col);
    } else if dr > 0 {
        // At the last main row, grow instead of stepping into the footer.
        let mr = grid.main_rows();
        if row < hr + mr.saturating_sub(1) {
            row = row.saturating_add(1);
        } else {
            grid.grow_main_row_at_bottom();
            row = row.saturating_add(1);
        }
    }
    let mut cursor = crate::grid::SheetCursor { row, col };
    cursor.clamp(grid);
    grid.ensure_extent_for_cursor(cursor.row, cursor.col);
    (cursor.row, cursor.col)
}

/// Anchor↔cursor span selecting the whole main-body **row** `logical_row`,
/// i.e. every main column of that row.
///
/// This is the shared rule behind "select this row": ratatui's `r` command
/// ([`crate::ui`]'s `expand_selection_to_rows`) and a GUI click on the row
/// gutter both go through it, so the two can never disagree about which cells
/// a selected row covers. `None` when the sheet has no main columns.
///
/// The return value is `(anchor, cursor)` in that order: the anchor at the
/// leftmost main column, the cursor at the rightmost — the same span ratatui
/// renders. The caller decides which row (ratatui clamps its body cursor; a
/// gutter click passes the clicked label's row verbatim).
pub fn main_row_selection_span(
    grid: &crate::grid::GridBox,
    logical_row: usize,
) -> Option<(SheetCursor, SheetCursor)> {
    let lm = MARGIN_COLS;
    let mc = grid.main_cols();
    if mc == 0 {
        return None;
    }
    Some((
        SheetCursor {
            row: logical_row,
            col: lm,
        },
        SheetCursor {
            row: logical_row,
            col: lm + mc - 1,
        },
    ))
}

/// Anchor↔cursor span selecting the whole main-body **column** `global_col`,
/// i.e. every main row of that column.
///
/// Twin of [`main_row_selection_span`] for the column header. `None` when the
/// sheet has no main rows.
pub fn main_col_selection_span(
    grid: &crate::grid::GridBox,
    global_col: usize,
) -> Option<(SheetCursor, SheetCursor)> {
    let hr = HEADER_ROWS;
    let mr = grid.main_rows();
    if mr == 0 {
        return None;
    }
    Some((
        SheetCursor {
            row: hr,
            col: global_col,
        },
        SheetCursor {
            row: hr + mr - 1,
            col: global_col,
        },
    ))
}

/// Width reserved for the row-label gutter on the left side of the grid
/// (enough for `~N`, ` N`, `_N` with a little padding).
pub const ROW_LABEL_CHARS: usize = 5;

// ---------------------------------------------------------------------------
// Inter-column trailing type
// ---------------------------------------------------------------------------

/// Describes what separator/gap should be drawn after a column in the grid
/// viewport.
#[derive(Clone, Copy, Debug, Eq, PartialEq)]
pub enum InterColumnTrailing {
    /// This is the last visible column in the row — no separator.
    EndOfVisibleRow,
    /// A single ASCII space between adjacent main columns.
    AsciiSpace,
    /// A vertical pipe (`│`) followed by a space, used at the boundary
    /// between the left margin and the main region (or main/right-margin).
    PipeAndSpace,
}

// ---------------------------------------------------------------------------
// Viewport helpers
// ---------------------------------------------------------------------------

/// Return the range `(lo, hi)` of **main** (0-based main-relative) columns
/// that form the “stable main column window” for the current cursor.
///
/// The range always starts at 0 (the first main column) so that columns
/// between the left-margin anchor and the cursor are never skipped.
/// `hi` extends at least to the cursor's main column.
pub fn main_col_window(state: &SheetState, cursor: SheetCursor) -> (u32, u32) {
    let g = &state.grid;
    let lm = MARGIN_COLS;
    let mc = g.main_cols();
    if mc == 0 {
        return (0, 0);
    }
    let mc_u32 = mc as u32;

    // Determine the column range from content columns and cursor position.
    let cursor_main_col = if cursor.col < lm {
        0u32
    } else if cursor.col < lm + mc {
        (cursor.col - lm) as u32
    } else {
        mc_u32.saturating_sub(1)
    };

    let mut lo = mc_u32;
    let mut hi = 0u32;

    for c in 0..mc_u32 {
        if g.logical_col_has_content(lm + c as usize) {
            lo = lo.min(c);
            hi = hi.max(c);
        }
    }
    if lo <= hi {
        lo = lo.saturating_sub(1);
        hi = (hi + 1).min(mc_u32.saturating_sub(1));
    } else {
        lo = 0;
        hi = 0;
    }
    // Ensure the cursor column is within the window
    if cursor_main_col > hi {
        hi = cursor_main_col;
    }
    if cursor_main_col < lo {
        lo = 0;
    }

    (lo, hi)
}

/// Return the **right-margin-relative** index of the last non-blank right
/// margin column, or `None` if every right-margin column is empty.
///
/// This only considers cells on **main rows** (the margin columns that sit
/// alongside the main region). Header/footer right-margin cells are **not**
/// counted here.
pub fn right_nonblank_end(state: &SheetState) -> Option<usize> {
    let g = &state.grid;
    let lm = MARGIN_COLS;
    let mc = g.main_cols();
    let right_start = lm + mc;
    // Walk right margin columns from the outermost inward.
    for i in (0..MARGIN_COLS).rev() {
        let global_col = right_start + i;
        if g.logical_col_has_content(global_col) {
            return Some(i);
        }
    }
    None
}

/// Determine what kind of trailing separator to draw after the column at
/// viewport position `vp_index` (with global column index `global_col`).
pub fn inter_column_trailing_after_data_cell(
    vp_index: usize,
    global_col: usize,
    col_ixs: &[usize],
    lm: usize,
    mc: usize,
    show_right_divider: bool,
) -> InterColumnTrailing {
    // Last visible column → no trailing separator.
    if vp_index + 1 >= col_ixs.len() {
        return InterColumnTrailing::EndOfVisibleRow;
    }

    let next = col_ixs[vp_index + 1];

    // Boundary between left margin and main region: show pipe.
    if global_col == lm.saturating_sub(1) && lm > 0 && next == lm {
        return InterColumnTrailing::PipeAndSpace;
    }

    // Boundary between main and right margin region: show pipe if the
    // divider is requested.
    if global_col == lm + mc - 1 && show_right_divider && next == lm + mc {
        return InterColumnTrailing::PipeAndSpace;
    }

    // Default: single space between adjacent columns.
    InterColumnTrailing::AsciiSpace
}

// ---------------------------------------------------------------------------
// Display helpers
// ---------------------------------------------------------------------------

/// Numeric value of a cell's *display* text.
///
/// Accepts plain decimals, and the rational literals the evaluator emits for
/// exact results (`"1/3"`, `"-2/7"` — see `rational_to_formula_literal`).
/// Without the rational case every number format silently no-ops on a formula
/// whose exact value is not a terminating decimal: `=2/6` displays as `1/3`,
/// which does not parse as `f64`, so Fixed/Currency/Decimal left it alone.
fn display_text_value(text: &str) -> Option<f64> {
    let t = text.trim();
    if let Ok(v) = t.parse::<f64>() {
        return Some(v);
    }
    let (num, den) = t.split_once('/')?;
    let num: f64 = num.trim().parse().ok()?;
    let den: f64 = den.trim().parse().ok()?;
    // A zero denominator is not a number; leave the text untouched.
    (den != 0.0).then(|| num / den)
}

/// Apply cell-level formatting (number format, alignment heuristics) to the
/// given display `text` and return the formatted string.
pub fn format_cell_display(grid: &Grid, addr: &CellAddr, text: String) -> String {
    let fmt = grid.format_for_addr(addr);
    match fmt.number {
        // Generic decimal: the documented meaning of this format — a plain
        // decimal (with the evaluator's ~10 significant digits, and scientific
        // notation for extremes) rather than the exact rational the cell shows
        // by default.
        Some(NumberFormat::DecimalGeneric) => {
            let t = text.trim();
            // The evaluator already renders extreme magnitudes in scientific
            // form, which `f64` cannot even hold (`1e-999` parses to `0.0`);
            // converting those would destroy the value, so keep them as-is.
            if t.contains('e') || t.contains('E') {
                return text;
            }
            match display_text_value(&text) {
                Some(v) if v.is_finite() => crate::formula::format_decimal_generic(v),
                _ => text,
            }
        },
        Some(NumberFormat::Fixed { decimals }) => {
            match display_text_value(&text) {
                Some(v) if v.is_finite() => {
                    format!("{:.decimals$}", v, decimals = decimals)
                }
                Some(_) => {
                    // Overflow to infinity — try scientific notation.
                    if let Some(sci) = exponential_numeric_display(text.trim(), 20) {
                        sci
                    } else {
                        text
                    }
                }
                // Not numeric — a text cell, an error, …
                None => text,
            }
        }
        Some(NumberFormat::Currency { decimals }) => {
            match display_text_value(&text) {
                Some(v) if v.is_finite() => {
                    let sign = if v < 0.0 { "-" } else { "" };
                    format!("{}{:.decimals$}", sign, v.abs(), decimals = decimals)
                }
                _ => text,
            }
        }
        Some(NumberFormat::Rational) | None => text,
    }
}

/// Normalise whitespace for inline (single-line) display: collapse runs of
/// whitespace into a single space, trim leading/trailing whitespace, and
/// replace newlines/carriage-returns with spaces.
/// Insert `text` into `buffer` at char index `caret` (which must be a char
/// index, never a byte offset), returning the caret after the insertion.
///
/// The multi-char counterpart of `gui::text_edit::insert_char`, shared so the
/// ratatui reference, the GUIs and the special-character splice all insert
/// at a caret the same way and multibyte text can never split a codepoint.
pub fn insert_str_at_char(buffer: &mut String, caret: usize, text: &str) -> usize {
    let at = caret.min(buffer.chars().count());
    let byte = buffer
        .char_indices()
        .nth(at)
        .map(|(b, _)| b)
        .unwrap_or(buffer.len());
    buffer.insert_str(byte, text);
    at + text.chars().count()
}

pub fn normalize_inline_text(text: &str) -> String {    let mut out = String::with_capacity(text.len());
    let mut prev_was_space = false;
    for ch in text.chars() {
        if ch.is_whitespace() {
            if !prev_was_space {
                out.push(' ');
                prev_was_space = true;
            }
        } else {
            out.push(ch);
            prev_was_space = false;
        }
    }
    if out.ends_with(' ') {
        out.pop();
    }
    out
}

/// If the stored value is a plain literal (not a formula), return its
/// display width in monospace columns based on the raw string.  For formula
/// cells this returns `None` so the caller falls back to
/// [`normalize_inline_text`] on the evaluated result.
pub fn measured_width_text_for_stored_literal(raw: &str) -> Option<String> {
    if raw.starts_with('=') {
        return None;
    }
    let normalised = normalize_inline_text(raw);
    if normalised.is_empty() {
        None
    } else {
        Some(normalised)
    }
}

/// Determine the effective alignment for a cell based on its formatting and
/// formatted display text.
pub fn effective_cell_align(grid: &Grid, addr: &CellAddr, formatted: &str) -> Option<TextAlign> {
    let fmt = grid.format_for_addr(addr);
    match fmt.align {
        Some(TextAlign::Default) | None => {
            if formatted.trim().parse::<f64>().is_ok() {
                Some(TextAlign::Right)
            } else if formatted.starts_with('=') {
                Some(TextAlign::Left)
            } else {
                None
            }
        }
        Some(align) => Some(align),
    }
}

/// Check whether truncating `text` to `width` monospace columns would hide a
/// decimal point (i.e. the text contains a `.` beyond the truncation point).
pub fn would_ellipsis_hide_decimal_point(text: &str, width: usize) -> bool {
    use unicode_width::UnicodeWidthChar;
    use unicode_width::UnicodeWidthStr;
    if width == 0 {
        return false;
    }
    let t = text.trim();
    let w = t.width();
    if w <= width {
        return false;
    }
    let mut col = 0usize;
    for ch in t.chars() {
        if ch == '.' && col >= width {
            return true;
        }
        col += UnicodeWidthChar::width(ch).unwrap_or(1);
    }
    false
}

/// Try to render a numeric string in exponential (scientific) notation so it
/// fits within `width` monospace columns.  Returns `None` if the input is not
/// numeric or cannot be shortened usefully.
pub fn exponential_numeric_display(text: &str, width: usize) -> Option<String> {
    use unicode_width::UnicodeWidthChar;
    use unicode_width::UnicodeWidthStr;

    let t = text.trim();
    if t.is_empty() || width < 4 {
        return None;
    }

    // Try f64 parsing first.
    if let Ok(v) = t.parse::<f64>() {
        if v.is_finite() {
            let sci = format!("{:e}", v);
            if sci.width() <= width {
                return Some(sci);
            }
            // Try to compact the mantissa.
            let mut parts = sci.splitn(2, 'e');
            let mantissa = parts.next()?;
            let exponent = parts.next()?;
            let exp_str = format!("e{}", exponent);
            let exp_w = exp_str.width();
            let max_mantissa_w = width.saturating_sub(exp_w).max(1);
            let mantissa_compact = if mantissa.width() > max_mantissa_w {
                let target = max_mantissa_w;
                let mut out = String::with_capacity(target);
                let mut col = 0usize;
                for ch in mantissa.chars() {
                    let w = UnicodeWidthChar::width(ch).unwrap_or(1);
                    if col + w > target { break; }
                    out.push(ch);
                    col += w;
                }
                out
            } else {
                mantissa.to_string()
            };
            let result = format!("{}{}", mantissa_compact, exp_str);
            if result.width() <= width {
                return Some(result);
            }
        }
    }

    // For numbers that overflow f64 (too large), manually create scientific
    // notation from the decimal string representation.
    let digits: String = t.chars().filter(|c| *c == '-' || c.is_ascii_digit()).collect();
    if digits.is_empty() || digits == "-" {
        return None;
    }
    // Count trailing zeros to guess the magnitude.
    let trimmed = digits.trim_start_matches('-');
    let non_zero = trimmed.trim_end_matches('0');
    let trailing_zeros = trimmed.len().saturating_sub(non_zero.len());
    let significant: &str = if non_zero.is_empty() { "0" } else { non_zero };

    if trailing_zeros > 0 && !significant.is_empty() && significant != "0" {
        let _sign = if digits.starts_with('-') { "-" } else { "" };
        // Format as: first digit + . + remaining significant digits + e + exponent
        let mut mantissa = String::with_capacity(significant.len() + 2);
        mantissa.push(significant.chars().next()?);
        if significant.len() > 1 {
            mantissa.push('.');
            mantissa.push_str(&significant[1..]);
        }
        let exponent = significant.len() - 1 + trailing_zeros;
        let result = format!("{mantissa}e{exponent}");
        if result.width() <= width {
            return Some(result);
        }
        // Try shortening mantissa.
        if mantissa.len() > 2 {
            mantissa.truncate(2);
            let result = format!("{mantissa}e{exponent}");
            if result.width() <= width {
                return Some(result);
            }
        }
    }

    None
}

/// Like [`exponential_numeric_display`] but accepts an optional rational
/// value hint to guide formatting.
pub fn exponential_numeric_display_with_hint(
    text: &str,
    width: usize,
    hint: Option<f64>,
) -> Option<String> {
    // If direct text parsing fails, try the hint value.
    if text.parse::<f64>().ok().filter(|v| v.is_finite()).is_none() {
        if let Some(hv) = hint.filter(|v| v.is_finite()) {
            return exponential_numeric_display(&hv.to_string(), width);
        }
    }
    exponential_numeric_display(text, width)
}

/// Try to shrink a numeric display string so it fits within `width` monospace
/// columns by rounding decimal places or switching to a shorter format.
pub fn shrink_numeric_display(text: &str, width: usize) -> Option<String> {
    use unicode_width::UnicodeWidthStr;

    let t = text.trim();
    if t.is_empty() || width < 2 {
        return None;
    }
    if t.width() <= width {
        return Some(t.to_string());
    }

    // Complex number: "a+bi" — try shrinking real part.
    if let Some(plus_idx) = t.rfind('+').or_else(|| t.find('-').filter(|&i| i > 0)) {
        if t.ends_with('i') {
            let real_part = &t[..plus_idx];
            let imag_part = &t[plus_idx..];
            let real_shrunk =
                shrink_numeric_display(real_part, width.saturating_sub(imag_part.width()))?;
            let result = format!("{}{}", real_shrunk, imag_part);
            if result.width() <= width {
                return Some(result);
            }
        }
    }

    if let Some(sci) = exponential_numeric_display(t, width) {
        return Some(sci);
    }

    if let Some(_dot_pos) = t.find('.') {
        let trimmed = t.trim_end_matches('0');
        if trimmed != t && trimmed.width() <= width {
            return Some(trimmed.to_string());
        }
    }

    None
}

/// Truncate `text` to fit within `width` monospace columns, appending `…`
/// when truncation occurs.
pub fn truncate_with_ellipsis(text: &str, width: usize) -> String {
    use unicode_width::UnicodeWidthChar;
    use unicode_width::UnicodeWidthStr;
    if width == 0 {
        return String::new();
    }
    if text.width() <= width {
        return text.to_string();
    }
    let target = width.saturating_sub(1).max(0);
    let mut out = String::with_capacity(width);
    let mut col = 0usize;
    for ch in text.chars() {
        let w = UnicodeWidthChar::width(ch).unwrap_or(1);
        if col + w > target {
            break;
        }
        out.push(ch);
        col += w;
    }
    out.push('…');
    out
}

/// Pad or truncate `text` so it occupies exactly `width` monospace columns,
/// respecting the given alignment.  Returns the display string (pre-padded /
/// post-padded with spaces).
pub fn align_cell_display(text: String, width: usize, align: Option<TextAlign>) -> String {
    use unicode_width::UnicodeWidthStr;
    if width == 0 {
        return String::new();
    }
    let w = text.width();
    if w > width {
        return truncate_with_ellipsis(&text, width);
    }
    let pad = width.saturating_sub(w);
    match align {
        Some(TextAlign::Left) | None => {
            format!("{}{}", text, " ".repeat(pad))
        }
        Some(TextAlign::Right) => {
            format!("{}{}", " ".repeat(pad), text)
        }
        Some(TextAlign::Center) => {
            let left = pad / 2;
            let right = pad - left;
            format!("{}{}{}", " ".repeat(left), text, " ".repeat(right))
        }
        Some(TextAlign::Default) => {
            format!("{}{}", text, " ".repeat(pad))
        }
    }
}

/// Split `text` at a unicode-width boundary, returning the prefix that fits
/// within `width` columns and the remaining suffix.
pub fn take_display_prefix(text: &str, width: usize) -> (String, String) {
    use unicode_width::UnicodeWidthChar;
    if width == 0 {
        return (String::new(), text.to_string());
    }
    let mut col = 0usize;
    let mut split_idx = text.len();
    for (i, ch) in text.char_indices() {
        let w = UnicodeWidthChar::width(ch).unwrap_or(1);
        if col + w > width {
            split_idx = i;
            break;
        }
        col += w;
    }
    let (pre, suf) = text.split_at(split_idx);
    (pre.to_string(), suf.to_string())
}

/// Compute the rendered width (in monospace columns) needed to display the
/// widest non-empty cell in the given global column, including a one-character
/// padding gap.  Returns `None` if the column has no content at all.
///
/// This mirrors `App::rendered_width_for_column` for use outside the ratatui
/// backend (notably the pancurses backend).
pub fn rendered_width_for_column(grid: &Grid, global_col: usize) -> Option<usize> {
    use unicode_width::UnicodeWidthStr;

    let mut maxw = 0usize;
    let mut saw_content = false;
    let main_cols = grid.main_cols();

    for (addr, _) in grid.iter_nonempty() {
        match &addr {
            CellAddr::Header { col, .. } | CellAddr::Footer { col, .. }
                if col.to_global(main_cols) == global_col =>
            {
                let mut measured = None;
                if let Some(raw) = grid.get(&addr) {
                    measured = measured_width_text_for_stored_literal(&raw);
                }
                let val = measured.unwrap_or_else(||
                    normalize_inline_text(&cell_effective_display(grid, &addr)));
                if !val.is_empty() {
                    saw_content = true;
                    maxw = maxw.max(val.width() + 1);
                }
            }
            _ => {}
        }
    }

    for r in 0..grid.main_rows() {
        if global_col < MARGIN_COLS {
            let addr = CellAddr::Left { col: global_col, row: r as u32 };
            let mut measured = None;
            if let Some(raw) = grid.get(&addr) {
                measured = measured_width_text_for_stored_literal(&raw);
            }
            let val = measured.unwrap_or_else(||
                normalize_inline_text(&cell_effective_display(grid, &addr)));
            if !val.is_empty() {
                saw_content = true;
                maxw = maxw.max(val.width() + 1);
            }
        } else if global_col < MARGIN_COLS + main_cols {
            let addr = CellAddr::Main { row: r as u32, col: (global_col - MARGIN_COLS) as u32 };
            let mut measured = None;
            if let Some(raw) = grid.get(&addr) {
                measured = measured_width_text_for_stored_literal(&raw);
            }
            let val = measured.unwrap_or_else(||
                normalize_inline_text(&cell_effective_display(grid, &addr)));
            if !val.is_empty() {
                saw_content = true;
                maxw = maxw.max(val.width() + 1);
            }
        } else {
            let addr = CellAddr::Right { col: global_col - MARGIN_COLS - main_cols, row: r as u32 };
            let mut measured = None;
            if let Some(raw) = grid.get(&addr) {
                measured = measured_width_text_for_stored_literal(&raw);
            }
            let val = measured.unwrap_or_else(||
                normalize_inline_text(&cell_effective_display(grid, &addr)));
            if !val.is_empty() {
                saw_content = true;
                maxw = maxw.max(val.width() + 1);
            }
        }
    }

    saw_content.then_some(maxw.max(4))
}

// ── Viewport functions (shared by ratatui and pancurses backends) ─────────

/// The main (body) columns to display, the closing margin, and -- when the
/// cursor is in the left margin -- that margin.
///
/// The body is `MARGIN_COLS .. MARGIN_COLS + main_cols` and the right margin
/// follows it. The GUI lays the sheet out in order from the body's first
/// column, sized in pixels -- not in the terminal's `visible_col_indices`,
/// whose 702-wide left margin can take the whole window.
///
/// The left margin (`[A`, `[B`, ...) sits directly before the body, so it is
/// shown only when the cursor is in it: a sheet that always reserved 702
/// columns for it would never show any data. With the cursor there, one
/// column of it is displayed so the cell being selected is visible.
pub fn visible_main_col_indices(
    state: &mut SheetState,
    extent_cols: usize,
    viewport_cols: usize,
    cursor: SheetCursor,
    prev_start: usize,
) -> Vec<usize> {
    let lm = MARGIN_COLS;
    let extent_cols = extent_cols.max(1);
    // Grow the body so the viewport is body rather than right-margin filler.
    while state.grid.main_cols() < extent_cols {
        state.grid.grow_main_col_at_right();
    }
    let mc = state.grid.main_cols();
    let viewport_cols = viewport_cols.max(1).min(mc);
    let max_start = mc.saturating_sub(viewport_cols);
    let start = prev_start.min(max_start);
    let end = (start + viewport_cols).min(mc);
    let mut out: Vec<usize> = (start..end).map(|c| lm + c).collect();
    // Whatever width the viewport has left is the right margin.
    out.extend((0..viewport_cols.saturating_sub(out.len())).map(|i| lm + mc + i));
    // The left margin belongs on screen only while the cursor is in it: it is
    // 702 columns wide, so reserving it always would hide the data. Show the
    // cursor's column of it plus whatever still fits: one column for the
    // cursor, then as many of its neighbours to the right as the window has
    // room for after giving the body back the rest.
    if cursor.col < lm {
        // One column of the margin (the cursor's) at least, and no more of the
        // margin than the body can give up while keeping one body column.
        let room = viewport_cols.saturating_sub(1).max(1);
        let lo = lm.saturating_sub(room).min(cursor.col);
        let left: Vec<usize> = (lo..lm).collect();
        let shown = left.len();
        // Keep the left margin's columns and drop the same number from the
        // end of the body list, so the total stays within the viewport.
        // One displayed margin column replaces one body column: the body
        // list loses exactly what the margin adds.
        let keep_body = out.len().saturating_sub(shown).max(1);
        out.truncate(keep_body);
        let mut left = left;
        left.extend(out.drain(..));
        out = left;
    }
    out
}

/// The rows to display, starting at the body.
///
/// `visible_row_indices` is the terminal's row list: it also pads a window
/// with rows from the *header* band (999_999_999 of them) above the cursor, so
/// a short body is pushed out of the window. The GUI sizes its viewport in
/// pixels, so it gets the body window anchored on the cursor, the footer band
/// under it, and -- where the body is too short to fill the window -- header
/// rows above it for context (the body never grows here; see
/// `recompute_viewport` for the extent rule).
///
/// `rows` is the viewport height in rows.
pub fn visible_main_row_indices(
    _state: &mut SheetState,
    cursor: SheetCursor,
    main_rows: usize,
    rows: usize,
    prev_start: usize,
) -> (Vec<usize>, usize) {
    let hr = HEADER_ROWS;
    let mr = main_rows.max(1);
    let rows = rows.max(1);
    // The body window: everything that fits, scrolled to keep the cursor.
    let win = rows.min(mr).max(1);
    let cursor_main = if cursor.row >= hr && cursor.row < hr + mr {
        cursor.row - hr
    } else if cursor.row < hr {
        0
    } else {
        mr - 1
    };
    let max_start = mr.saturating_sub(win);
    let mut start = prev_start.min(max_start);
    if cursor_main < start {
        start = cursor_main;
    } else if cursor_main >= start + win {
        start = cursor_main + 1 - win;
    }
    let end = (start + win).min(mr);

    let mut out: Vec<usize> = (start..end).map(|r| hr + r).collect();
    // The footer band under the body, as many rows as the viewport has left.
    let footer_rows = rows.saturating_sub(out.len());
    out.extend((0..footer_rows).map(|i| hr + mr + i));
    // Anything still left over (a body shorter than the window) is header
    // context above it.
    let header_rows = rows.saturating_sub(out.len());
    let header: Vec<usize> = (0..header_rows.min(hr)).map(|i| hr - 1 - i).collect();
    (header.into_iter().rev().chain(out).collect(), start)
}

/// The footer rows (counting from the first footer row) a "whole list"
/// request to [`visible_row_indices`] is allowed to name.
///
/// BOTH bands are ~1e9 (`HEADER_ROWS = FOOTER_ROWS = 999_999_999`), so a
/// request that is not a viewport -- the one caller is
/// `cursor_display_row_index`, which wants every row the list can hold -- would
/// otherwise name a footer row per unit of `dim`. What it actually needs is the
/// footer rows a window can return around a cursor: the cursor window (a
/// handful) and at most one screen of rows below it. A real viewport's `dim` is
/// far below this, so renderers get exactly the rows they always did.
pub const DEFAULT_VIEWPORT_ROWS: usize = 1_000;

pub fn visible_row_indices(
    state: &SheetState,
    cursor: SheetCursor,
    dim: usize,
    prev_start: usize,
) -> (Vec<usize>, usize) {
    let g = &state.grid;
    let hr = HEADER_ROWS;
    let mr = g.main_rows();
    let main_order = g.sorted_main_rows();
    // Row-id sets from the occupancy summary (ALGORITHMS.md §9.3.1): no
    // per-cell clones on this per-frame path. Sorted/deduped below anyway.
    let summary = g.content_summary();
    let mut header_rows: Vec<usize> = summary.header_rows.iter().map(|&r| r as usize).collect();
    let mut footer_rows: Vec<usize> = summary
        .footer_rows
        .iter()
        .map(|&r| hr + mr + r as usize)
        .collect();
    // How many rows the windows below may name. Not the caller's `dim` raw:
    // a caller can ask for a whole band (`cursor_display_row_index` wants
    // every row the list can hold), and both bands are ~1e9, so a `dim`-wide
    // window would name a billion rows -- half a minute per call, and
    // `capacity_overflow` once two such lists are alive. A viewport-sized
    // `dim` is far below both caps, so renderers get exactly the windows
    // they always did. See `DEFAULT_VIEWPORT_ROWS`.
    let header_room = dim.max(1).min(HEADER_ROWS);
    let footer_room = dim.max(1).min(DEFAULT_VIEWPORT_ROWS);
    if cursor.row < hr {
        let window = 5usize;
        let lo = cursor.row.saturating_sub(window / 2);
        let hi = cursor.row.min(hr - 1);
        for r in lo..=hi {
            if r < hr {
                header_rows.push(r);
            }
        }
        let so_far = header_rows.len() + main_order.len() + footer_rows.len();
        let can_add = header_room.saturating_sub(so_far).min(hr.saturating_sub(hi + 1));
        for r in (hi + 1)..(hi + 1 + can_add) {
            header_rows.push(r);
        }
    } else if cursor.row >= hr + mr {
        let window = 5usize;
        let lo = cursor.row;
        let hi = (cursor.row + window / 2).min(hr + mr + FOOTER_ROWS - 1);
        for r in lo..=hi {
            if r >= hr + mr {
                footer_rows.push(r);
            }
        }
    }
    let content_count = header_rows.len() + main_order.len() + footer_rows.len();
    let blank_needed = footer_room.saturating_sub(content_count);
    if cursor.row >= hr + mr {
        let lo = cursor.row;
        let hi = (lo + 2).min(hr + mr + FOOTER_ROWS - 1);
        // There are `lo - (hr + mr)` footer rows above the cursor at most,
        // so bound the loop there -- and by one viewport, since the band is
        // ~1e9 rows deep too. Bounding it by `dim` (it used to be exactly
        // that) made a caller asking for the whole list with `usize::MAX` --
        // which `cursor_display_row_index` used to pass -- push 2^64 no-op
        // rows into `footer_rows`, and the vector's growth aborted the
        // process (`capacity_overflow`). That was every grid click in a wasm
        // page. Rows further above the cursor are covered by the forward
        // fill, not by this window.
        let above = (lo - (hr + mr)).min(DEFAULT_VIEWPORT_ROWS);
        for i in 0..above {
            let r = lo.saturating_sub(1 + i);
            if r >= hr + mr {
                footer_rows.push(r);
            }
        }
        let so_far = header_rows.len() + main_order.len() + footer_rows.len();
        if so_far < footer_room {
            // Fill forward only as far as `footer_room` asks for, and only
            // inside the band: its end is `hr + mr + FOOTER_ROWS`, so that
            // bounds the loop no matter how large `dim` is.
            let remaining =
                (footer_room - so_far).min((hr + mr + FOOTER_ROWS).saturating_sub(hi + 1));
            for i in 0..remaining {
                footer_rows.push(hi + 1 + i);
            }
        }
    } else {
        // The blank footer fill names rows up to the viewport-sized
        // `footer_room`, never the caller's raw `dim`.
        for i in 0..blank_needed {
            footer_rows.push(hr + mr + i);
        }
    }
    header_rows.sort_unstable();
    header_rows.dedup();
    footer_rows.sort_unstable();
    footer_rows.dedup();

    let mut display_rows: Vec<usize> =
        Vec::with_capacity(header_rows.len() + main_order.len() + footer_rows.len());
    display_rows.extend(header_rows);
    display_rows.extend(main_order.iter().copied().map(|r| hr + r));
    // Include the cursor row if it is a main row that sorted_main_rows
    // omitted (e.g. a blank row just added by grow_main_row_at_bottom).
    if (hr..hr + mr).contains(&cursor.row) && !display_rows.contains(&cursor.row) {
        display_rows.push(cursor.row);
    }
    display_rows.extend(footer_rows);

    let dim = dim.max(1).min(display_rows.len().max(1));
    if display_rows.len() <= dim {
        return (display_rows, 0);
    }

    let cur_display = if cursor.row < hr {
        cursor.row
    } else if cursor.row < hr + mr {
        hr + main_order
            .iter()
            .position(|&r| hr + r == cursor.row)
            .unwrap_or(0)
    } else {
        cursor.row
    };

    let cur_pos = display_rows
        .iter()
        .position(|&r| r == cur_display)
        .unwrap_or(0);
    let max_start = display_rows.len().saturating_sub(dim);
    let mut start = prev_start.min(max_start);
    if cur_pos < start {
        start = cur_pos;
    } else if cur_pos >= start + dim {
        start = cur_pos + 1 - dim;
    }

    (display_rows[start..start + dim].to_vec(), start)
}

/// The cursor's index within the row display list, in the same units as
/// `visible_row_indices`'s `prev_start`.
///
/// Callers that want to *aim* the viewport (centring a clicked cell) need the
/// cursor's position in the list, which the windowed return value does not
/// expose: that window is trimmed to `dim` with pinned rows merged in, so its
/// offsets are not anchor offsets. Asking `visible_row_indices` with
/// `prev_start = 0` is not enough either — it only scrolls when the cursor
/// falls outside the window, so it reports 0 whenever the cursor sits in the
/// first screenful.
///
/// Builds the same display list `visible_row_indices` does, then locates the
/// cursor in it. The list is header rows, then main rows in sorted order,
/// then footer rows; a main row's address is `HEADER_ROWS + index`, so the
/// position must be computed against that composition — returning the raw row
/// address (a `HEADER_ROWS`-offset value near 1e9) would produce an anchor
/// that scrolls the viewport millions of rows away.
pub fn cursor_display_row_index(state: &SheetState, cursor: SheetCursor) -> usize {
    // Ask the list builder, not a second model of it.
    //
    // The previous body rebuilt the list from its parts -- header rows from
    // the content summary, then main rows, then footers -- which is *not*
    // what `visible_row_indices` returns: in the header and footer bands it
    // prepends a cursor window (`window = 5`) so the cursor sits mid-screen,
    // and in the footer band it pads rows above the cursor as well. The two
    // disagreed by exactly that window, and an index that is too small makes
    // `centre_on_cursor` anchor the viewport too far up: every click then
    // re-scrolled the sheet so the bands slid under the pointer while the
    // click handler kept resolving the band it was pressed at.
    //
    // Ask for every row the list can hold, with no window, so the cursor's
    // position is unambiguous and cannot drift from the list the caller is
    // about to render.
    //
    // "Every row" is HEADER_ROWS + main_rows + FOOTER_ROWS, and both bands
    // are ~1e9 -- nobody wants that many rows, and asking for them was the
    // wasm crash: with `usize::MAX` the footer fill pushed 2^64 rows and the
    // module aborted (`capacity_overflow`) on the first grid click, and even
    // with a sane bound the header window named a billion rows (~30s per
    // click, unoptimised). What the position needs is every row the window
    // functions can return around this cursor, so ask for exactly those: the
    // header block (bounded by HEADER_ROWS), the body, and one viewport of
    // footer band. `visible_row_indices` holds a viewport-sized `dim` to
    // precisely that, so the list here is the list a renderer around this
    // cursor would see.
    let dim = HEADER_ROWS + state.grid.main_rows() + DEFAULT_VIEWPORT_ROWS;
    let (all, _) = visible_row_indices(state, cursor, dim, 0);
    all.iter().position(|&r| r == cursor.row).unwrap_or(0)
}

/// The cursor's index within the column list `visible_col_indices` anchors
/// against, in the same units as its `prev_start`.
///
/// That function's `prev_start` indexes `filtered` — every column except the
/// reserved set — which spans the whole sheet. Callers aiming the viewport
/// (centring a clicked cell) need this position, and neither the returned
/// window nor `displayed_cols` can supply it: the window is trimmed to `dim`
/// with reserved columns re-added, so its offsets are not anchor offsets.
/// Reconstructing the value elsewhere is what produced an anchor hundreds of
/// columns out, so it is computed here, next to the code it mirrors.
pub fn cursor_display_col_index(state: &SheetState, cursor: SheetCursor) -> usize {
    let g = &state.grid;
    let lm = MARGIN_COLS;
    let mc = g.main_cols();
    let total = lm + mc + MARGIN_COLS;
    let cur = cursor.col.min(total.saturating_sub(1));

    // The reserved set visible_col_indices protects (see its comment): the
    // content window from the body origin through main_hi, plus the
    // left-margin border.
    let (_, main_hi) = main_col_window(state, cursor);
    let mut reserved: Vec<usize> = (0..=main_hi).map(|ci| lm + ci as usize).collect();
    if lm > 0 {
        reserved.push(lm - 1);
    }
    reserved.sort_unstable();
    reserved.dedup();

    // Same count `binary_search` over `filtered` would yield, without
    // materialising the list.
    (0..cur).filter(|c| !reserved.binary_search(c).is_ok()).count()
}

pub fn visible_col_indices(
    state: &SheetState,
    cursor: SheetCursor,
    dim: usize,
    prev_start: usize,
) -> (Vec<usize>, usize) {
    let g = &state.grid;
    let lm = MARGIN_COLS;
    let mc = g.main_cols();
    let rm = MARGIN_COLS;
    let total = lm + mc + rm;
    let dim = dim.max(1).min(total.max(1));
    let cur = cursor.col.min(total.saturating_sub(1));
    let cursor_in_left = cursor.col < lm;
    let cursor_in_right = cursor.col >= lm + mc;

    if total <= dim {
        return ((0..total).collect(), 0);
    }

    let (_main_lo, main_hi) = main_col_window(state, cursor);
    let right_start = lm + mc;
    // Every band below is clamped to `dim`: only `dim` columns can be on
    // screen, so building more is pure waste. This keeps the result
    // viewport-sized regardless of how many main columns exist, which is
    // what lets `trim_visible_cols_to_width` stop re-scanning a
    // sheet-wide vector once per removed column.
    let nb_end = right_nonblank_end(state);
    let mut right_band: Vec<usize> = match nb_end {
        Some(end) => (0..=end.min(dim.saturating_sub(1)))
            .map(|i| right_start + i)
            .collect(),
        None => Vec::new(),
    };
    let blank_right = nb_end
        .map(|end| end + 1)
        .filter(|&i| i < rm)
        .map(|i| right_start + i)
        .unwrap_or(right_start);
    if cursor_in_right {
        let rcur = cur.saturating_sub(right_start);
        // Clamp to `dim` entries: the right band alone can span the margin.
        for i in 0..=rcur.min(dim.saturating_sub(1)) {
            right_band.push(right_start + i);
        }
        right_band.push(blank_right);
    }
    let left_band: Vec<usize> = if cursor_in_left {
        let start = cursor.col;
        let end = lm.saturating_sub(1);
        let window = lm;
        if end.saturating_sub(start) <= window {
            (start..=end).collect()
        } else {
            let half = window / 2;
            let lo = start.saturating_sub(half);
            let hi = (lo + window).min(end);
            (lo..=hi).collect()
        }
    } else {
        Vec::new()
    };
    // The main span runs from the body origin through `main_hi`, which is the
    // last column *with content* — not the viewport. Clamp it to `dim` so a
    // sheet with thousands of populated columns still yields a
    // viewport-sized band.
    let main_hi = main_hi.min((dim.saturating_sub(1)) as u32);
    let main_span = (main_hi.saturating_sub(0) + 1) as usize;
    let mut stable_band = Vec::with_capacity(
        (if lm > 0 { 1 } else { 0 })
            + left_band.len()
            + main_span
            + right_band.len(),
    );
    if lm > 0 {
        stable_band.push(lm - 1);
    }
    stable_band.extend(left_band.iter().copied());
    stable_band.extend((0..=main_hi).map(|ci| lm + ci as usize));
    // Fill remaining viewport space.  Prefer main columns so that
    // non-blank data columns past the cursor window are never hidden
    // behind right-margin filler columns.
    {
        let total_so_far = stable_band.len();
        if total_so_far < dim {
            let blank_cols_needed = dim - total_so_far;
            let hi = main_hi as usize;
            let extra_main = mc.saturating_sub(hi + 1);
            let main_fill = blank_cols_needed.min(extra_main);
            for ci in (hi + 1)..(hi + 1 + main_fill) {
                stable_band.push(lm + ci);
            }
            let rm_fill = blank_cols_needed.saturating_sub(main_fill).min(rm);
            for i in 0..rm_fill {
                stable_band.push(right_start + i);
            }
        }
    }
    stable_band.extend(right_band.iter().copied());
    stable_band.sort_unstable();
    stable_band.dedup();
    if stable_band.len() <= dim && stable_band.contains(&cur) {
        return (stable_band, 0);
    }

    let mut reserved: Vec<usize> = left_band;
    for ci in 0..=main_hi {
        let gc = lm + ci as usize;
        if !reserved.contains(&gc) {
            reserved.push(gc);
        }
    }
    if lm > 0 && !reserved.contains(&(lm - 1)) {
        reserved.push(lm - 1);
    }
    if !cursor_in_right && rm > 0 && !reserved.iter().any(|&c| c == blank_right) {
        let mut cand = reserved.clone();
        cand.push(blank_right);
        cand.sort_unstable();
        cand.dedup();
        if cand.len() < dim {
            let available = dim.saturating_sub(cand.len()).max(1);
            let filtered_len = (0..total).filter(|c| !cand.iter().any(|p| p == c)).count();
            if filtered_len <= available {
                reserved = cand;
            }
        }
    }
    reserved.sort_unstable();
    reserved.dedup();

    let available = dim.saturating_sub(reserved.len()).max(1);
    let filtered: Vec<usize> = (0..total)
        .filter(|c| !reserved.iter().any(|p| p == c))
        .collect();
    if filtered.is_empty() {
        return (reserved, 0);
    }

    let cur_pos = match filtered.binary_search(&cur) {
        Ok(i) => i,
        Err(i) => i.min(filtered.len().saturating_sub(1)),
    };
    let max_start = filtered.len().saturating_sub(available);
    let mut start = prev_start.min(max_start);
    if cur_pos < start || cur_pos >= start + available {
        start = cur_pos.saturating_sub(available / 2).min(max_start);
    }
    let end = (start + available).min(filtered.len());

    let mut out: Vec<usize> = filtered[start..end].to_vec();

    if end >= filtered.len() && out.last().copied().unwrap_or(0) <= right_start.saturating_sub(1) {
        let right_start_col = right_start;
        // Clamp to the viewport: `dim` columns are all that can be shown, so
        // never push the whole margin band in.
        let fill_cap = MARGIN_COLS.min(dim.saturating_sub(out.len().min(dim)));
        for i in 0..fill_cap {
            let gc = right_start_col + i;
            if reserved.contains(&gc) || out.contains(&gc) {
                continue;
            }
            out.push(gc);
            if out.len() + reserved.len() >= dim * 2 {
                break;
            }
        }
    }

    out.extend(reserved);
    out.sort_unstable();
    (out, start)
}

/// Adjust all visible column widths to fit within `data_width`, mirroring
/// ratatui's `fit_visible_columns_capped` logic so that the pancurses backend
/// produces identical column widths for the same data.
///
/// Each column starts with a minimum width of 1.  Remaining space is
/// distributed proportionally based on content-desired widths (capped by
/// `max_col_width`), with the cursor column given priority.
pub fn fit_visible_columns_capped(
    grid: &mut Grid,
    col_ixs: &[usize],
    cursor_col: usize,
    data_width: usize,
) {
    if col_ixs.is_empty() {
        return;
    }
    let n = col_ixs.len();
    let gaps = n.saturating_sub(1);
    let budget = data_width.saturating_sub(gaps);

    let mut desired: Vec<(usize, usize)> = Vec::with_capacity(n);
    for &c in col_ixs {
        if let Some(maxw) = rendered_width_for_column(grid, c) {
            let cap = maxw.min(grid.max_col_width());
            desired.push((c, cap));
        } else {
            desired.push((c, 4));
        }
    }

    let total_desired: usize = desired.iter().map(|(_, w)| *w).sum();
    if total_desired <= budget {
        for (c, w) in &desired {
            grid.set_col_width(*c, Some(*w));
        }
        return;
    }

    let pivot_ix = if let Some(p) = col_ixs.iter().position(|&c| c == cursor_col) {
        p
    } else {
        let mut best = 0usize;
        let mut best_dist = usize::MAX;
        for (i, &c) in col_ixs.iter().enumerate() {
            let dist = if c > cursor_col { c - cursor_col } else { cursor_col - c };
            if dist < best_dist {
                best_dist = dist;
                best = i;
            }
        }
        best
    };

    let mut left = pivot_ix;
    let mut right = pivot_ix;
    let mut window_sum = desired[pivot_ix].1;
    let mut prefer_right = true;
    loop {
        let can_right = right + 1 < desired.len();
        let can_left = left > 0;
        if !can_right && !can_left {
            break;
        }
        let mut expanded = false;
        let sides = if prefer_right { [1isize, -1isize] } else { [-1isize, 1isize] };
        for &side in &sides {
            if side > 0 && can_right {
                let cand_w = desired[right + 1].1;
                let win_len = right.saturating_sub(left).saturating_add(1);
                let new_win_len = win_len.saturating_add(1);
                let outside = desired.len().saturating_sub(new_win_len);
                if window_sum.saturating_add(cand_w).saturating_add(outside) <= budget {
                    right += 1;
                    window_sum = window_sum.saturating_add(cand_w);
                    expanded = true;
                    break;
                }
            } else if side < 0 && can_left {
                let cand_w = desired[left - 1].1;
                let win_len = right.saturating_sub(left).saturating_add(1);
                let new_win_len = win_len.saturating_add(1);
                let outside = desired.len().saturating_sub(new_win_len);
                if window_sum.saturating_add(cand_w).saturating_add(outside) <= budget {
                    left -= 1;
                    window_sum = window_sum.saturating_add(cand_w);
                    expanded = true;
                    break;
                }
            }
        }
        if !expanded {
            break;
        }
        prefer_right = !prefer_right;
    }

    let mut allocations: std::collections::HashMap<usize, usize> = std::collections::HashMap::new();
    for (c, _cap) in &desired {
        allocations.insert(*c, 1);
    }
    let mut rem_budget = budget.saturating_sub(desired.len());

    let mut cols: Vec<(usize, usize, usize, usize)> = Vec::new();
    for i in left..=right {
        let (col, cap) = desired[i];
        let need = cap.saturating_sub(1);
        let weight = need.max(1);
        cols.push((col, cap, need, weight));
    }

    let pivot_col = desired[pivot_ix].0;
    if rem_budget > 0 {
        if let Some(pos) = cols.iter().position(|(c, _cap, _need, _weight)| *c == pivot_col) {
            let need = cols[pos].2;
            if need > 0 {
                let give = rem_budget.min(need);
                if give > 0 {
                    *allocations.entry(pivot_col).or_insert(1) += give;
                    rem_budget = rem_budget.saturating_sub(give);
                    cols[pos].2 = need.saturating_sub(give);
                }
            }
        }
    }

    while rem_budget > 0 {
        let total_weight: usize = cols.iter().map(|(_, _, need, weight)| if *need > 0 { *weight } else { 0 }).sum();
        if total_weight == 0 {
            break;
        }

        let mut given = 0usize;
        let mut remainders: Vec<(usize, usize)> = Vec::new();
        for (col, _cap, need, weight) in cols.iter_mut() {
            if *need == 0 {
                continue;
            }
            let numerator = rem_budget.saturating_mul(*weight);
            let base = numerator / total_weight;
            let rem = numerator % total_weight;
            let give = base.min(*need);
            if give > 0 {
                *allocations.entry(*col).or_insert(1) += give;
                *need = need.saturating_sub(give);
                given = given.saturating_add(give);
            }
            if *need > 0 {
                remainders.push((*col, rem));
            }
        }

        rem_budget = rem_budget.saturating_sub(given);
        if rem_budget == 0 {
            break;
        }

        remainders.sort_by(|a, b| b.1.cmp(&a.1));
        for (col, _rem) in remainders.iter() {
            if rem_budget == 0 {
                break;
            }
            if let Some((_c, _cap, need, _weight)) = cols.iter_mut().find(|(cc, _, _, _)| cc == col) {
                if *need > 0 {
                    *allocations.entry(*col).or_insert(1) += 1;
                    *need = need.saturating_sub(1);
                    rem_budget = rem_budget.saturating_sub(1);
                }
            }
        }
    }

    for &c in col_ixs {
        if let Some(&w) = allocations.get(&c) {
            grid.set_col_width(c, Some(w));
        } else {
            grid.set_col_width(c, Some(1));
        }
    }
}

pub fn visible_cols_render_width(grid: &Grid, cols: &[usize]) -> usize {
    let lm = MARGIN_COLS;
    let mc = grid.main_cols();
    let show_right_divider = cols.contains(&(lm + mc));
    cols.iter()
        .enumerate()
        .map(|(i, &c)| {
            let sep = if i + 1 >= cols.len() {
                0
            } else if (c == lm - 1 && lm > 0 && cols.contains(&lm))
                || (c == lm + mc - 1 && show_right_divider)
            {
                2
            } else {
                1
            };
            grid.col_width(c).max(1) + sep
        })
        .sum()
}

pub fn trim_visible_cols_to_width(grid: &Grid, cols: &mut Vec<usize>, cursor_col: usize, width: usize) {
    // The left-margin boundary column [A should never be removed when the
    // cursor is in the left margin — it is the visual anchor to the main grid.
    let boundary = MARGIN_COLS.saturating_sub(1);
    let protect_boundary = cursor_col < MARGIN_COLS;
    // Callers pass a viewport-sized `cols`: `visible_col_indices` clamps every
    // band to `dim`, and `dim` is itself clamped to `total`. The loop below is
    // therefore bounded by the viewport, not by the sheet — which is what
    // makes the per-iteration re-scan of `visible_cols_render_width`
    // acceptable again. It stays O(len^2) in the viewport width, but that is
    // a screenful (tens of columns), never `main_cols`.
    while cols.len() > 1 && visible_cols_render_width(grid, cols) > width {
        let first = cols.first().copied().unwrap_or(cursor_col);
        let last = cols.last().copied().unwrap_or(cursor_col);
        if last > cursor_col {
            if protect_boundary && last == boundary {
                let mut removed = false;
                for j in (0..cols.len().saturating_sub(1)).rev() {
                    if cols[j] > cursor_col {
                        cols.remove(j);
                        removed = true;
                        break;
                    }
                }
                if removed {
                    continue;
                }
                cols.remove(0);
                continue;
            }
            cols.pop();
        } else if first < cursor_col {
            cols.remove(0);
        } else {
            break;
        }
    }
}

/// For **Values** TSV, bare aggregate labels in the key left margin still resolve to the computed
/// aggregate for the row, not the word `TOTAL` (etc.). (Generic text export keeps bare `TOTAL` /
/// `SUM` as on-sheet text; other labels such as `MAX` can still use `=SUBTOTAL(…)` interop.)
pub(crate) fn tsv_left_key_subtotal_computed(
    grid: &Grid,
    cell_addr: &CellAddr,
    func: AggFunc,
    main_row: u32,
) -> Option<String> {
    let CellAddr::Left { col, row } = cell_addr else {
        return None;
    };
    if *row != main_row || *col != MARGIN_COLS - 1 {
        return None;
    }
    let raw = grid.get(cell_addr).unwrap_or_default();
    if crate::ods::subtotal_code_for_label(&raw).is_none() {
        return None;
    }
    Some(left_margin_main_col_aggregate(grid, func, main_row, 0))
}

/// Footers: key column (`MARGIN_COLS - 1`) may hold a bare `TOTAL` while [`crate::ods::cell_export_value_string`]
/// emits `=SUBTOTAL(…)` over the full main block — Values must be that aggregate, not the label.
pub(crate) fn tsv_footer_key_subtotal_computed(
    grid: &Grid,
    cell_addr: &CellAddr,
    func: AggFunc,
) -> Option<String> {
    let CellAddr::Footer { col, .. } = cell_addr else {
        return None;
    };
    if col.to_global(grid.main_cols()) != MARGIN_COLS - 1 {
        return None;
    }
    let raw = grid.get(cell_addr).unwrap_or_default();
    if crate::ods::subtotal_code_for_label(&raw).is_none() {
        return None;
    }
    let mr = grid.main_rows();
    let mc = grid.main_cols() as u32;
    Some(crate::agg::compute_aggregate(
        grid,
        &AggregateDef {
            func,
            source: MainRange {
                row_start: 0,
                row_end: mr as u32,
                col_start: 0,
                col_end: mc,
            },
        },
    ))
}

/// Same unformatted value as the main grid's data cells, used by TSV/CSV export to match
/// on-screen subtotal/aggregate columns (not just stored formula text).
pub(crate) fn tsv_effective_unformatted_string(grid: &Grid, r: usize, c: usize) -> String {
    let cur = SheetCursor { row: r, col: c };
    let cell_addr = cur.to_addr(grid);
    let hr = HEADER_ROWS;
    let mr = grid.main_rows();
    let lm = MARGIN_COLS;
    let mc = grid.main_cols();
    let right_col_agg = right_col_agg_func(grid, c);
    let footer_agg = if r >= hr + mr {
        footer_row_agg_func(grid, r - hr - mr)
    } else {
        None
    };
    let main_row_idx = if r >= hr && r < hr + mr {
        Some((r - hr) as u32)
    } else {
        None
    };
    let left_margin_agg = main_row_idx.and_then(|mri| left_margin_agg_func(grid, mri));
    // The block start walks every earlier row, so find it only for a row that
    // really sits in a left-margin aggregate block. Doing it for every cell
    // made TSV/CSV export quadratic in rows (ALGORITHMS.md §2.4).

    if let Some(func) = footer_agg {
        if right_col_agg.is_some() {
            footer_special_col_aggregate(grid, func, c, mr, mc)
                .unwrap_or_else(|| {
                    tsv_footer_key_subtotal_computed(grid, &cell_addr, func)
                        .unwrap_or_else(|| cell_effective_display(grid, &cell_addr))
                })
        } else if c >= lm && c < lm + mc {
            let main_col = (c - lm) as u32;
            crate::agg::compute_aggregate(
                grid,
                &AggregateDef {
                    func,
                    source: MainRange {
                        row_start: 0,
                        row_end: mr as u32,
                        col_start: main_col,
                        col_end: main_col + 1,
                    },
                },
            )
        } else {
            tsv_footer_key_subtotal_computed(grid, &cell_addr, func)
                .unwrap_or_else(|| cell_effective_display(grid, &cell_addr))
        }
    } else if let (Some(func), Some(main_row)) = (left_margin_agg, main_row_idx) {
        let block_start = row_total_block_start(grid, main_row);
        if c >= lm && c < lm + mc {
            if right_col_agg.is_some() {
                let data_cols = data_main_col_count(grid);
                let (row_start, row_end) = if block_start < main_row {
                    (block_start, main_row)
                } else {
                    previous_raw_block(grid, main_row).unwrap_or((0, main_row))
                };
                left_margin_special_col_aggregate(
                    grid, func, c, row_start, row_end, data_cols,
                )
                .unwrap_or_else(|| {
                    tsv_left_key_subtotal_computed(grid, &cell_addr, func, main_row)
                        .unwrap_or_else(|| cell_effective_display(grid, &cell_addr))
                })
            } else {
                let main_col = (c - lm) as u32;
                left_margin_main_col_aggregate(grid, func, main_row, main_col)
            }
        } else if right_col_agg.is_some() {
            left_margin_special_col_aggregate(
                grid,
                func,
                c,
                block_start,
                main_row,
                data_main_col_count(grid),
            )
            .unwrap_or_else(|| {
                tsv_left_key_subtotal_computed(grid, &cell_addr, func, main_row)
                    .unwrap_or_else(|| cell_effective_display(grid, &cell_addr))
            })
        } else {
            tsv_left_key_subtotal_computed(grid, &cell_addr, func, main_row)
                .unwrap_or_else(|| cell_effective_display(grid, &cell_addr))
        }
    } else if r >= hr && r < hr + mr {
        if let Some(func) = right_col_agg {
            let main_row = (r - hr) as u32;
            let data_cols = data_main_col_count(grid);
            crate::agg::compute_aggregate(
                grid,
                &AggregateDef {
                    func,
                    source: MainRange {
                        row_start: main_row,
                        row_end: main_row + 1,
                        col_start: 0,
                        col_end: data_cols as u32,
                    },
                },
            )
        } else {
            cell_effective_display(grid, &cell_addr)
        }
    } else {
        cell_effective_display(grid, &cell_addr)
    }
}

// ---------------------------------------------------------------------
// About / Full-help dialog text, shared by both UI backends.
//
// These were hoisted out of `ui::App` (the ratatui reference) so the
// pancurses backend can render the SAME dialog content without depending
// on the ratatui feature (pancurses-only builds drop `crate::ui`).
// `ui::App::about_page_body`/`help_page_body` delegate here.

    pub fn about_page_body() -> String {
        format!(
            "{name}\n\nVersion: {version}\n\n{about}\n\n{details}",
            name = env!("CARGO_PKG_NAME"),
            version = env!("CARGO_PKG_VERSION"),
            about = env!("CARGO_PKG_DESCRIPTION"),
            details = "Corro is a terminal spreadsheet with an append-only text log, sparse sheet storage, menu-driven exports, and undo via inverse ops.",
        )
    }

    pub fn help_page_body() -> String {
        let body = String::from(
            "Corro Help\n\n\
Basics\n\
- Arrow keys or hjkl move the cursor; PageUp/PageDown move by one screen of rows.\n\
- Home and End jump to the leftmost and rightmost non-blank cells in the current row.\n\
- Enter or e starts editing the current cell.\n\
- Header/footer/margin cells use the active address syntax.\n\
- Any printable key starts editing with that character.\n\
- = followed by arrows builds a formula reference.\n\
- Cells holding a hyperlink (http/https/ftp/mailto/file URLs, or www. hosts) render blue and underlined.\n\
- Ctrl+O or Edit ▸ Follow link opens the cursor cell's hyperlink in the default browser.\n\n\
Selection and movement\n\
- v toggles a cell selection.\n\
- Shift+Arrow grows the selection one cell at a time.\n\
- Ctrl/Cmd+Shift+Arrow extends the selection to the edge of the current nonblank run.\n\
- Ctrl+Shift+= inserts rows above the current row or selected rows.\n\
- r moves selected rows.\n\
- c exports CSV when nothing is selected, or moves selected columns when columns are selected.\n\
- Alt+arrows move selected rows or columns by one cell.\n\n\
Menus\n\
- Alt+F opens File.\n\
- Format is available from the menu bar.\n\
- Alt+I opens Insert.\n\
- Alt+H opens Help.\n\
- Ctrl+; inserts the date and Ctrl+Shift+; inserts the time.\n\
- Right opens the highlighted submenu.\n\
- Left goes back one menu level.\n\
 - Enter or the shortcut letter opens the selected item.\n\n\
File menu\n\
 - New starts a blank workbook (template or seeded blank), detached from any file.\n\
 - Open file loads a .corro, .csv, .tsv, or .ods file. Use `link <file> <revision>` to open a log at a revision.\n\
 - New sheet adds another sheet to the workbook.\n\
 - Ctrl+PageUp and Ctrl+PageDown switch between workbook tabs.\n\
- Export opens TSV, CSV, ASCII, full export, or ODS prompts; ODS includes every sheet as a separate table (Calc tab) by default. Alt+F / Alt+V / Alt+G choose formulas, values, or generic interop; Alt+X copies the current export to the clipboard (TSV, CSV, ASCII, or full/selection TSV, not ODS).\n\
- Width opens default width and per-column width prompts.\n\
- Sort view changes the visible order of main rows.\n\
- Exit opens the quit prompt.\n\n\
Help menu\n\
- About shows the version and a short description.\n\
- Row ops and Col ops show quick move tips.\n\
- Full help opens this page.\n\n\
Address syntax\n\
  - Main cell: A1\n\
  - Header cell: A~1\n\
  - Footer cell: A_1\n\
  - Left margin: [A1\n\
  - Right margin: ]A1\n\
  - Cross-sheet refs use numeric IDs like #2!A1 or $2:A1.\n\
- Logs and saved files use this syntax only.\n\n\
Quit\n\
- q opens the quit prompt.\n\
- Ctrl+Q exits immediately.\n\
- Esc closes menus, prompts, help, and about.\n\
- ? opens this help page.\n",
        );
        body
    }

/// Process-global lock for tests that override `CORRO_URL_OPENER`.
/// `std::env::set_var` is process-global, so every test that touches the
/// opener — here and in `crate::ui`'s tests — must hold this shared lock.
#[cfg(test)]
pub(crate) static URL_OPENER_LOCK: std::sync::Mutex<()> = std::sync::Mutex::new(());

#[cfg(test)]
mod tests {
    use super::*;

    /// The GUI's column list is the body from its first column, then the
    /// right margin -- and the body exists up to the extent.
    ///
    /// Regression (wasm): the GUI reused the terminal's windowed
    /// `visible_col_indices`, whose left margin is 702 columns wide. On a
    /// blank sheet that window was all margin, so the body showed one or two
    /// columns ("only A, and a cell beside the cursor, are white") and the
    /// rest of the sheet painted in margin grey.
    #[test]
    fn visible_main_cols_is_the_body_then_the_right_margin() {
        let mut st = SheetState::new(1, 1);
        // The extent grows to what is displayed...
        let cols = visible_main_col_indices(&mut st, 30, 30, SheetCursor { row: HEADER_ROWS, col: MARGIN_COLS }, 0);
        assert_eq!(st.grid.main_cols(), 30, "the body grows to the extent");
        assert_eq!(cols.len(), 30);
        assert_eq!(cols[0], MARGIN_COLS);
        assert_eq!(cols[29], MARGIN_COLS + 29);
        // ...and the viewport never outruns it: a body wider than the
        // viewport shows a window of it, scrolled by `prev_start`.
        let scrolled = visible_main_col_indices(&mut st, 30, 10, SheetCursor { row: HEADER_ROWS, col: MARGIN_COLS }, 5);
        assert_eq!(
            scrolled,
            (MARGIN_COLS + 5..MARGIN_COLS + 15).collect::<Vec<_>>()
        );
        // A body narrower than the requested extent is followed by the
        // right margin (the extent is always at least what is displayed).
        let mut narrow = SheetState::new(1, 2);
        let cols = visible_main_col_indices(&mut narrow, 6, 6, SheetCursor { row: HEADER_ROWS, col: MARGIN_COLS }, 0);
        assert_eq!(&cols[..2], &(MARGIN_COLS..MARGIN_COLS + 2).collect::<Vec<_>>()[..]);
        assert_eq!(cols[2], MARGIN_COLS + 2, "the right margin follows the body");
    }

    /// With the cursor in the left margin, the margin is on screen -- the
    /// cell the user has selected must be visible, and the body yields room
    /// for it.
    ///
    /// Regression (wasm): moving left from A1 set the cell label to `[A1`
    /// while the grid stayed on the body, so nothing showed where the cursor
    /// had gone.
    #[test]
    fn visible_main_cols_shows_the_left_margin_when_the_cursor_is_in_it() {
        let mut st = SheetState::new(1, 40);
        let cursor = SheetCursor { row: HEADER_ROWS, col: MARGIN_COLS - 1 };
        let cols = visible_main_col_indices(&mut st, 40, 20, cursor, 0);
        assert!(
            cols.contains(&(MARGIN_COLS - 1)),
            "the cursor's margin column must be shown, got {cols:?}"
        );
        assert_eq!(cols.len(), 20, "the window stays viewport-sized");
        assert!(
            cols.windows(2).all(|w| w[0] + 1 == w[1]),
            "the columns must stay contiguous, got {cols:?}"
        );
    }

    /// The GUI's row list is the body window, then the footer band -- not the
    /// terminal's header-padded window.
    ///
    /// Regression (wasm): a blank sheet is one body row among ~2e9 band rows,
    /// and `visible_row_indices` pads a window with rows *above* the cursor --
    /// from the header band. The body then came out one row tall in the
    /// window, so the sheet was a single white cell in a grey field.
    #[test]
    fn visible_main_rows_is_the_body_filling_the_viewport() {
        let hr = HEADER_ROWS;
        let mut state = SheetState::new(1, 2);
        let cursor = SheetCursor { row: hr, col: MARGIN_COLS };
        // A body shorter than the viewport: the body comes first, the footer
        // band follows, and header context fills whatever is left on top.
        let (rows, _) = visible_main_row_indices(&mut state, cursor, 1, 30, 0);
        assert!(rows.contains(&hr), "the body row must be shown");
        assert!(rows.len() <= 30);
        // A body taller than the viewport: the window starts at the body and
        // follows the cursor.
        let cursor = SheetCursor { row: hr + 20, col: MARGIN_COLS };
        let (rows, start) = visible_main_row_indices(&mut state, cursor, 40, 10, 0);
        assert_eq!(rows.len(), 10);
        assert!(rows.contains(&(hr + 20)));
        assert!(start + 10 > 20, "the window must follow the cursor (start={start})");
    }

    /// `visible_row_indices` must build a list bounded by the rows that
    /// exist, whatever `dim` it is asked for.
    ///
    /// Regression (wasm): a grid click calls `cursor_display_row_index`,
    /// which used to ask for the whole list with `dim = usize::MAX`. In the
    /// no-footer-content branch -- a fresh sheet -- the blank-footer fill
    /// ran `dim` times and pushed `usize::MAX` rows, so the vector aborted
    /// the module with `capacity_overflow` ("unreachable") on the first
    /// click. The footer band is `FOOTER_ROWS` rows, so the list cannot be
    /// longer than `HEADER_ROWS + main_rows + FOOTER_ROWS`; anything beyond
    /// that is invented rows, and the time spent making them is what turned
    /// a click into a multi-second hang before the abort.
    #[test]
    fn visible_row_indices_stays_bounded_for_any_dim() {
        let hr = HEADER_ROWS;
        let mr = 3;
        // A blank sheet (no footer content) and one with footer content:
        // the blank footer fill and the forward fill are separate branches.
        for with_footer_content in [false, true] {
            let mut state = SheetState::new(mr, 3);
            if with_footer_content {
                state.grid.set(
                    &crate::grid::CellAddr::Footer {
                        row: 0,
                        col: crate::grid::ColumnAddr::Left(MARGIN_COLS - 1),
                    },
                    "TOTAL".into(),
                );
            }
            let bound = hr + mr + FOOTER_ROWS;
            for &row in &[hr - 1, hr, hr + mr - 1, hr + mr, hr + mr + FOOTER_ROWS - 1] {
                let cursor = SheetCursor { row, col: MARGIN_COLS };
                let (list, _) = visible_row_indices(&state, cursor, usize::MAX, 0);
                assert!(
                    list.len() <= bound,
                    "row {row} (footer content: {with_footer_content}): \
                     {} rows returned, more than the {bound} that exist",
                    list.len()
                );
            }
        }
    }

    /// `cursor_display_row_index` must locate the cursor in the list without
    /// unbounded work, and must do it for a click on the footer band too.
    ///
    /// The sheet's bands are ~1e9 rows each, so "ask for every row" is only
    /// affordable if the helper names the few rows a window can return: the
    /// whole call here is a handful of rows, where the unbounded version took
    /// ~30s per click even before it aborted.
    #[test]
    fn cursor_display_row_index_is_bounded_on_a_blank_sheet() {
        let hr = HEADER_ROWS;
        let mr = 3;
        let state = SheetState::new(mr, 3);
        for &row in &[hr - 1, hr, hr + mr - 1, hr + mr] {
            let cursor = SheetCursor { row, col: MARGIN_COLS };
            // Bound the allocation directly rather than the clock: a debug
            // build can push a lot before a second passes.
            let (list, _) = visible_row_indices(
                &state,
                cursor,
                HEADER_ROWS + mr + DEFAULT_VIEWPORT_ROWS,
                0,
            );
            assert!(
                list.len() <= hr + mr + DEFAULT_VIEWPORT_ROWS,
                "row {row}: {} rows in the whole-list request",
                list.len()
            );
            let idx = cursor_display_row_index(&state, cursor);
            assert!(
                list.iter().position(|&r| r == row) == Some(idx),
                "row {row}: cursor_display_row_index says {idx}"
            );
        }
    }

    /// `cursor_display_row_index` must report where the cursor actually sits
    /// in the list `visible_row_indices` builds.
    ///
    /// That index is what `centre_on_cursor` turns into a viewport anchor on
    /// every click, so an index that is too small scrolls the sheet *up* by
    /// the difference: the bands slide under the pointer while the handler
    /// keeps resolving the band number it was clicked at. On a fresh sheet,
    /// whose only header row is the cursor row, that made each click select a
    /// row one band above the one under the pointer -- and repaint the cells
    /// around it with the wrong shade.
    ///
    /// The disagreement is in the header band: there `visible_row_indices`
    /// prepends a cursor window (`window = 5`) to the header rows, so the
    /// cursor's index is not its position among the *content* header rows.
    #[test]
    fn cursor_display_row_index_matches_the_display_list_in_every_band() {
        let hr = HEADER_ROWS;
        let mut state = SheetState::new(3, 3);
        // One header row and one footer row with content, like the seeded
        // blank's aggregate keys.
        state.grid.set(
            &crate::grid::CellAddr::Header {
                row: (hr - 1) as u32,
                col: crate::grid::ColumnAddr::Right(0),
            },
            "TOTAL".into(),
        );
        state.grid.set(
            &crate::grid::CellAddr::Footer {
                row: 0,
                col: crate::grid::ColumnAddr::Left(MARGIN_COLS - 1),
            },
            "TOTAL".into(),
        );
        let dim = 30;
        for &row in &[hr - 3, hr - 2, hr - 1, hr, hr + 1, hr + 2, hr + 3] {
            let cursor = SheetCursor { row, col: MARGIN_COLS };
            let (list, _) = visible_row_indices(&state, cursor, dim, 0);
            let actual = list
                .iter()
                .position(|&r| r == row)
                .unwrap_or_else(|| panic!("row {row} is not in the display list"));
            assert_eq!(
                cursor_display_row_index(&state, cursor),
                actual,
                "cursor row {row} sits at index {actual} in {list:?}, but \
                 cursor_display_row_index reports {}",
                cursor_display_row_index(&state, cursor),
            );
        }
    }

    #[test]
    fn hyperlink_target_accepts_known_schemes() {
        assert_eq!(
            hyperlink_target("https://example.com"),
            Some("https://example.com".to_string())
        );
        assert_eq!(
            hyperlink_target("  http://example.com/path?q=1  "),
            Some("http://example.com/path?q=1".to_string())
        );
        assert_eq!(
            hyperlink_target("HTTPS://EXAMPLE.COM"),
            Some("HTTPS://EXAMPLE.COM".to_string())
        );
        assert_eq!(
            hyperlink_target("ftp://files.example.com/x"),
            Some("ftp://files.example.com/x".to_string())
        );
        assert_eq!(
            hyperlink_target("mailto:a@b.com"),
            Some("mailto:a@b.com".to_string())
        );
        assert_eq!(
            hyperlink_target("file:///tmp/x.corro"),
            Some("file:///tmp/x.corro".to_string())
        );
    }

    #[test]
    fn hyperlink_target_prefixes_bare_www_hosts() {
        assert_eq!(
            hyperlink_target("www.example.com"),
            Some("https://www.example.com".to_string())
        );
        assert_eq!(
            hyperlink_target("WWW.EXAMPLE.COM/a"),
            Some("https://WWW.EXAMPLE.COM/a".to_string())
        );
    }

    #[test]
    fn hyperlink_target_rejects_non_links() {
        for text in [
            "",
            "   ",
            "plain text",
            "see https://example.com for details",
            "https://",
            "www.",
            "www",
            "httpx://example.com",
            "javascript:alert(1)",
            "=HYPERLINK(\"x\")",
            "123",
        ] {
            assert_eq!(hyperlink_target(text), None, "must not link {text:?}");
        }
        // Non-ASCII lookalikes never match (homoglyph safety).
        assert_eq!(hyperlink_target("https://exаmple.com"), None);
    }

    #[test]
    fn follow_link_status_texts() {
        let _guard = URL_OPENER_LOCK.lock().unwrap();
        // Point the opener at `true` so the spawn succeeds without opening
        // anything; the status text is what this pins.
        std::env::set_var("CORRO_URL_OPENER", "true");
        assert_eq!(
            follow_link_status("https://example.com", "A1"),
            "Opened https://example.com"
        );
        assert_eq!(
            follow_link_status("www.example.com", "B2"),
            "Opened https://www.example.com"
        );
        assert_eq!(
            follow_link_status("not a link", "C3"),
            "No hyperlink at C3"
        );
        assert_eq!(follow_link_status("", "A1"), "No hyperlink at A1");
        std::env::remove_var("CORRO_URL_OPENER");
    }

    #[test]
    fn follow_link_status_reports_spawn_failure() {
        let _guard = URL_OPENER_LOCK.lock().unwrap();
        // A nonexistent launcher must surface as an honest error, never a
        // silent no-op or a panic.
        std::env::set_var("CORRO_URL_OPENER", "/nonexistent-corro-opener-xyz");
        let status = follow_link_status("https://example.com", "A1");
        assert!(
            status.starts_with("Could not open https://example.com: "),
            "unexpected status {status:?}"
        );
        std::env::remove_var("CORRO_URL_OPENER");
    }

    #[test]
    fn opener_command_placeholder_substitution() {
        let _guard = URL_OPENER_LOCK.lock().unwrap();
        std::env::set_var("CORRO_URL_OPENER", "rec --url {} --done");
        assert_eq!(
            opener_command("https://example.com"),
            (
                "rec".to_string(),
                vec![
                    "--url".to_string(),
                    "https://example.com".to_string(),
                    "--done".to_string()
                ]
            )
        );
        std::env::set_var("CORRO_URL_OPENER", "rec");
        assert_eq!(
            opener_command("https://example.com"),
            ("rec".to_string(), vec!["https://example.com".to_string()])
        );
        std::env::remove_var("CORRO_URL_OPENER");
    }

    /// A row-selection span covers every main column of the named row and
    /// nothing else — the rule a gutter click and ratatui's `r` share.
    #[test]
    fn main_row_selection_span_covers_the_whole_main_row() {
        let g = crate::grid::GridBox::from(crate::grid::Grid::new(3, 4));
        let row = HEADER_ROWS + 1;
        let (anchor, cursor) = main_row_selection_span(&g, row).expect("main columns exist");
        assert_eq!(anchor, SheetCursor { row, col: MARGIN_COLS });
        assert_eq!(
            cursor,
            SheetCursor { row, col: MARGIN_COLS + 4 - 1 },
            "the span must end on the last main column"
        );
    }

    /// A column-selection span covers every main row of the named column.
    #[test]
    fn main_col_selection_span_covers_the_whole_main_column() {
        let g = crate::grid::GridBox::from(crate::grid::Grid::new(3, 4));
        let col = MARGIN_COLS + 2;
        let (anchor, cursor) = main_col_selection_span(&g, col).expect("main rows exist");
        assert_eq!(anchor, SheetCursor { row: HEADER_ROWS, col });
        assert_eq!(
            cursor,
            SheetCursor { row: HEADER_ROWS + 3 - 1, col },
            "the span must end on the last main row"
        );
    }

    /// A 1x1 body is still a body: both spans exist and are single-cell.
    #[test]
    fn selection_spans_exist_even_for_a_one_by_one_body() {
        let g = crate::grid::GridBox::from(crate::grid::Grid::new(1, 1));
        assert!(main_row_selection_span(&g, HEADER_ROWS).is_some());
        assert!(main_col_selection_span(&g, MARGIN_COLS).is_some());
    }
}

#[cfg(test)]
mod resolve_tests {
    use super::*;
    use crate::grid::{ColumnAddr, HEADER_ROWS, MARGIN_COLS};
    use crate::ops::AggFunc;

    /// A main column's header carrying `TOTAL` must NOT be treated as a key:
    /// only the right-margin header corner (`]A~1`) is. This was the reported
    /// bug — any header cell whose text read TOTAL/MAX opened the picker.
    #[test]
    fn main_header_reading_total_is_not_a_key() {
        let mut g = crate::grid::GridBox::from(crate::grid::Grid::new(1, 2));
        g.set(
            &CellAddr::Header { row: (HEADER_ROWS - 1) as u32, col: ColumnAddr::Main(1) },
            "TOTAL".into(),
        );
        let addr = CellAddr::Header { row: (HEADER_ROWS - 1) as u32, col: ColumnAddr::Main(1) };
        assert!(
            margin_agg_func_at(&g, &addr).is_none(),
            "a main-column header must never be a picker target"
        );
        assert!(!addr_is_margin_agg_key(&addr));

        // The cursor sitting there must not resolve to any key either.
        let (lr, gc) = crate::addr::addr_to_sheet_cursor(
            &addr,
            crate::addr::MainRows(1),
            crate::addr::MainCols(2),
        );
        let cursor = SheetCursor { row: lr.0, col: gc.0 };
        assert!(
            resolve_margin_agg_key(&g, &cursor).is_none(),
            "no key governs a main-column header"
        );
    }

    /// A right-margin *body* cell (`]A1`, a computed per-row total) is a
    /// value, not a key.
    #[test]
    fn right_margin_body_cell_is_not_a_key() {
        let mut g = crate::grid::GridBox::from(crate::grid::Grid::new(1, 1));
        g.set(&CellAddr::Right { col: 0, row: 0 }, "TOTAL".into());
        assert!(
            margin_agg_func_at(&g, &CellAddr::Right { col: 0, row: 0 }).is_none(),
            "right-margin body cells hold totals, they are not keys"
        );
    }

    /// The real keys still resolve: the `]A~1` corner for a data cell, and
    /// `[A1` (left-margin key column) when the cursor is on it.
    #[test]
    fn the_designed_keys_still_resolve() {
        let mut g = crate::grid::GridBox::from(crate::grid::Grid::new(2, 1));
        g.set(
            &CellAddr::Header { row: (HEADER_ROWS - 1) as u32, col: ColumnAddr::Right(0) },
            "TOTAL".into(),
        );
        // From a data cell, the governing key is the right-margin header.
        let cursor = SheetCursor { row: HEADER_ROWS, col: MARGIN_COLS };
        let (key, func) = resolve_margin_agg_key(&g, &cursor).expect("]A~1 governs column A");
        assert_eq!(key, CellAddr::Header { row: (HEADER_ROWS - 1) as u32, col: ColumnAddr::Right(0) });
        assert_eq!(func, AggFunc::Sum);

        // A left-margin per-row key resolves to itself.
        let mut g2 = crate::grid::GridBox::from(crate::grid::Grid::new(2, 1));
        let left_key = CellAddr::Left { col: MARGIN_COLS - 1, row: 1 };
        g2.set(&left_key, "==MAX".into());
        let (lr, gc) = crate::addr::addr_to_sheet_cursor(
            &left_key,
            crate::addr::MainRows(2),
            crate::addr::MainCols(1),
        );
        let c2 = SheetCursor { row: lr.0, col: gc.0 };
        let (key2, func2) = resolve_margin_agg_key(&g2, &c2).expect("left key resolves");
        assert_eq!(key2, left_key);
        assert_eq!(func2, AggFunc::Max);
    }
}

// ---------------------------------------------------------------------------
// "Go to" target resolution
// ---------------------------------------------------------------------------

/// Where a `go to` prompt wants the cursor, plus any grid growth the target
/// needs before the cursor can land there.
///
/// One resolver feeds every backend, so the typed TUI path and the GUI's
/// Sheet▸Go dialog accept exactly the same inputs and cannot drift — the GUI
/// used to accept only a bare `A1`-style main cell, and for a target past the
/// grid edge it placed the cursor in margin space, where the address resolved
/// to a different cell entirely (e.g. `C999` read back as `]B_998`), so the
/// selection appeared not to move at all.
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub struct GoTarget {
    /// Cursor to move to (logical row, global column).
    pub cursor: SheetCursor,
    /// Main rows the grid must have at least, or `None` to leave it alone.
    pub min_main_rows: Option<usize>,
    /// Main columns the grid must have at least, or `None` to leave it alone.
    pub min_main_cols: Option<usize>,
}

impl GoTarget {
    fn plain(cursor: SheetCursor) -> Self {
        GoTarget {
            cursor,
            min_main_rows: None,
            min_main_cols: None,
        }
    }
}

/// Resolve a `go to` prompt's text against a grid.
///
/// Accepts everything the ratatui reference's `go_to_cell` accepts, in the same
/// order:
///
/// | Input                | Meaning                                        |
/// |----------------------|------------------------------------------------|
/// | `C12`                | main cell (row 12, column C); grows the grid   |
/// | `C~1`, `C_1`         | a header-band / footer-band cell               |
/// | `[A1`, `]A1`         | left/right margin mirror cell                  |
/// | `5`                  | row 5 of the current column                    |
/// | `C`                  | column C of the current row                    |
///
/// A leading `$` is a *sheet* qualifier here (as in the TUI: `$1`, `$Sheet1`,
/// `$Sheet1:B2`), NOT a cell lock — so `$C$12` is a sheet named `C$12` and is
/// refused, while `C$12`/`$A1` are ordinary refs.
///
/// Returns `Err(message)` with a user-facing reason when the text names
/// nothing: the caller shows it as status text, so a typo is answered rather
/// than silently ignored.
pub fn resolve_go_target(grid: &Grid, current: SheetCursor, raw: &str) -> Result<GoTarget, String> {
    let text = raw.trim();
    if text.is_empty() {
        return Err("Cell address required".into());
    }

    // `$`-qualified refs (`$Sheet1`, `$2:B2`, `$C$12`) go through the shared
    // sheet-qualified parser first, exactly as the TUI does.
    if text.starts_with('$') {
        if let Some(t) = resolve_dollar_qualified(grid, text) {
            return Ok(t);
        }
        // A `$`-qualified *cell* (`$C$12`) is also a normal `CellRef`; fall
        // through to the ref parser below rather than failing outright.
    }

    let upper = text.to_ascii_uppercase();

    // A full cell reference (`C12`, `[A1`, `]AA3`, `C~1`, `C_1`), which also
    // covers multi-letter margin names.
    if let Some((cref, len)) = crate::celladdr::CellRef::parse_at(&upper) {
        if len == upper.len() {
            if let Some(t) = go_target_from_ref(grid, cref) {
                return Ok(t);
            }
            return Err(format!("Unknown cell '{text}'"));
        }
    }

    // Bare digits: a main data row (1-based), the current column.
    if upper.chars().all(|c| c.is_ascii_digit()) {
        return match upper.parse::<u32>() {
            Ok(row) if row > 0 => {
                let row = row as usize;
                let data_row = HEADER_ROWS + row - 1;
                let max_row = HEADER_ROWS + grid.main_rows().saturating_sub(1);
                if data_row > max_row {
                    Ok(GoTarget {
                        cursor: SheetCursor { row: data_row, col: current.col },
                        min_main_rows: Some(row),
                        min_main_cols: None,
                    })
                } else {
                    Ok(GoTarget::plain(SheetCursor { row: data_row, col: current.col }))
                }
            }
            _ => Err("Bad cell address".into()),
        };
    }

    // A bare column fragment (`C`, `[A`, `]A`): column of the current row.
    // A plain fragment may grow the main area; a margin fragment names a fixed
    // margin column and must not.
    if let Some((global_col, len)) = crate::addr::parse_ui_column_fragment(&upper, grid.main_cols()) {
        if len == upper.len() {
            let global_col = global_col as usize;
            if global_col >= grid.total_cols() {
                return Err("Bad cell address".into());
            }
            let can_grow = !upper.starts_with('[') && !upper.starts_with(']');
            let mut target = GoTarget::plain(SheetCursor { row: current.row, col: global_col });
            if can_grow && global_col >= MARGIN_COLS {
                let main_col = global_col - MARGIN_COLS;
                if main_col >= grid.main_cols() {
                    target.min_main_cols = Some(main_col + 1);
                }
            }
            return Ok(target);
        }
    }

    Err("Bad cell address".into())
}

/// A `$`-qualified reference (`$Sheet1`, `$2:B2`, `$C$12`), if it parses.
///
/// Only the row/column parts are honoured here (a sheet selector is a
/// navigation across sheets, which the GUI prompt does not offer); a reference
/// that names a different sheet returns `None` so the caller reports a bad
/// address rather than silently jumping within the wrong sheet.
fn resolve_dollar_qualified(grid: &Grid, text: &str) -> Option<GoTarget> {
    let upper = text.to_ascii_uppercase();
    // `$<digits>` is a sheet id, not a cell.
    if let Some((_id, len)) = crate::addr::parse_sheet_id_prefix_at(&upper) {
        if len == upper.len() {
            return None; // a bare sheet id is not a cell address
        }
    }
    // `$2:B2` style ranges: take the first endpoint (the TUI's go-to lands on
    // the start of a range).
    let head = upper.split(':').next().unwrap_or(&upper);
    let stripped = head.trim_start_matches('$');
    // Re-parse the `$`-stripped remainder as a cell ref.
    if let Some((cref, len)) = crate::celladdr::CellRef::parse_at(stripped) {
        if len == stripped.len() {
            return go_target_from_ref(grid, cref);
        }
    }
    None
}

/// Convert a parsed [`CellRef`](crate::celladdr::CellRef) into a cursor,
/// growing the main area when the reference names a main cell beyond it.
fn go_target_from_ref(grid: &Grid, cref: crate::celladdr::CellRef) -> Option<GoTarget> {
    use crate::celladdr::{ColRegion, RowRegion};

    // Bounds the reference's band actually has, matching the TUI's
    // `cell_ref_is_in_supported_bounds`.
    match cref.row {
        RowRegion::Header(row) => {
            if row == 0 || row as usize > HEADER_ROWS {
                return None;
            }
        }
        RowRegion::Data(row) => {
            if row == 0 {
                return None;
            }
        }
        RowRegion::Footer(row) => {
            if row == 0 || row as usize > FOOTER_ROWS {
                return None;
            }
        }
    }

    let mut min_main_rows = None;
    let mut min_main_cols = None;
    if let RowRegion::Data(row) = cref.row {
        if row as usize > grid.main_rows() {
            min_main_rows = Some(row as usize);
        }
    }
    if let ColRegion::Data(col) = cref.col {
        if col as usize > grid.main_cols() {
            min_main_cols = Some(col as usize);
        }
    }

    // Resolve against the *grown* sizes so a reference past the current edge
    // (e.g. `D9` on a 2x2 sheet) maps to the right margin/main column.
    let main_rows = min_main_rows.unwrap_or_else(|| grid.main_rows());
    let main_cols = min_main_cols.unwrap_or_else(|| grid.main_cols());
    let addr = cref.to_grid_addr(main_cols);
    let (row, col) = crate::addr::addr_to_sheet_cursor(
        &addr,
        crate::addr::MainRows(main_rows),
        crate::addr::MainCols(main_cols),
    );
    Some(GoTarget {
        cursor: SheetCursor { row: row.0, col: col.0 },
        min_main_rows,
        min_main_cols,
    })
}

#[cfg(test)]
mod clamp_measure_tests {
    use super::*;
    use crate::grid::HEADER_ROWS;

    /// The band builders must stay viewport-sized however many main columns
    /// the sheet has. `main_span` (bounded by `main_hi`) was the one field
    /// that bypassed `dim`: it is derived from the last column *with content*.
    #[test]
    fn visible_cols_is_viewport_sized_for_a_wide_sheet() {
        for &mc in &[1usize, 10, 100, 1000, 5000] {
            let mut state = SheetState::new(2, mc);
            {
                let g = &mut state.grid;
                // Give every main column content, so `main_col_window`'s `hi`
                // reaches the far edge — the pathological case.
                for c in 0..mc {
                    g.set(
                        &CellAddr::Main { row: 0, col: c as u32 },
                        "x".into(),
                    );
                }
                g.set(
                    &CellAddr::Left { col: MARGIN_COLS - 1, row: 0 },
                    "r".into(),
                );
            }
            let state = state;
            let cursor = SheetCursor { row: HEADER_ROWS, col: MARGIN_COLS };
            for dim in [9usize, 12, 40, 80] {
                let (cols, _) = visible_col_indices(&state, cursor, dim, 0);
                assert!(
                    cols.len() <= dim * 2,
                    "main_cols={mc} dim={dim}: returned {} columns, \
                     which is not viewport-sized",
                    cols.len()
                );
            }
        }
    }
}

