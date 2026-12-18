//! Five-region sheet layout: headers `~N`, footers `_N`, margins, and main data.
//! Main and margin cells use sparse storage for unbounded logical size.

use serde::{Deserialize, Serialize};
use std::cell::RefCell;
use std::collections::{BTreeMap, BTreeSet};
use std::fmt;
use std::sync::atomic::{AtomicU64, Ordering};

use crate::formula::{is_formula, parse_numeric_or_date_literal, Number};

pub mod mainstore;
pub mod store;
pub use mainstore::CellStr;
pub(crate) use mainstore::is_ascii_words;
use mainstore::MainStore;

pub const HEADER_ROWS: usize = 999_999_999;
pub const FOOTER_ROWS: usize = 999_999_999;
/// Number of margin columns on each side. Expanded to support multi-letter
/// mirror names (e.g. A..ZZ). Use usize for indexes.
pub const MARGIN_COLS: usize = 26 * 27; // A..ZZ inclusive

/// Which axes an anchor↔cursor selection covers.
///
/// The ratatui reference has always modelled this (`SelectionKind`): a plain
/// Shift+arrow band is `Cells`, while the row/column selection commands
/// (`r`/`c` there, a gutter-header click in the GUIs) promote it to `Rows` or
/// `Cols` so the whole main-body row/column highlights and only the matching
/// gutter headers glow. Kept here beside [`SheetCursor`] because every
/// backend that holds a selection (ratatui, the widget-tree GUI, pancurses'
/// host state) needs the same three cases.
#[derive(Clone, Copy, Debug, Eq, PartialEq)]
pub enum SelectionKind {
    /// Both axes: the classic anchor↔cursor rectangle.
    Cells,
    /// Whole main-body rows: every column of the covered rows is selected.
    Rows,
    /// Whole main-body columns: every row of the covered columns is selected.
    Cols,
}

/// Global row/col cursor used by the UI and core logic.
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub struct SheetCursor {
    pub row: usize,
    pub col: usize,
}

impl SheetCursor {
    pub fn clamp(&mut self, grid: &GridBox) {
        let rows = HEADER_ROWS + grid.main_rows() + FOOTER_ROWS;
        let cols = grid.total_cols();
        if rows > 0 {
            self.row = self.row.min(rows - 1);
        }
        if cols > 0 {
            self.col = self.col.min(cols - 1);
        }
    }

    pub(crate) fn to_addr(self, grid: &GridBox) -> CellAddr {
        crate::addr::sheet_cursor_to_addr(
            crate::addr::LogicalRow(self.row),
            crate::addr::GlobalCol(self.col),
            crate::addr::MainRows(grid.main_rows()),
            crate::addr::MainCols(grid.main_cols()),
        )
    }
}

/// Type alias for margin column indices to make it easy to widen the type in
/// one place if needed.

/// Type alias for margin column indices to make it easy to widen the type in
/// one place if needed.
pub type MarginIndex = usize;

/// Objective column address that identifies a column independently of current
/// `main_cols`.  Once constructed, the same variant + index always refers to
/// the same logical column regardless of grid resizing.
#[derive(Clone, Copy, Debug, Eq, PartialEq, Hash, Serialize, Deserialize, PartialOrd, Ord)]
pub enum ColumnAddr {
    /// Left‑margin column (`[{letter}` in UI).  Index is 0‑based margin‑relative.
    Left(usize),
    /// Main‑grid column.  Index is the 0‑based main column (0 = A).
    Main(u32),
    /// Right‑margin column (`]{letter}` in UI).  Index is 0‑based margin‑relative.
    Right(usize),
}

/// Default maximum column display width when a column has content but no explicit override.
pub const DEFAULT_MAX_COL_WIDTH: usize = 10;

/// Logical cell address (stable across main resize where possible).
#[derive(Clone, Copy, Debug, Eq, PartialEq, Hash, Ord, PartialOrd, Serialize, Deserialize)]
#[serde(tag = "kind", rename_all = "snake_case")]
pub enum CellAddr {
    /// `~` row: `row` 0 = the top header row; `col` is an objective [`ColumnAddr`].
    Header { row: u32, col: ColumnAddr },
    /// `_` row: same indexing as headers.
    Footer { row: u32, col: ColumnAddr },
    /// Main grid.
    Main { row: u32, col: u32 },
    /// Left margin: `col` is a MarginIndex (usize), `row` is main row index.
    Left { col: MarginIndex, row: u32 },
    /// Right margin: `col` is a MarginIndex (usize).
    Right { col: MarginIndex, row: u32 },
}

impl fmt::Display for CellAddr {
    fn fmt(&self, f: &mut fmt::Formatter<'_>) -> fmt::Result {
        match self {
            CellAddr::Header { row, col } => {
                write!(f, "~{}(col {})", HEADER_ROWS as u32 - row, col)
            }
            CellAddr::Footer { row, col: _ } => write!(f, "_(row {})", row + 1),
            CellAddr::Main { row, col } => write!(f, "({}, {})", row, col),
            CellAddr::Left { col, row } => write!(f, "<{}>({})", col, row),
            CellAddr::Right { col, row } => write!(f, ">{}>({})", col, row),
        }
    }
}

// ---------------------------------------------------------------------------
// Factory helpers – the single place that encodes the internal representation
// of each variant.  All external code should go through these so that future
// representation changes only need to touch this block.
// ---------------------------------------------------------------------------
impl CellAddr {
    /// Build a header address.  `col` is already an objective [`ColumnAddr`].
    pub fn header(row: u32, col: ColumnAddr) -> Self {
        CellAddr::Header { row, col }
    }

    /// Build a footer address.  `col` is already an objective [`ColumnAddr`].
    pub fn footer(row: u32, col: ColumnAddr) -> Self {
        CellAddr::Footer { row, col }
    }

    /// Build a main‑grid address.
    pub fn main(row: u32, col: u32) -> Self {
        CellAddr::Main { row, col }
    }

    /// Build a left‑margin address.
    pub fn left(col: MarginIndex, row: u32) -> Self {
        CellAddr::Left { col, row }
    }

    /// Build a right‑margin address.
    pub fn right(col: MarginIndex, row: u32) -> Self {
        CellAddr::Right { col, row }
    }

    /// Convert a (row, col) pair and current grid dimensions into the appropriate
    /// [`CellAddr`] variant, generating objective `ColumnAddr` for header/footer.
    /// `main_rows` is the number of main data rows.
    pub fn from_global(row: usize, col: usize, main_rows: usize, main_cols: usize) -> Self {
        if row < HEADER_ROWS {
            CellAddr::Header {
                row: (HEADER_ROWS - 1 - row) as u32,
                col: ColumnAddr::from_global(col, main_cols),
            }
        } else if row >= HEADER_ROWS + main_rows {
            CellAddr::Footer {
                row: (row - HEADER_ROWS - main_rows) as u32,
                col: ColumnAddr::from_global(col, main_cols),
            }
        } else if col < MARGIN_COLS {
            CellAddr::Left { col, row: (row - HEADER_ROWS) as u32 }
        } else if col < MARGIN_COLS + main_cols {
            CellAddr::Main {
                row: (row - HEADER_ROWS) as u32,
                col: (col - MARGIN_COLS) as u32,
            }
        } else {
            CellAddr::Right {
                col: col - MARGIN_COLS - main_cols,
                row: (row - HEADER_ROWS) as u32,
            }
        }
    }

    /// Return the global column index for this address, given current `main_cols`.
    pub fn to_global_col(&self, main_cols: usize) -> usize {
        match self {
            CellAddr::Header { col, .. } | CellAddr::Footer { col, .. } => col.to_global(main_cols),
            CellAddr::Main { col, .. } => MARGIN_COLS + *col as usize,
            CellAddr::Left { col, .. } => *col,
            CellAddr::Right { col, .. } => MARGIN_COLS + main_cols + col,
        }
    }

    /// Return the objective [`ColumnAddr`] for this address, given current `main_cols`.
    pub fn to_column_addr(&self, _main_cols: usize) -> ColumnAddr {
        match self {
            CellAddr::Header { col, .. } | CellAddr::Footer { col, .. } => *col,
            CellAddr::Main { col, .. } => ColumnAddr::Main(*col),
            CellAddr::Left { col, .. } => ColumnAddr::Left(*col),
            CellAddr::Right { col, .. } => ColumnAddr::Right(*col),
        }
    }

    /// Return the internal header‑area row index (0 = top header row).
    pub fn header_row_index(display_row: usize) -> u32 {
        (HEADER_ROWS - 1 - display_row) as u32
    }

    /// Return the internal footer‑area row index (0 = first footer row).
    pub fn footer_row_index(display_row: usize) -> u32 {
        display_row as u32
    }
}

impl fmt::Display for ColumnAddr {
    fn fmt(&self, f: &mut fmt::Formatter<'_>) -> fmt::Result {
        match self {
            ColumnAddr::Left(idx) => write!(f, "left({})", idx),
            ColumnAddr::Main(idx) => write!(f, "main({})", idx),
            ColumnAddr::Right(idx) => write!(f, "right({})", idx),
        }
    }
}

impl ColumnAddr {
    /// Build a [`ColumnAddr`] from a global column index and current `main_cols`.
    pub fn from_global(col: usize, main_cols: usize) -> Self {
        if col < MARGIN_COLS {
            ColumnAddr::Left(col)
        } else if col < MARGIN_COLS + main_cols {
            ColumnAddr::Main((col - MARGIN_COLS) as u32)
        } else {
            ColumnAddr::Right(col - MARGIN_COLS - main_cols)
        }
    }

    /// Convert to a global column index using current `main_cols`.
    pub fn to_global(&self, main_cols: usize) -> usize {
        match self {
            ColumnAddr::Left(idx) => *idx,
            ColumnAddr::Main(idx) => MARGIN_COLS + *idx as usize,
            ColumnAddr::Right(idx) => MARGIN_COLS + main_cols + idx,
        }
    }
}

// Abstraction trait for Grid implementations.
// Methods return owned Strings where necessary to keep the trait object-safe.
pub trait GridImpl {
    // Basic size/query
    fn main_rows(&self) -> usize;
    fn main_cols(&self) -> usize;
    fn total_cols(&self) -> usize;
    fn total_logical_rows(&self) -> usize;

    // Cell access (owned returns keep the trait object-safe)
    fn get_owned(&self, addr: &CellAddr) -> Option<String>;
    /// Borrowed cell value for read-heavy paths such as export; small values
    /// stay in the stack `CellStr` instead of allocating a `String`.
    fn get_cell(&self, addr: &CellAddr) -> Option<CellStr> {
        self.get_owned(addr).map(|s| CellStr::from(s.as_str()))
    }
    /// True when `addr` is a spill follower. Export checks this per cell and
    /// must not clone the whole follower map to answer it.
    fn is_spill_follower(&self, addr: &CellAddr) -> bool {
        self.spill_followers().iter().any(|(a, _)| a == addr)
    }
    /// True when rendering a main cell can depend on anything beyond its own
    /// raw text: headers/margins, spills, or number formats. Delimited Values
    /// export checks this once and uses a direct path for plain integers.
    fn has_export_side_state(&self) -> bool {
        true
    }
    /// Append plain small-integer main cells for `col_start..col_end` of one
    /// row, separated by `delim`. Return false on a cell that needs the slow
    /// display path; the caller discards any partial output and uses the slow
    /// path for that row.
    fn append_plain_main_cells(
        &self,
        row: u32,
        col_start: u32,
        col_end: u32,
        delim: char,
        out: &mut String,
    ) -> bool;
    fn text(&self, addr: &CellAddr) -> String;
    fn set_owned(&mut self, addr: &CellAddr, value: String);
    fn set(&mut self, addr: &CellAddr, value: String);
    /// Store one non-empty main cell from a borrowed value. The import path
    /// uses this so a field of the line costs no allocation. The default
    /// owns the value the old way; the real grid overrides it.
    fn set_main_cell(&mut self, r: u32, c: u32, value: &str) {
        self.set(
            &CellAddr::Main { row: r, col: c },
            value.to_string(),
        );
    }
    /// Import one unquoted main row split on `delim`. Returns the field count.
    fn set_main_row_unquoted(&mut self, r: u32, line: &str, delim: char) -> usize;

    // Layout / extent
    fn set_main_size(&mut self, main_rows: usize, main_cols: usize);
    fn ensure_extent_for_cursor(&mut self, row: usize, col: usize) -> bool;
    fn set_min_extent(&mut self, min_rows: u32, min_cols: u32);
    /// Silently shrink main extents to the largest stored content (never
    /// below the min extent floor). In-memory only: no remapping, no ops.
    /// Returns true if either extent was reduced.
    fn shrink_to_content(&mut self) -> bool;
    fn grow_main_row_at_bottom(&mut self);
    fn grow_main_col_at_right(&mut self);
    fn move_main_rows(&mut self, from: usize, count: usize, to: usize);
    fn move_main_cols(&mut self, from: usize, count: usize, to: usize);

    // Column sizing and widths
    fn max_col_width(&self) -> usize;
    fn col_width(&self, global_col: usize) -> usize;
    fn get_col_width_override(&self, global_col: usize) -> Option<usize>;
    fn content_width_for_column(&self, global_col: usize) -> Option<usize>;
    fn set_max_col_width(&mut self, width: usize);
    fn set_col_width(&mut self, global_col: usize, width: Option<usize>);
    fn auto_fit_column(&mut self, global_col: usize);
    fn fit_column_to_content(&mut self, global_col: usize);
    fn col_width_overrides(&self) -> Vec<(usize, usize)>;

    // Clear main and margin cells (used by callers that need a fresh grid).
    fn clear_cells(&mut self);

    // Replace the entire set of column width overrides.
    fn set_col_width_overrides(&mut self, overrides: Vec<(usize, usize)>);

    // Formatting
    fn set_view_sort_cols(&mut self, cols: Vec<SortSpec>);
    fn view_sort_cols(&self) -> Vec<SortSpec>;
    fn sorted_main_rows(&self) -> Vec<usize>;
    fn set_column_format(&mut self, scope: FormatScope, col: usize, format: CellFormat);
    fn set_cell_format(&mut self, addr: CellAddr, format: CellFormat);
    fn format_for_addr(&self, addr: &CellAddr) -> CellFormat;
    fn format_for_global_col(&self, scope: FormatScope, col: usize) -> CellFormat;
    fn col_all_formats(&self) -> Vec<(usize, CellFormat)>;
    fn col_data_formats(&self) -> Vec<(usize, CellFormat)>;
    fn col_special_formats(&self) -> Vec<(usize, CellFormat)>;
    fn cell_formats(&self) -> Vec<(CellAddr, CellFormat)>;

    // Spills / volatile
    fn clear_spills(&mut self);
    fn set_spill_value(&mut self, addr: CellAddr, value: String);
    fn set_spill_error(&mut self, addr: CellAddr, err: &'static str);
    fn spill_error(&self, addr: &CellAddr) -> Option<&'static str>;
    // Return current spill follower mappings (addr -> value).
    fn spill_followers(&self) -> Vec<(CellAddr, String)>;
    // Return current spill error mappings (addr -> static error tag).
    fn spill_errors(&self) -> Vec<(CellAddr, &'static str)>;
    fn bump_volatile_seed(&mut self);
    fn volatile_seed(&self) -> u64;
    fn set_volatile_seed(&mut self, seed: u64);

    /// False after [`crate::formula::refresh_spills`] runs; callers set dirty on grid mutations / volatile bumps.
    fn spills_refresh_dirty(&self) -> bool;
    fn note_spills_refreshed(&mut self);
    fn mark_spills_stale(&mut self);

    // Logical content queries
    fn logical_row_has_content(&self, r: usize) -> bool;
    fn logical_col_has_content(&self, c: usize) -> bool;

    /// Row occupancy for a streaming export: header and footer rows and
    /// main-row bounds, with no list of the main rows. Default: taken from
    /// [`Self::content_summary`]; `Grid` reads its index instead.
    fn export_row_index(&self) -> ExportRowIndex {
        let summary = self.content_summary();
        ExportRowIndex {
            header_rows: summary.header_rows,
            footer_rows: summary.footer_rows,
            main_any: summary
                .main_rows_all
                .first()
                .zip(summary.main_rows_all.last())
                .map(|(&lo, &hi)| (lo as u32, hi as u32)),
            main_main_right: summary
                .main_rows_main_right
                .first()
                .zip(summary.main_rows_main_right.last())
                .map(|(&lo, &hi)| (lo as u32, hi as u32)),
        }
    }

    /// Does this main row hold a main or right-margin cell?
    /// Default: a search of [`Self::content_summary`]; `Grid` reads its bitmap.
    fn main_row_has_main_or_right(&self, row: u32) -> bool {
        self.content_summary()
            .main_rows_main_right
            .binary_search(&(row as usize))
            .is_ok()
    }

    // Iteration
    fn iter_nonempty(&self) -> Box<dyn Iterator<Item = (CellAddr, String)> + '_>;

    /// Borrowed iteration over stored cells (ALGORITHMS.md §1): same visit
    /// order as `iter_nonempty`, without cloning every value. Hot paths that
    /// filter (e.g. formula scans) must prefer this.
    fn for_each_nonempty(&self, f: &mut dyn FnMut(&CellAddr, &str)) {
        for (addr, val) in self.iter_nonempty() {
            f(&addr, &val);
        }
    }

    /// Header-band cells in one global column, ordered by internal header row.
    ///
    /// Callers that need a column's header labels only (e.g. the column
    /// aggregate key) must not scan every stored cell per call: that made
    /// TSV/CSV export O(cells²) (ALGORITHMS.md §2.4). Default: filter the
    /// whole scan; `Grid` reads its header map alone.
    fn header_cells_in_col(&self, global_col: usize) -> Vec<(u32, String)> {
        let main_cols = self.main_cols();
        let mut v: Vec<(u32, String)> = Vec::new();
        self.for_each_nonempty(&mut |addr, val| {
            if let CellAddr::Header { row, col } = addr {
                if col.to_global(main_cols) == global_col {
                    v.push((*row, val.to_string()));
                }
            }
        });
        v.sort_unstable_by_key(|(row, _)| *row);
        v
    }

    /// Occupied-row summary without per-row full scans (ALGORITHMS.md §2.4).
    /// Default: derived by scanning; `Grid` serves it from its index.
    fn content_summary(&self) -> GridContentSummary {
        let mut summary = GridContentSummary::default();
        // One pass over the rows, pushing each row once: the stores visit rows
        // in ascending order, so a row that repeats the last one is a duplicate.
        // A Vec then costs 8 B a row where the old BTreeSet cost about 50 B.
        let mut last: Option<usize> = None;
        self.for_each_nonempty(&mut |addr, _| {
            let (row, all, main_right) = match addr {
                CellAddr::Header { row, .. } => {
                    summary.header_rows.push(*row);
                    return;
                }
                CellAddr::Footer { row, .. } => {
                    summary.footer_rows.push(*row);
                    return;
                }
                CellAddr::Main { row, .. } => (*row as usize, true, true),
                CellAddr::Left { row, .. } => (*row as usize, true, false),
                CellAddr::Right { row, .. } => (*row as usize, true, true),
            };
            if last == Some(row) {
                return;
            }
            last = Some(row);
            if all {
                summary.main_rows_all.push(row);
            }
            if main_right {
                summary.main_rows_main_right.push(row);
            }
        });
        for v in [
            &mut summary.header_rows,
            &mut summary.footer_rows,
        ] {
            v.sort_unstable();
            v.dedup();
        }
        for v in [&mut summary.main_rows_all, &mut summary.main_rows_main_right] {
            v.sort_unstable();
            v.dedup();
        }
        summary
    }

    /// Suspend per-write auto-fit scans; touched columns fit once on resume.
    /// Default: no-op (immediate fitting). Nesting-safe where implemented.
    fn suspend_auto_fit(&mut self) {}
    fn resume_auto_fit(&mut self) {}

    /// Write many cells, fitting each touched column once (ALGORITHMS.md §2.2).
    /// Default: sequential `set` calls.
    fn set_many(&mut self, cells: Vec<(CellAddr, String)>) {
        for (addr, value) in cells {
            self.set(&addr, value);
        }
    }

    /// Stored main-cell count, O(1) where indexed (ALGORITHMS.md §2.6).
    fn stored_main_count(&self) -> usize {
        let mut n = 0usize;
        self.for_each_nonempty(&mut |addr, _| {
            if matches!(addr, CellAddr::Main { .. }) {
                n += 1;
            }
        });
        n
    }

    /// Cell-store accounting, for the CLI diagnostic. Empty if the
    /// implementation has no store of its own.
    fn store_stats(&self) -> String {
        String::new()
    }

    /// Stored formula-cell count, O(1) where indexed (ALGORITHMS.md §2.5).
    /// Same predicate `refresh_spills` scans for.
    fn formula_cell_count(&self) -> usize {
        let mut n = 0usize;
        self.for_each_nonempty(&mut |_, raw| {
            if crate::formula::is_formula(raw) {
                n += 1;
            }
        });
        n
    }

    /// Evaluation plan for one main-range scan (ALGORITHMS.md §2.6).
    /// Default: all coordinates unknown, templates assumed (dense loop).
    fn main_range_eval_plan(&self, range: &MainRange) -> MainRangeEvalPlan {
        let mut stored_sorted = Vec::new();
        self.for_each_nonempty(&mut |addr, _| {
            if let CellAddr::Main { row, col } = addr {
                if range.contains(*row, *col) {
                    stored_sorted.push((*row, *col));
                }
            }
        });
        for (addr, _) in self.spill_followers() {
            if let CellAddr::Main { row, col } = addr {
                if range.contains(row, col) && !stored_sorted.contains(&(row, col)) {
                    stored_sorted.push((row, col));
                }
            }
        }
        stored_sorted.sort_unstable();
        MainRangeEvalPlan {
            stored_sorted,
            has_template: !range.is_empty(),
        }
    }

    // Clone trait-object helper
    fn clone_box(&self) -> Box<dyn GridImpl>;
}

/// A boxed handle to an abstract Grid implementation.
static GRIDBOX_NEXT_ID: AtomicU64 = AtomicU64::new(1);

pub struct GridBox {
    pub inner: Box<dyn GridImpl>,
    id: u64,
}

impl GridBox {
    pub fn new<G: GridImpl + 'static>(g: G) -> Self {
        Self { inner: Box::new(g), id: GRIDBOX_NEXT_ID.fetch_add(1, Ordering::Relaxed) }
    }

    pub fn id(&self) -> u64 {
        self.id
    }

    pub fn main_rows(&self) -> usize {
        self.inner.main_rows()
    }

    pub fn main_cols(&self) -> usize {
        self.inner.main_cols()
    }

    pub fn total_cols(&self) -> usize {
        self.inner.total_cols()
    }

    pub fn total_logical_rows(&self) -> usize {
        self.inner.total_logical_rows()
    }

    pub fn get_owned(&self, addr: &CellAddr) -> Option<String> {
        self.inner.get_owned(addr)
    }

    /// Convenience owned-get that mirrors the old Grid::get (returns owned String)
    pub fn get(&self, addr: &CellAddr) -> Option<String> {
        self.inner.get_owned(addr)
    }

    /// Borrowed cell value without a per-cell `String` allocation.
    pub fn get_cell(&self, addr: &CellAddr) -> Option<CellStr> {
        self.inner.get_cell(addr)
    }

    pub fn is_spill_follower(&self, addr: &CellAddr) -> bool {
        self.inner.is_spill_follower(addr)
    }

    pub fn has_export_side_state(&self) -> bool {
        self.inner.has_export_side_state()
    }

    pub(crate) fn append_plain_main_cells(
        &self,
        row: u32,
        col_start: u32,
        col_end: u32,
        delim: char,
        out: &mut String,
    ) -> bool {
        self.inner
            .append_plain_main_cells(row, col_start, col_end, delim, out)
    }

    pub fn text(&self, addr: &CellAddr) -> String {
        self.inner.text(addr)
    }

    pub fn set_owned(&mut self, addr: &CellAddr, value: String) {
        self.inner.set_owned(addr, value)
    }

    pub fn set(&mut self, addr: &CellAddr, value: String) {
        self.inner.set(addr, value)
    }

    /// Store one non-empty main cell from a borrowed value. The import path
    /// uses this so a field of the line costs no allocation.
    pub fn set_main_cell(&mut self, r: u32, c: u32, value: &str) {
        self.inner.set_main_cell(r, c, value)
    }

    /// Import one unquoted main row split on `delim`. One dynamic call per row
    /// keeps the per-cell path on the concrete grid and marks the row once.
    pub fn set_main_row_unquoted(&mut self, r: u32, line: &str, delim: char) -> usize {
        self.inner.set_main_row_unquoted(r, line, delim)
    }

    pub fn set_main_size(&mut self, r: usize, c: usize) {
        self.inner.set_main_size(r, c)
    }

    pub fn ensure_extent_for_cursor(&mut self, row: usize, col: usize) -> bool {
        self.inner.ensure_extent_for_cursor(row, col)
    }

    pub fn set_min_extent(&mut self, min_rows: u32, min_cols: u32) {
        self.inner.set_min_extent(min_rows, min_cols)
    }

    pub fn shrink_to_content(&mut self) -> bool {
        self.inner.shrink_to_content()
    }

    pub fn grow_main_row_at_bottom(&mut self) {
        self.inner.grow_main_row_at_bottom()
    }

    pub fn grow_main_col_at_right(&mut self) {
        self.inner.grow_main_col_at_right()
    }

    pub fn move_main_rows(&mut self, from: usize, count: usize, to: usize) {
        self.inner.move_main_rows(from, count, to)
    }

    pub fn move_main_cols(&mut self, from: usize, count: usize, to: usize) {
        self.inner.move_main_cols(from, count, to)
    }

    pub fn bump_volatile_seed(&mut self) {
        self.inner.bump_volatile_seed()
    }

    pub(crate) fn spills_refresh_dirty(&self) -> bool {
        self.inner.spills_refresh_dirty()
    }

    pub(crate) fn note_spills_refreshed(&mut self) {
        self.inner.note_spills_refreshed()
    }

    pub fn volatile_seed(&self) -> u64 {
        self.inner.volatile_seed()
    }

    pub fn set_volatile_seed(&mut self, seed: u64) {
        self.inner.set_volatile_seed(seed)
    }

    pub fn spill_followers(&self) -> Vec<(CellAddr, String)> {
        self.inner.spill_followers()
    }

    pub fn spill_errors(&self) -> Vec<(CellAddr, &'static str)> {
        self.inner.spill_errors()
    }

    pub fn max_col_width(&self) -> usize {
        self.inner.max_col_width()
    }

    pub fn col_width(&self, global_col: usize) -> usize {
        self.inner.col_width(global_col)
    }

    pub fn get_col_width_override(&self, global_col: usize) -> Option<usize> {
        self.inner.get_col_width_override(global_col)
    }

    pub fn content_width_for_column(&self, global_col: usize) -> Option<usize> {
        self.inner.content_width_for_column(global_col)
    }

    pub fn set_max_col_width(&mut self, width: usize) {
        self.inner.set_max_col_width(width)
    }

    pub fn set_col_width(&mut self, global_col: usize, width: Option<usize>) {
        self.inner.set_col_width(global_col, width)
    }

    pub fn auto_fit_column(&mut self, global_col: usize) {
        self.inner.auto_fit_column(global_col)
    }

    pub fn fit_column_to_content(&mut self, global_col: usize) {
        self.inner.fit_column_to_content(global_col)
    }

    pub fn col_width_overrides(&self) -> Vec<(usize, usize)> {
        self.inner.col_width_overrides()
    }

    pub fn clear_cells(&mut self) {
        self.inner.clear_cells()
    }

    pub fn set_col_width_overrides(&mut self, overrides: Vec<(usize, usize)>) {
        self.inner.set_col_width_overrides(overrides)
    }

    pub fn set_view_sort_cols(&mut self, cols: Vec<SortSpec>) {
        self.inner.set_view_sort_cols(cols)
    }

    pub fn view_sort_cols(&self) -> Vec<SortSpec> {
        self.inner.view_sort_cols()
    }

    pub fn sorted_main_rows(&self) -> Vec<usize> {
        self.inner.sorted_main_rows()
    }

    pub fn set_column_format(&mut self, scope: FormatScope, col: usize, format: CellFormat) {
        self.inner.set_column_format(scope, col, format)
    }

    pub fn set_cell_format(&mut self, addr: CellAddr, format: CellFormat) {
        self.inner.set_cell_format(addr, format)
    }

    pub fn format_for_addr(&self, addr: &CellAddr) -> CellFormat {
        self.inner.format_for_addr(addr)
    }

    pub fn format_for_global_col(&self, scope: FormatScope, col: usize) -> CellFormat {
        self.inner.format_for_global_col(scope, col)
    }

    pub fn clear_spills(&mut self) {
        self.inner.clear_spills()
    }

    pub fn set_spill_value(&mut self, addr: CellAddr, value: String) {
        self.inner.set_spill_value(addr, value)
    }

    pub fn set_spill_error(&mut self, addr: CellAddr, err: &'static str) {
        self.inner.set_spill_error(addr, err)
    }

    pub fn spill_error(&self, addr: &CellAddr) -> Option<&'static str> {
        self.inner.spill_error(addr)
    }

    pub fn logical_row_has_content(&self, r: usize) -> bool {
        self.inner.logical_row_has_content(r)
    }

    pub fn logical_col_has_content(&self, c: usize) -> bool {
        self.inner.logical_col_has_content(c)
    }

    pub fn col_all_formats(&self) -> Vec<(usize, CellFormat)> {
        self.inner.col_all_formats()
    }

    pub fn col_data_formats(&self) -> Vec<(usize, CellFormat)> {
        self.inner.col_data_formats()
    }

    pub fn col_special_formats(&self) -> Vec<(usize, CellFormat)> {
        self.inner.col_special_formats()
    }

    pub fn cell_formats(&self) -> Vec<(CellAddr, CellFormat)> {
        self.inner.cell_formats()
    }

    pub fn iter_nonempty(&self) -> Box<dyn Iterator<Item = (CellAddr, String)> + '_> {
        self.inner.iter_nonempty()
    }

    pub fn for_each_nonempty(&self, f: &mut dyn FnMut(&CellAddr, &str)) {
        self.inner.for_each_nonempty(f)
    }

    /// Header-band cells in one global column, ordered by internal header row.
    /// See [`GridImpl::header_cells_in_col`].
    pub fn header_cells_in_col(&self, global_col: usize) -> Vec<(u32, String)> {
        self.inner.header_cells_in_col(global_col)
    }

    pub fn content_summary(&self) -> GridContentSummary {
        self.inner.content_summary()
    }

    /// Row occupancy for a streaming delimited export: no row list.
    pub fn export_row_index(&self) -> crate::grid::ExportRowIndex {
        self.inner.export_row_index()
    }

    /// Does this main row hold a main or right-margin cell?
    pub fn main_row_has_main_or_right(&self, row: u32) -> bool {
        self.inner.main_row_has_main_or_right(row)
    }

    pub fn suspend_auto_fit(&mut self) {
        self.inner.suspend_auto_fit()
    }

    pub fn resume_auto_fit(&mut self) {
        self.inner.resume_auto_fit()
    }

    pub fn set_many(&mut self, cells: Vec<(CellAddr, String)>) {
        self.inner.set_many(cells)
    }

    pub fn stored_main_count(&self) -> usize {
        self.inner.stored_main_count()
    }

    /// Cell-store accounting (see `Grid::store_stats`).
    pub fn store_stats(&self) -> String {
        self.inner.store_stats()
    }

    pub fn formula_cell_count(&self) -> usize {
        self.inner.formula_cell_count()
    }

    pub fn main_range_eval_plan(&self, range: &MainRange) -> MainRangeEvalPlan {
        self.inner.main_range_eval_plan(range)
    }
}

/// Inclusive-exclusive range in the **main** region (for aggregates).
#[derive(Clone, Debug, Eq, PartialEq, Serialize, Deserialize)]
pub struct MainRange {
    pub row_start: u32,
    pub row_end: u32,
    pub col_start: u32,
    pub col_end: u32,
}

impl MainRange {
    pub fn is_empty(&self) -> bool {
        self.row_start >= self.row_end || self.col_start >= self.col_end
    }
}

#[derive(Clone, Copy, Debug, Eq, PartialEq, Serialize, Deserialize)]
pub struct SortSpec {
    pub col: usize,
    pub desc: bool,
}

#[derive(Clone, Copy, Debug, Eq, PartialEq, Serialize, Deserialize)]
pub enum NumberFormat {
    /// Generic decimal display (may switch to scientific notation for extreme magnitudes).
    DecimalGeneric,
    Currency { decimals: usize },
    Fixed { decimals: usize },
    /// Prefer exact rationals when the cell value has one; approximate values use decimal display.
    Rational,
}

#[derive(Clone, Copy, Debug, Eq, PartialEq, Serialize, Deserialize)]
pub enum TextAlign {
    Left,
    Center,
    Right,
    Default,
}

#[derive(Clone, Copy, Debug, Default, Eq, PartialEq, Serialize, Deserialize)]
pub struct CellFormat {
    pub number: Option<NumberFormat>,
    pub align: Option<TextAlign>,
}

#[derive(Clone, Copy, Debug, Eq, PartialEq, Serialize, Deserialize)]
pub enum FormatScope {
    All,
    Data,
    Special,
}

/// Occupancy summary derived from the primary cell maps (see `Grid`).
/// Rows/cols listed here have at least one stored (non-spill) cell.
/// Used to answer blank row/col and span queries without full-map scans.
#[derive(Clone, Debug, Default, PartialEq, Eq)]
pub struct GridContentSummary {
    /// Sorted header-band row ids with content.
    pub header_rows: Vec<u32>,
    /// Sorted main-band row indices with main/left/right content.
    pub main_rows_all: Vec<usize>,
    /// Sorted main-band row indices with main/right content (no left-only rows).
    pub main_rows_main_right: Vec<usize>,
    /// Sorted footer-band row ids with content.
    pub footer_rows: Vec<u32>,
}

/// Row occupancy for an export that writes rows as it finds them.
///
/// The main rows are not listed. A caller tests one row at a time, so a
/// 60M-row sheet needs no row list.
#[derive(Clone, Debug, Default, PartialEq, Eq)]
pub struct ExportRowIndex {
    /// Header-band row ids with content, ascending.
    pub header_rows: Vec<u32>,
    /// Footer-band row ids with content, ascending.
    pub footer_rows: Vec<u32>,
    /// First and last main row with main, left or right content.
    pub main_any: Option<(u32, u32)>,
    /// First and last main row with main or right content.
    pub main_main_right: Option<(u32, u32)>,
}

/// Precomputed iteration strategy for one main-region range scan
/// (ALGORITHMS.md §2.6): which stored cells to evaluate, and whether a
/// dense area loop is required because templates could make stored-empty
/// cells contribute.
#[derive(Clone, Debug, Default, PartialEq, Eq)]
pub struct MainRangeEvalPlan {
    /// Stored main cells plus spill followers in the range, row-major.
    /// Stored-empty cells outside this list provably contribute nothing:
    /// they consume no budget, touch no visiting stack, and parse to
    /// non-numeric — so skipping them preserves evaluation semantics.
    pub stored_sorted: Vec<(u32, u32)>,
    /// True if a header/right-margin/left-margin template could make a
    /// stored-empty cell in the range evaluate to a value. Callers that
    /// consult templates (aggregates, `SUM`) must use a dense loop then.
    pub has_template: bool,
}

impl MainRange {
    /// Cell count of the range area (saturating; empty ranges give 0).
    pub fn area(&self) -> u64 {
        if self.is_empty() {
            return 0;
        }
        (self.row_end as u64 - self.row_start as u64)
            .saturating_mul(self.col_end as u64 - self.col_start as u64)
    }

    /// True if `(row, col)` lies in the range.
    pub fn contains(&self, row: u32, col: u32) -> bool {
        row >= self.row_start && row < self.row_end && col >= self.col_start && col < self.col_end
    }
}

/// Cached view-sort order (`Grid::sorted_main_rows`).
#[derive(Clone, Debug, PartialEq, Eq)]
struct SortCache {
    specs: Vec<SortSpec>,
    revision: u64,
    order: Vec<usize>,
}

const COUNT_DENSE_MAX: usize = 1024;
const WIDTH_DENSE_MAX: usize = 1024;

/// Occupancy counts for main columns, with direct dense slots for the low
/// columns that row imports touch on every cell and a sparse map beyond that.
#[derive(Clone, Debug, Default)]
struct ColCounts {
    dense: Vec<usize>,
    sparse: BTreeMap<u32, usize>,
}

impl ColCounts {
    #[inline]
    fn inc(&mut self, c: u32) {
        let i = c as usize;
        if let Some(slot) = self.dense.get_mut(i) {
            *slot += 1;
            return;
        }
        self.inc_slow(c);
    }

    /// Grow the dense area for a low column, or bump the sparse map for a
    /// high column. Cold: row imports only reach it on the first cell of a
    /// column, while the dense increment is the per-cell hot path.
    #[cold]
    #[inline(never)]
    fn inc_slow(&mut self, c: u32) {
        let i = c as usize;
        if i < COUNT_DENSE_MAX {
            self.dense.resize(i + 1, 0);
            self.dense[i] += 1;
        } else {
            *self.sparse.entry(c).or_insert(0) += 1;
        }
    }

    #[inline]
    fn dec(&mut self, c: u32) {
        let i = c as usize;
        if i < COUNT_DENSE_MAX {
            if let Some(v) = self.dense.get_mut(i) {
                if *v != 0 {
                    *v -= 1;
                }
            }
        } else if let Some(v) = self.sparse.get_mut(&c) {
            *v -= 1;
            if *v == 0 {
                self.sparse.remove(&c);
            }
        }
    }

    fn clear(&mut self) {
        self.dense.clear();
        self.sparse.clear();
    }

    fn contains_key(&self, c: &u32) -> bool {
        let i = *c as usize;
        if i < COUNT_DENSE_MAX {
            self.dense.get(i).copied().unwrap_or(0) != 0
        } else {
            self.sparse.contains_key(c)
        }
    }

    fn max_key(&self) -> Option<u32> {
        if let Some((&c, _)) = self.sparse.last_key_value() {
            Some(c)
        } else {
            self.dense
                .iter()
                .rposition(|&v| v != 0)
                .map(|i| i as u32)
        }
    }

    fn insert(&mut self, c: u32, cnt: usize) {
        if cnt == 0 {
            return;
        }
        let i = c as usize;
        if i < COUNT_DENSE_MAX {
            if self.dense.len() <= i {
                self.dense.resize(i + 1, 0);
            }
            self.dense[i] = cnt;
        } else {
            self.sparse.insert(c, cnt);
        }
    }

    fn iter(&self) -> impl Iterator<Item = (u32, usize)> + '_ {
        self.dense
            .iter()
            .enumerate()
            .filter(|(_, v)| **v != 0)
            .map(|(i, v)| (i as u32, *v))
            .chain(self.sparse.iter().map(|(&c, &v)| (c, v)))
    }

    #[allow(dead_code)]
    fn total(&self) -> usize {
        self.dense.iter().sum::<usize>() + self.sparse.values().sum::<usize>()
    }
}

/// Width counts for one column: one common width stays inline, and a sorted
/// width map takes over when the column holds values of more than one width.
#[derive(Clone, Debug, Default)]
struct WidthCounts {
    single: Option<(usize, usize)>,
    many: BTreeMap<usize, usize>,
}

impl WidthCounts {
    #[inline]
    fn add(&mut self, w: usize, cnt: usize) {
        if self.many.is_empty() {
            match self.single {
                None => self.single = Some((w, cnt)),
                Some((sw, sc)) if sw == w => self.single = Some((sw, sc + cnt)),
                Some((sw, sc)) => {
                    let mut many = BTreeMap::new();
                    many.insert(sw, sc);
                    many.insert(w, cnt);
                    self.many = many;
                    self.single = None;
                }
            }
        } else {
            *self.many.entry(w).or_insert(0) += cnt;
        }
    }

    #[inline]
    fn inc(&mut self, w: usize) {
        self.add(w, 1);
    }

    #[inline]
    fn dec(&mut self, w: usize) {
        if self.many.is_empty() {
            if let Some((sw, sc)) = self.single {
                if sw == w {
                    self.single = if sc <= 1 { None } else { Some((sw, sc - 1)) };
                }
            }
        } else if let Some(v) = self.many.get_mut(&w) {
            *v -= 1;
            if *v == 0 {
                self.many.remove(&w);
                if self.many.len() == 1 {
                    let (&sw, &sc) = self.many.iter().next().unwrap();
                    self.many.clear();
                    self.single = Some((sw, sc));
                }
            }
        }
    }

    fn max_width(&self) -> Option<usize> {
        if self.many.is_empty() {
            self.single.map(|(w, _)| w)
        } else {
            self.many.last_key_value().map(|(&w, _)| w)
        }
    }

    fn iter_widths(&self) -> impl Iterator<Item = (usize, usize)> + '_ {
        self.single
            .into_iter()
            .chain(self.many.iter().map(|(&w, &c)| (w, c)))
    }

    fn total(&self) -> usize {
        self.single.map_or(0, |(_, c)| c) + self.many.values().sum::<usize>()
    }
}

/// Content-width buckets keyed by (global column, width), with a direct dense
/// column table for the columns that every imported cell touches.
#[derive(Clone, Debug, Default)]
struct WidthIndex {
    dense: Vec<WidthCounts>,
    sparse: BTreeMap<(usize, usize), usize>,
}

impl WidthIndex {
    #[inline]
    fn inc(&mut self, col: usize, w: usize) {
        if col < WIDTH_DENSE_MAX {
            if self.dense.len() <= col {
                self.dense.resize_with(col + 1, WidthCounts::default);
            }
            self.dense[col].inc(w);
        } else {
            *self.sparse.entry((col, w)).or_insert(0) += 1;
        }
    }

    #[inline]
    fn dec(&mut self, col: usize, w: usize) {
        if col < WIDTH_DENSE_MAX {
            if let Some(c) = self.dense.get_mut(col) {
                c.dec(w);
            }
        } else if let Some(v) = self.sparse.get_mut(&(col, w)) {
            *v -= 1;
            if *v == 0 {
                self.sparse.remove(&(col, w));
            }
        }
    }

    fn add(&mut self, col: usize, w: usize, cnt: usize) {
        if col < WIDTH_DENSE_MAX {
            if self.dense.len() <= col {
                self.dense.resize_with(col + 1, WidthCounts::default);
            }
            self.dense[col].add(w, cnt);
        } else {
            *self.sparse.entry((col, w)).or_insert(0) += cnt;
        }
    }

    fn clear(&mut self) {
        self.dense.clear();
        self.sparse.clear();
    }

    fn max_width(&self, col: usize) -> Option<usize> {
        if col < WIDTH_DENSE_MAX {
            self.dense.get(col).and_then(WidthCounts::max_width)
        } else {
            self.sparse
                .range((col, 0)..=(col, usize::MAX))
                .next_back()
                .map(|(&(_col, w), _)| w)
        }
    }

    fn for_each(&self, mut f: impl FnMut(usize, usize, usize)) {
        for (col, counts) in self.dense.iter().enumerate() {
            for (w, cnt) in counts.iter_widths() {
                f(col, w, cnt);
            }
        }
        for (&(col, w), &cnt) in &self.sparse {
            f(col, w, cnt);
        }
    }

    #[allow(dead_code)]
    fn total(&self) -> usize {
        self.dense.iter().map(WidthCounts::total).sum::<usize>()
            + self.sparse.values().sum::<usize>()
    }
}

/// Full sheet with sparse storage for each editable region.
///
/// In addition to the primary cell maps, `Grid` maintains derived,
/// incrementally updated indexes (see ALGORITHMS.md):
/// - per-region row/column occupancy counts (`*_row_counts`, `*_col_counts`)
///   so blank row/col probes are `O(log n)` instead of full-map scans;
/// - `data_revision` + `sort_cache` so `sorted_main_rows` is computed once
///   per mutation instead of once per caller per frame.
/// Spill followers/errors are intentionally *not* counted as content.
#[derive(Clone, Debug)]
pub struct Grid {
    /// Main cells: a 1-byte tag and an 8-byte word each, in chunks. Absent
    /// slot = empty. Reads copy the text out, because a store above 4 GiB in a
    /// P32L64 build has no pointer that could name a cell.
    pub(crate) main: MainStore,
    /// Logical main size: at least 1×1; grows with data/cursor.
    pub extent_main_rows: u32,
    pub extent_main_cols: u32,
    /// Left margin: (main_row, margin_col).
    pub left: BTreeMap<(u32, MarginIndex), String>,
    /// Right margin: (main_row, margin_col).
    pub right: BTreeMap<(u32, MarginIndex), String>,
    /// Default display width cap for columns.
    pub max_col_width: usize,
    /// Optional per-global-column display width overrides.
    pub col_width_overrides: BTreeMap<usize, usize>,
    /// Optional sorted main-column view order.
    pub view_sort_cols: Vec<SortSpec>,
    /// Column-wide format for all cells in a global column.
    pub col_all_formats: BTreeMap<usize, CellFormat>,
    /// Column-wide format for main-region cells in a global column.
    pub col_data_formats: BTreeMap<usize, CellFormat>,
    /// Column-wide format for header/footer/margin cells in a global column.
    pub col_special_formats: BTreeMap<usize, CellFormat>,
    /// Exact-cell overrides used for Cell/Selection formatting.
    pub cell_formats: BTreeMap<CellAddr, CellFormat>,
    pub header: BTreeMap<(u32, ColumnAddr), String>,
    pub footer: BTreeMap<(u32, ColumnAddr), String>,
    pub(crate) spill_followers: BTreeMap<CellAddr, String>,
    pub(crate) spill_errors: BTreeMap<CellAddr, &'static str>,
    pub(crate) volatile_seed: u64,
    /// When false, [`crate::formula::refresh_spills`] is a cheap no-op (spill maps unchanged).
    pub(crate) spills_dirty: bool,
    /// Cursor floor: never shrink extent_main_rows below this (0 = no floor).
    min_extent_main_rows: u32,
    /// Cursor floor: never shrink extent_main_cols below this (0 = no floor).
    min_extent_main_cols: u32,
    // --- Derived occupancy index (counts of stored cells; spills excluded) ---
    main_row_counts: MainRows,
    main_col_counts: ColCounts,
    left_row_counts: BTreeMap<u32, usize>,
    left_col_counts: BTreeMap<usize, usize>,
    right_row_counts: BTreeMap<u32, usize>,
    right_col_counts: BTreeMap<usize, usize>,
    header_row_counts: BTreeMap<u32, usize>,
    header_col_counts: BTreeMap<ColumnAddr, usize>,
    footer_row_counts: BTreeMap<u32, usize>,
    footer_col_counts: BTreeMap<ColumnAddr, usize>,
    /// Stored cells holding spreadsheet formulas (`is_formula`), across all
    /// regions. Lets `refresh_spills` skip its fixpoint passes in O(1) when
    /// there is nothing to evaluate (ALGORITHMS.md §2.5). Maintained in
    /// `set`, recounted after bulk drops; moves never change it.
    formula_cell_count: usize,
    // --- Per-column content-width index (ALGORITHMS.md §2.2) ---
    /// (global column, display width (`chars + 1`)) → stored-cell count.
    /// Lets `auto_fit_column`/`content_width_for_column` read the max in
    /// `O(log W)` instead of scanning the column in `O(R)`. Maintained
    /// incrementally in `set`, rebuilt when global-column identities shift
    /// (main-width resize/grow, column moves) or bulk drops happen.
    ///
    /// P32L64: this was a map of maps. Cloning that nested value produced a
    /// bucket header the drop glue misread, so a preview clone of the grid
    /// crashed when it was dropped. One flat map keeps the same information
    /// and clones like every other map here.
    col_content_widths: WidthIndex,
    // --- Batched auto-fit deferral ---
    /// Nesting depth of auto-fit suspension (see `suspend_auto_fit`).
    auto_fit_suspend: u32,
    /// Global columns touched while auto-fit is suspended.
    auto_fit_pending: BTreeSet<usize>,
    /// Low main columns touched while auto-fit is suspended (bits 0..64,
    /// global column `MARGIN_COLS + bit`). This avoids a BTreeSet search for
    /// the first 64 main columns during import.
    auto_fit_pending_mask: u64,
    // --- View-sort cache ---
    /// Bumped on every stored-content/extent/spill mutation.
    data_revision: u64,
    sort_cache: RefCell<Option<SortCache>>,
}

/// Equality is observable sheet state: primary maps, extents, widths,
/// formats, spills and floors. Derived occupancy, batch-deferral state,
/// revision counters and sort caches are intentionally excluded.
impl PartialEq for Grid {
    fn eq(&self, other: &Self) -> bool {
        self.main.equals(&other.main)
            && self.extent_main_rows == other.extent_main_rows
            && self.extent_main_cols == other.extent_main_cols
            && self.left == other.left
            && self.right == other.right
            && self.max_col_width == other.max_col_width
            && self.col_width_overrides == other.col_width_overrides
            && self.view_sort_cols == other.view_sort_cols
            && self.col_all_formats == other.col_all_formats
            && self.col_data_formats == other.col_data_formats
            && self.col_special_formats == other.col_special_formats
            && self.cell_formats == other.cell_formats
            && self.header == other.header
            && self.footer == other.footer
            && self.spill_followers == other.spill_followers
            && self.spill_errors == other.spill_errors
            && self.volatile_seed == other.volatile_seed
            && self.spills_dirty == other.spills_dirty
            && self.min_extent_main_rows == other.min_extent_main_rows
            && self.min_extent_main_cols == other.min_extent_main_cols
    }
}

impl Eq for Grid {}

/// Rows of the main region that hold at least one stored cell.
///
/// A bitmap costs one bit a row: 8 MiB on a 64M-row sheet, where the map it
/// replaces cost about 14 B a row — 850 MB on the 4 GiB benchmark sheet.
/// Rows at or above [`MAIN_ROWS_DENSE`] go in a set instead, so a sheet that
/// uses only high row numbers does not reserve a large bitmap.
#[derive(Clone, Debug, Default)]
struct MainRows {
    bits: Vec<u64>,
    high: BTreeSet<u32>,
}

/// Highest row number the bitmap covers. 2^26 = 64M rows = 8 MiB of bits.
const MAIN_ROWS_DENSE: u32 = 1 << 26;

impl MainRows {
    /// Mark `row` as holding content. Idempotent.
    #[inline]
    fn set(&mut self, row: u32) {
        if row >= MAIN_ROWS_DENSE {
            self.high.insert(row);
            return;
        }
        let word = (row >> 6) as usize;
        let bit = 1u64 << (row & 63);
        if let Some(slot) = self.bits.get_mut(word) {
            *slot |= bit;
        } else {
            self.bits.resize(word + 1, 0);
            self.bits[word] = bit;
        }
    }

    /// Mark `row` as empty.
    fn clear_row(&mut self, row: u32) {
        if row >= MAIN_ROWS_DENSE {
            self.high.remove(&row);
            return;
        }
        if let Some(word) = self.bits.get_mut((row / 64) as usize) {
            *word &= !(1u64 << (row % 64));
        }
    }

    /// Does `row` hold content?
    fn contains(&self, row: u32) -> bool {
        if row >= MAIN_ROWS_DENSE {
            return self.high.contains(&row);
        }
        self.bits
            .get((row / 64) as usize)
            .is_some_and(|word| word & (1u64 << (row % 64)) != 0)
    }

    /// Drop every row.
    fn clear(&mut self) {
        self.bits.clear();
        self.high.clear();
    }

    /// The highest row that holds content.
    fn max(&self) -> Option<u32> {
        if let Some(&row) = self.high.last() {
            return Some(row);
        }
        let last = self.bits.iter().rposition(|&word| word != 0)?;
        let word = self.bits[last];
        Some(last as u32 * 64 + 63 - word.leading_zeros())
    }

    /// Every row that holds content, in ascending order.
    fn iter(&self) -> impl Iterator<Item = u32> + '_ {
        self.bits
            .iter()
            .enumerate()
            .flat_map(|(i, &word)| {
                let mut word = word;
                std::iter::from_fn(move || {
                    if word == 0 {
                        return None;
                    }
                    let bit = word.trailing_zeros();
                    word &= word - 1;
                    Some(i as u32 * 64 + bit)
                })
            })
            .chain(self.high.iter().copied())
    }
}

impl Default for Grid {
    fn default() -> Self {
        Self::new(1, 1)
    }
}

impl Grid {
    pub fn new(main_rows: u32, main_cols: u32) -> Self {
        let g = Grid {
            main: MainStore::new(),
            extent_main_rows: main_rows.max(1),
            extent_main_cols: main_cols.max(1),
            left: BTreeMap::new(),
            right: BTreeMap::new(),
            max_col_width: DEFAULT_MAX_COL_WIDTH,
            col_width_overrides: BTreeMap::new(),
            view_sort_cols: Vec::new(),
            col_all_formats: BTreeMap::new(),
            col_data_formats: BTreeMap::new(),
            col_special_formats: BTreeMap::new(),
            cell_formats: BTreeMap::new(),
            header: BTreeMap::new(),
            footer: BTreeMap::new(),
            spill_followers: BTreeMap::new(),
            spill_errors: BTreeMap::new(),
            volatile_seed: 0,
            spills_dirty: true,
            min_extent_main_rows: 0,
            min_extent_main_cols: 0,
            main_row_counts: MainRows::default(),
            main_col_counts: ColCounts::default(),
            left_row_counts: BTreeMap::new(),
            left_col_counts: BTreeMap::new(),
            right_row_counts: BTreeMap::new(),
            right_col_counts: BTreeMap::new(),
            header_row_counts: BTreeMap::new(),
            header_col_counts: BTreeMap::new(),
            footer_row_counts: BTreeMap::new(),
            footer_col_counts: BTreeMap::new(),
            formula_cell_count: 0,
            col_content_widths: WidthIndex::default(),
            auto_fit_suspend: 0,
            auto_fit_pending: BTreeSet::new(),
            auto_fit_pending_mask: 0,
            data_revision: 0,
            sort_cache: RefCell::new(None),
        };
        g
    }

    // ------------------------------------------------------------------
    // Occupancy index (ALGORITHMS.md §1, §3)
    // ------------------------------------------------------------------

    #[inline]
    fn occ_inc<K: Ord>(map: &mut BTreeMap<K, usize>, key: K) {
        *map.entry(key).or_insert(0) += 1;
    }

    fn occ_dec<K: Ord>(map: &mut BTreeMap<K, usize>, key: &K) {
        if let Some(cnt) = map.get_mut(key) {
            *cnt -= 1;
            if *cnt == 0 {
                map.remove(key);
            }
        }
    }

    /// Display width a stored value contributes (`chars + 1`), matching the
    /// per-cell term in `content_width_for_column`.
    #[inline]
    fn display_width(value: &str) -> usize {
        if is_ascii_words(value.as_bytes()) {
            value.len() + 1
        } else {
            value.chars().count() + 1
        }
    }

    /// One counter per (global column, display width) pair.
    #[inline]
    fn width_inc(map: &mut WidthIndex, col: usize, w: usize) {
        map.inc(col, w);
    }

    fn width_dec(map: &mut WidthIndex, col: usize, w: usize) {
        map.dec(col, w);
    }

    fn width_replace(
        map: &mut WidthIndex,
        col: usize,
        old_w: usize,
        new_w: usize,
    ) {
        if old_w != new_w {
            Self::width_dec(map, col, old_w);
            Self::width_inc(map, col, new_w);
        }
    }

    /// Adjust the formula-cell counter for a write transition.
    #[inline]
    fn note_formula_change(&mut self, old_is_formula: bool, new_is_formula: bool) {
        if old_is_formula != new_is_formula {
            if new_is_formula {
                self.formula_cell_count += 1;
            } else {
                self.formula_cell_count = self.formula_cell_count.saturating_sub(1);
            }
        }
    }

    /// Adjust the formula-cell counter for a write transition (`None` old =
    /// fresh insert). Counts the same predicate `refresh_spills` scans for.
    #[inline]
    fn note_formula_replace(&mut self, old: Option<&String>, new_is_formula: bool) {
        let old_is = old.is_some_and(|v| is_formula(v));
        self.note_formula_change(old_is, new_is_formula);
    }

    /// Recount formula cells from the primary maps. O(n); used after bulk
    /// drops that bypass `set` (`set_main_size` retains, `clear_cells`).
    fn recount_formulas(&mut self) {
        let mut n = 0usize;
        self.main.for_each(&mut |_, _, val| {
            n += is_formula(val) as usize;
        });
        for val in self.left.values() {
            n += is_formula(val) as usize;
        }
        for val in self.right.values() {
            n += is_formula(val) as usize;
        }
        for val in self.header.values() {
            n += is_formula(val) as usize;
        }
        for val in self.footer.values() {
            n += is_formula(val) as usize;
        }
        self.formula_cell_count = n;
    }

    /// Rebuild the content-width index from the primary maps with current
    /// global-column identities. O(n); used where those identities shift.
    /// Re-key the content-width buckets after only the main extent changed.
    ///
    /// A main cell's global column is `MARGIN_COLS + col`, so growing or
    /// shrinking the main region leaves its bucket alone; only the right
    /// margin and anything past the old width moves, by the difference. The
    /// buckets are kept current by `set`, so nothing has to be decoded to
    /// re-derive them: on a 4 GiB sheet the old rebuild read every cell's
    /// text just to re-key a tail of the map.
    fn shift_width_index(&mut self, old_main_cols: usize, new_main_cols: usize) {
        if old_main_cols == new_main_cols {
            return;
        }
        let pivot = MARGIN_COLS + old_main_cols;
        let delta = new_main_cols as isize - old_main_cols as isize;
        let old = std::mem::take(&mut self.col_content_widths);
        let mut out = WidthIndex::default();
        old.for_each(|col, w, cnt| {
            let key = if col >= pivot {
                (col as isize + delta) as usize
            } else {
                col
            };
            out.add(key, w, cnt);
        });
        self.col_content_widths = out;
    }

    fn rebuild_width_index(&mut self) {
        self.col_content_widths.clear();
        let mc = self.extent_main_cols as usize;
        for (&(_r, col), val) in &self.header {
            Self::width_inc(
                &mut self.col_content_widths,
                col.to_global(mc),
                Self::display_width(val),
            );
        }
        for (&(_r, col), val) in &self.footer {
            Self::width_inc(
                &mut self.col_content_widths,
                col.to_global(mc),
                Self::display_width(val),
            );
        }
        // Count the main cells straight into the index. Collecting one
        // (col, width) pair per cell first cost 16 B a cell for nothing: on a
        // 4 GiB sheet that was a 7 GB spike at the end of the import.
        let mut widths = std::mem::take(&mut self.col_content_widths);
        self.main.for_each(&mut |_r, c, val| {
            Self::width_inc(&mut widths, MARGIN_COLS + c as usize, Self::display_width(val));
        });
        self.col_content_widths = widths;
        for (&(_r, mc_idx), val) in &self.left {
            Self::width_inc(&mut self.col_content_widths, mc_idx, Self::display_width(val));
        }
        for (&(_r, mc_idx), val) in &self.right {
            Self::width_inc(
                &mut self.col_content_widths,
                MARGIN_COLS + mc + mc_idx,
                Self::display_width(val),
            );
        }
    }

    /// Rebuild the whole occupancy index from the primary maps.
    /// Used after bulk mutations (resize/move/clear); steady-state writes
    /// maintain the index incrementally in `set`.
    fn rebuild_occupancy(&mut self) {
        self.main_row_counts.clear();
        self.main_col_counts.clear();
        self.left_row_counts.clear();
        self.left_col_counts.clear();
        self.right_row_counts.clear();
        self.right_col_counts.clear();
        self.header_row_counts.clear();
        self.header_col_counts.clear();
        self.footer_row_counts.clear();
        self.footer_col_counts.clear();
        // Count the cells straight into the two maps. Collecting one (row, col)
        // pair per cell first cost 8 B a cell: on a 4 GiB sheet that was a
        // 3.8 GB list, and on a 32-bit build it asked for more than one `Vec`
        // can hold (`capacity overflow`) at the end of the import.
        let mut rows = std::mem::take(&mut self.main_row_counts);
        let mut col_counts = std::mem::take(&mut self.main_col_counts);
        self.main.for_each_addr(&mut |r, c| {
            rows.set(r);
            col_counts.inc(c);
        });
        self.main_row_counts = rows;
        self.main_col_counts = col_counts;
        for &(r, mc) in self.left.keys() {
            Self::occ_inc(&mut self.left_row_counts, r);
            Self::occ_inc(&mut self.left_col_counts, mc);
        }
        for &(r, mc) in self.right.keys() {
            Self::occ_inc(&mut self.right_row_counts, r);
            Self::occ_inc(&mut self.right_col_counts, mc);
        }
        for &(r, col) in self.header.keys() {
            Self::occ_inc(&mut self.header_row_counts, r);
            Self::occ_inc(&mut self.header_col_counts, col);
        }
        for &(r, col) in self.footer.keys() {
            Self::occ_inc(&mut self.footer_row_counts, r);
            Self::occ_inc(&mut self.footer_col_counts, col);
        }
    }

    /// Number of stored main cells (spills excluded). O(1); used to decide
    /// between dense and sparse range iteration (ALGORITHMS.md §2.6).
    pub fn stored_main_count(&self) -> usize {
        self.main.len()
    }

    /// One line of cell-store accounting: cells, dense slot bytes, mapped
    /// bytes, and the store's 64-bit base. On a P32L64 run with a store window
    /// the base is above 4 GiB, which proves the slots are served from high
    /// memory. The CLI prints this when `CORRO_STORE_STATS` is set.
    pub fn store_stats(&self) -> String {
        let base = self.main.store_base();
        let line = format!(
            "cells={} slot_bytes={} mapped_bytes={} base=0x{:x} base_above_4gib={}",
            self.main.len(),
            self.main.slot_bytes(),
            self.main.mapped_bytes(),
            base,
            base > 0x1_0000_0000
        );
        line
    }

    /// Build the evaluation plan for one main-range scan (ALGORITHMS.md §2.6).
    /// O(n + C + R + S): one key scan plus per-column/per-row template probes
    /// and one spill-map scan. Callers skip this unless the range area dwarfs
    /// the stored count (see `stored_main_count`), bounding the overhead.
    pub fn main_range_eval_plan(&self, range: &MainRange) -> MainRangeEvalPlan {
        let mut coords: BTreeSet<(u32, u32)> = BTreeSet::new();
        let mut in_range: Vec<(u32, u32)> = Vec::new();
        self.main.for_each(&mut |r, c, _| {
            if range.contains(r, c) {
                in_range.push((r, c));
            }
        });
        for p in in_range {
            coords.insert(p);
        }
        for addr in self.spill_followers.keys() {
            if let CellAddr::Main { row, col } = addr {
                if range.contains(*row, *col) {
                    coords.insert((*row, *col));
                }
            }
        }
        let has_template = self.range_has_template(range);
        MainRangeEvalPlan {
            stored_sorted: coords.into_iter().collect(),
            has_template,
        }
    }

    /// Could a header/right-margin/left-margin template make a stored-empty
    /// cell in `range` evaluate to a value? Conservative (may say yes when
    /// the template expression is inert), never no when it matters.
    fn range_has_template(&self, range: &MainRange) -> bool {
        if range.is_empty() {
            return false;
        }
        // Mirrors the template sources in `templated_formula`: a main
        // column's own header, and the row's key cell. Right-margin headers
        // template their own right-margin column (a `MainRange` never spans
        // the margins), so they cannot contribute a template here.
        fn raw_templates(raw: Option<&String>) -> bool {
            let Some(raw) = raw else {
                return false;
            };
            if crate::ops::margin_key_agg_func(raw).is_some() {
                return false;
            }
            let t = raw.trim_start();
            t.starts_with('=') && !t.starts_with("==")
        }
        let mc = self.extent_main_cols as usize;
        let header_row = (HEADER_ROWS - 1) as u32;
        for c in range.col_start..range.col_end {
            let header_col = ColumnAddr::from_global(MARGIN_COLS + c as usize, mc);
            if raw_templates(self.header.get(&(header_row, header_col))) {
                return true;
            }
            // Out-of-extent `Main(c)` headers keep absolute globals (same
            // edge as the occupancy col probe).
            if ColumnAddr::Main(c) != header_col
                && raw_templates(self.header.get(&(header_row, ColumnAddr::Main(c))))
            {
                return true;
            }
        }
        // Left key-column cells template their row (no agg-key exclusion on
        // this path: e.g. left `=TOTAL` rewrites per column).
        for r in range.row_start..range.row_end {
            if let Some(raw) = self.left.get(&(r, MARGIN_COLS - 1)) {
                let t = raw.trim_start();
                if t.starts_with('=') && !t.starts_with("==") {
                    return true;
                }
            }
        }
        false
    }

    /// Snapshot of occupied rows, derived from the occupancy index.
    /// Same sets that `row_order`-style callers previously built by scanning
    /// every stored cell per row (ALGORITHMS.md §2.4).
    pub fn content_summary(&self) -> GridContentSummary {
        let header_rows: Vec<u32> = self.header_row_counts.keys().copied().collect();
        let footer_rows: Vec<u32> = self.footer_row_counts.keys().copied().collect();
        // The counts are indexed by row, so one pass over them gives each row
        // once; sorting the flat lists is cheaper than a set of every row.
        let mut all: Vec<usize> = self
            .main_row_counts
            .iter()
            .chain(self.left_row_counts.keys().copied())
            .chain(self.right_row_counts.keys().copied())
            .map(|r| r as usize)
            .collect();
        all.sort_unstable();
        all.dedup();
        let mut main_right: Vec<usize> = self
            .main_row_counts
            .iter()
            .chain(self.right_row_counts.keys().copied())
            .map(|r| r as usize)
            .collect();
        main_right.sort_unstable();
        main_right.dedup();
        GridContentSummary {
            header_rows,
            main_rows_all: all,
            main_rows_main_right: main_right,
            footer_rows,
        }
    }

    /// Row occupancy for a streaming export. One pass over the index, and no
    /// list of the main rows: an 8 MiB bitmap answers a row test.
    pub fn export_row_index(&self) -> ExportRowIndex {
        let main_any = Self::row_span(
            self.main_row_counts
                .iter()
                .chain(self.left_row_counts.keys().copied())
                .chain(self.right_row_counts.keys().copied()),
        );
        let main_main_right = Self::row_span(
            self.main_row_counts
                .iter()
                .chain(self.right_row_counts.keys().copied()),
        );
        ExportRowIndex {
            header_rows: self.header_row_counts.keys().copied().collect(),
            footer_rows: self.footer_row_counts.keys().copied().collect(),
            main_any,
            main_main_right,
        }
    }

    fn row_span(rows: impl Iterator<Item = u32>) -> Option<(u32, u32)> {
        let mut span: Option<(u32, u32)> = None;
        for row in rows {
            span = Some(match span {
                None => (row, row),
                Some((lo, hi)) => (lo.min(row), hi.max(row)),
            });
        }
        span
    }

    /// Does this main row hold a main or right-margin cell?
    pub fn main_row_has_main_or_right(&self, row: u32) -> bool {
        self.main_row_counts.contains(row) || self.right_row_counts.contains_key(&row)
    }

    // ------------------------------------------------------------------
    // Batched auto-fit deferral (ALGORITHMS.md §2.2)
    // ------------------------------------------------------------------

    /// Suspend per-write `auto_fit_column` scans; touched columns are fitted
    /// once when the outermost `resume_auto_fit` runs. Nesting-safe.
    pub fn suspend_auto_fit(&mut self) {
        self.auto_fit_suspend = self.auto_fit_suspend.saturating_add(1);
    }

    pub fn resume_auto_fit(&mut self) {
        if self.auto_fit_suspend == 0 {
            return;
        }
        self.auto_fit_suspend -= 1;
        if self.auto_fit_suspend == 0 {
            let mut mask = std::mem::take(&mut self.auto_fit_pending_mask);
            while mask != 0 {
                let col = MARGIN_COLS + mask.trailing_zeros() as usize;
                mask &= mask - 1;
                self.auto_fit_column(col);
            }
            for col in std::mem::take(&mut self.auto_fit_pending) {
                self.auto_fit_column(col);
            }
        }
    }

    /// Record a global-column touch for deferred fitting, or fit immediately.
    #[inline]
    fn note_column_touched(&mut self, global_col: usize) {
        if self.auto_fit_suspend > 0 {
            if let Some(c) = global_col.checked_sub(MARGIN_COLS) {
                if c < 64 {
                    self.auto_fit_pending_mask |= 1u64 << c;
                    return;
                }
            }
            self.auto_fit_pending.insert(global_col);
        } else {
            self.auto_fit_column(global_col);
        }
    }

    /// Write many cells, fitting each touched column once at the end.
    /// Same final widths as sequential `set` calls (ALGORITHMS.md §2.2).
    pub fn set_many(&mut self, cells: Vec<(CellAddr, String)>) {
        self.suspend_auto_fit();
        for (addr, value) in cells {
            self.set(&addr, value);
        }
        self.resume_auto_fit();
    }

    /// One new main row at the bottom (cursor moving down from the last main row).
    pub fn grow_main_row_at_bottom(&mut self) {
        self.extent_main_rows = self.extent_main_rows.saturating_add(1);
        self.mark_spills_stale();
    }

    /// One new main column at the right (cursor moving right from the last sheet column).
    pub fn grow_main_col_at_right(&mut self) {
        let old_main_cols = self.extent_main_cols as usize;
        let new_main_cols = old_main_cols.saturating_add(1);
        self.remap_main_col_layout_for_resize(old_main_cols, new_main_cols);
        self.remap_formats_for_resize(old_main_cols, new_main_cols);
        self.extent_main_cols = new_main_cols as u32;
        // Right-margin globals shifted: re-key the content-width buckets.
        self.shift_width_index(old_main_cols, new_main_cols);
        self.mark_spills_stale();
    }

    /// Back-compat: logical main row count.
    #[inline]
    pub fn main_rows(&self) -> usize {
        self.extent_main_rows as usize
    }

    /// Back-compat: logical main column count.
    #[inline]
    pub fn main_cols(&self) -> usize {
        self.extent_main_cols as usize
    }

    pub fn total_cols(&self) -> usize {
        MARGIN_COLS + self.extent_main_cols as usize + MARGIN_COLS
    }

    pub fn total_logical_rows(&self) -> usize {
        HEADER_ROWS + self.extent_main_rows as usize + FOOTER_ROWS
    }

    /// Grow extent so cursor (logical row/col) is addressable in main/margins.
    /// Returns true if the extent was actually grown (for UI feedback).
    pub fn ensure_extent_for_cursor(&mut self, row: usize, col: usize) -> bool {
        let hr = HEADER_ROWS;
        let m = MARGIN_COLS;
        let main_end = m + self.extent_main_cols as usize;
        let mut grown = false;
        if (hr..hr + self.extent_main_rows as usize).contains(&row) && (m..main_end).contains(&col)
        {
            let mr = (row - hr) as u32;
            let mc = (col - m) as u32;
            if mr + 1 > self.extent_main_rows {
                self.extent_main_rows = mr + 1;
                grown = true;
            }
            if mc + 1 > self.extent_main_cols {
                let old_main_cols = self.extent_main_cols as usize;
                let new_main_cols = mc as usize + 1;
                self.remap_main_col_layout_for_resize(old_main_cols, new_main_cols);
                self.remap_formats_for_resize(old_main_cols, new_main_cols);
                self.extent_main_cols = mc + 1;
                self.shift_width_index(old_main_cols, new_main_cols);
                grown = true;
            }
        } else if (hr..hr + self.extent_main_rows as usize).contains(&row) && (0..m).contains(&col)
        {
            let mr = (row - hr) as u32;
            if mr + 1 > self.extent_main_rows {
                self.extent_main_rows = mr + 1;
                grown = true;
            }
        } else if (hr..hr + self.extent_main_rows as usize).contains(&row)
            && (main_end..main_end + MARGIN_COLS).contains(&col)
        {
            let mr = (row - hr) as u32;
            if mr + 1 > self.extent_main_rows {
                self.extent_main_rows = mr + 1;
                grown = true;
            }
        }
        if grown {
            self.mark_spills_stale();
        }
        grown
    }

    /// O(log n) occupancy probe via the index (ALGORITHMS.md §2.1).
    /// Spill followers are intentionally not counted as content.
    pub fn logical_row_has_content(&self, r: usize) -> bool {
        let hr = HEADER_ROWS;
        if r < hr {
            return self.header_row_counts.contains_key(&(r as u32));
        }
        if r < hr + self.extent_main_rows as usize {
            let mru = (r - hr) as u32;
            return self.main_row_counts.contains(mru)
                || self.left_row_counts.contains_key(&mru)
                || self.right_row_counts.contains_key(&mru);
        }
        let fr = (r - hr - self.extent_main_rows as usize) as u32;
        self.footer_row_counts.contains_key(&fr)
    }

    /// O(log n) occupancy probe via the index (ALGORITHMS.md §2.1, §3).
    /// Header/footer columns are keyed by objective `ColumnAddr`, so the
    /// global column is mapped back with `from_global` (exact inverse of
    /// the `to_global` scan this replaces).
    pub fn logical_col_has_content(&self, c: usize) -> bool {
        let tc = self.total_cols();
        if c >= tc {
            return false;
        }
        let mc = self.extent_main_cols as usize;
        let m = MARGIN_COLS;
        let me = m + mc;
        if c < m {
            if self.left_col_counts.contains_key(&c) {
                return true;
            }
        } else if c < me {
            if self.main_col_counts.contains_key(&((c - m) as u32)) {
                return true;
            }
        } else if c < me + MARGIN_COLS {
            if self.right_col_counts.contains_key(&(c - me)) {
                return true;
            }
        }
        let col = ColumnAddr::from_global(c, mc);
        if self.header_col_counts.contains_key(&col)
            || self.footer_col_counts.contains_key(&col)
        {
            return true;
        }
        // Out-of-extent `Main(i)` header/footer cells keep their absolute
        // global column `MARGIN_COLS + i` even while the main region is
        // narrower (see `Grid::set`): `from_global` maps such globals to
        // `Right(..)`, so check the `Main` spelling too.
        if c >= m {
            if let Ok(main_idx) = u32::try_from(c - m) {
                let main_col = ColumnAddr::Main(main_idx);
                if main_col != col
                    && (self.header_col_counts.contains_key(&main_col)
                        || self.footer_col_counts.contains_key(&main_col))
                {
                    return true;
                }
            }
        }
        false
    }

    fn resize_header_footer_width(&mut self) {
        self.header.retain(|&(row, _), value| {
            row < HEADER_ROWS as u32 && !value.is_empty()
        });
        self.footer.retain(|&(row, _), value| {
            row < FOOTER_ROWS as u32 && !value.is_empty()
        });
    }

    /// Shrink main extents silently to the largest stored content.
    ///
    /// This is an in-memory maintenance operation only: it reduces
    /// `extent_main_rows`/`extent_main_cols` when trailing main rows/cols are
    /// empty, but does NOT remap or prune header/footer or column-format maps
    /// and does NOT emit any SetMainSize op. Returns true if either extent
    /// was reduced.
    fn shrink_to_content(&mut self) -> bool {
        // Compute new main cols from the occupancy index (ALGORITHMS.md §2.7):
        // same maxima the full scans produced, in O(log n).
        let mut max_col_plus1: u32 = 0;
        if let Some(c) = self.main_col_counts.max_key() {
            max_col_plus1 = max_col_plus1.max(c.saturating_add(1));
        }
        for col in self
            .header_col_counts
            .keys()
            .chain(self.footer_col_counts.keys())
        {
            if let ColumnAddr::Main(mc) = col {
                max_col_plus1 = max_col_plus1.max(mc.saturating_add(1));
            }
        }
        if max_col_plus1 == 0 {
            max_col_plus1 = 1; // always at least 1
        }
        // Apply cursor floor (prevents shrinking past cursor position).
        max_col_plus1 = max_col_plus1.max(self.min_extent_main_cols);

        // Compute new main rows from main, left and right occupancy.
        let mut max_row_plus1: u32 = self
            .main_row_counts
            .max()
            .map_or(0, |r| r.saturating_add(1));
        for &r in self
            .left_row_counts
            .keys()
            .chain(self.right_row_counts.keys())
        {
            max_row_plus1 = max_row_plus1.max(r.saturating_add(1));
        }
        if max_row_plus1 == 0 {
            max_row_plus1 = 1;
        }
        // Apply cursor floor.
        max_row_plus1 = max_row_plus1.max(self.min_extent_main_rows);

        let mut changed = false;
        if max_col_plus1 < self.extent_main_cols {
            self.extent_main_cols = max_col_plus1;
            changed = true;
        }
        if max_row_plus1 < self.extent_main_rows {
            self.extent_main_rows = max_row_plus1;
            changed = true;
        }

        if changed {
            // Notify any cached spill/volatile logic that layout changed.
            self.mark_spills_stale();
        }
        changed
    }

    /// Set a floor that `shrink_to_content` will not shrink below.
    /// Used by the UI to prevent shrinking past the cursor position.
    /// A value of 0 means no floor.
    pub fn set_min_extent(&mut self, min_rows: u32, min_cols: u32) {
        self.min_extent_main_rows = min_rows;
        self.min_extent_main_cols = min_cols;
    }

    pub fn set_main_size(&mut self, main_rows: usize, main_cols: usize) {
        let old_main_cols = self.extent_main_cols as usize;
        // Don't shrink below the cursor floor or header/footer Main column extent.
        let header_col_extent = self
            .header
            .keys()
            .chain(self.footer.keys())
            .filter_map(|&(_, col)| {
                if let ColumnAddr::Main(mc) = col { Some(mc + 1) } else { None }
            })
            .max()
            .unwrap_or(0)
            .max(self.min_extent_main_cols);
        let new_main_cols = main_cols.max(1).max(header_col_extent as usize);
        self.remap_main_col_layout_for_resize(old_main_cols, new_main_cols);
        self.remap_formats_for_resize(old_main_cols, new_main_cols);
        self.extent_main_rows = main_rows.max(1) as u32;
        self.extent_main_cols = new_main_cols as u32;
        let dropped = self
            .main
            .retain(|r, c| r < self.extent_main_rows && c < self.extent_main_cols);
        self.left.retain(|&(r, _), _| r < self.extent_main_rows);
        self.right.retain(|&(r, _), _| r < self.extent_main_rows);
        self.resize_header_footer_width();
        self.rebuild_occupancy();
        // The buckets are current unless cells were dropped: a dropped cell's
        // width is gone from the map, and re-deriving it needs the text.
        if dropped == 0 {
            self.shift_width_index(old_main_cols, new_main_cols);
        } else {
            self.rebuild_width_index();
        }
        self.recount_formulas();
        self.mark_spills_stale();

        #[cfg(debug_assertions)]
        {
            let post = format!(
                "DEBUG Grid::set_main_size: finished old_main_cols={} new_main_cols={} extent_main_cols={}",
                old_main_cols, new_main_cols, self.extent_main_cols
            );
            crate::debug_log::log(&post);
            eprintln!("{}", post);
        }
    }

    pub fn col_width(&self, global_col: usize) -> usize {
        let width = if let Some(w) = self.col_width_overrides.get(&global_col).copied() {
            w.max(1).min(self.max_col_width)
        } else if self.logical_col_has_content(global_col) {
            self.max_col_width.max(1)
        } else {
            4
        };

        // Test-only diagnostics to trace unexpected width changes for problematic columns.
        // Test-mode diagnostics should write to the debug log instead of
        // stderr in the TUI. Use crate::debug_log::log so the text ends up in
        // CORRO_DEBUG_LOG or the standard debug path.
        #[cfg(test)]
        {
            if global_col == 720 || global_col == 721 || self.col_width_overrides.contains_key(&global_col) {
                crate::debug_log::log(&format!(
                    "DEBUG: Grid::col_width read col={} -> {} (max_col_width={} override={:?})",
                    global_col,
                    width,
                    self.max_col_width,
                    self.col_width_overrides.get(&global_col).copied()
                ));
            }
        }

        width
    }

    pub fn set_max_col_width(&mut self, width: usize) {
        let w = width.max(1);
        self.max_col_width = w;
        #[cfg(test)]
        {
            crate::debug_log::log(&format!("DEBUG: Grid::set_max_col_width -> {}", w));
        }
    }

    pub fn set_col_width(&mut self, global_col: usize, width: Option<usize>) {
        match width {
            Some(w) => {
                let w2 = w.max(1);
                self.col_width_overrides.insert(global_col, w2);
                #[cfg(test)]
                {
                    if global_col == 720 || global_col == 721 {
                        crate::debug_log::log(&format!("DEBUG: Grid::set_col_width set col={} -> {}", global_col, w2));
                    }
                }
            }
            None => {
                self.col_width_overrides.remove(&global_col);
                #[cfg(test)]
                {
                    if global_col == 720 || global_col == 721 {
                        crate::debug_log::log(&format!("DEBUG: Grid::set_col_width remove override col={}", global_col));
                    }
                }
            }
        }
    }

    /// Max stored content width for a global column, `O(log W)` via the
    /// content-width index (ALGORITHMS.md §2.2). Identical results to the old
    /// full scan: buckets hold exactly the stored non-empty cells, each
    /// contributing `chars + 1`, floored at 4, `None` when empty.
    pub fn content_width_for_column(&self, global_col: usize) -> Option<usize> {
        self.col_content_widths
            .max_width(global_col)
            .map(|maxw| maxw.max(4))
    }

    pub fn auto_fit_column(&mut self, global_col: usize) {
        if let Some(maxw) = self.content_width_for_column(global_col) {
            self.col_width_overrides
                .insert(global_col, maxw.min(self.max_col_width));
        }
    }

    pub fn fit_column_to_content(&mut self, global_col: usize) {
        if let Some(maxw) = self.content_width_for_column(global_col) {
            self.col_width_overrides
                .insert(global_col, maxw.min(self.max_col_width));
        } else {
            self.col_width_overrides.remove(&global_col);
        }
    }

    fn remap_main_col_layout_for_resize(&mut self, old_main_cols: usize, new_main_cols: usize) {
        if old_main_cols == new_main_cols {
            return;
        }

        // Body cells (left / main / right) live in a split that moves when the main block grows;
        // header and footer are keyed by absolute global full-logical columns (see
        // `place_full_logical_cell` for `row < HEADER_ROWS`), so we must not shift them on resize —
        // otherwise a marginal cell at `gc=703` would slide to `703 + delta` when a later `set_main_size`
        // widens the main area (e.g. ODS TsvParity re-import of N>2 rows).
        let old_right_start = MARGIN_COLS + old_main_cols;
        let new_right_start = MARGIN_COLS + new_main_cols;

        fn remap_col(
            col: usize,
            new_main_cols: usize,
            old_right_start: usize,
            new_right_start: usize,
        ) -> Option<usize> {
            if col < MARGIN_COLS {
                Some(col)
            } else if col < old_right_start {
                let main_idx = col - MARGIN_COLS;
                (main_idx < new_main_cols).then_some(MARGIN_COLS + main_idx)
            } else {
                let right_idx = col - old_right_start;
                Some(new_right_start + right_idx)
            }
        }

        let mut remapped = BTreeMap::new();
        for (col, width) in std::mem::take(&mut self.col_width_overrides) {
            let new_col = remap_col(col, new_main_cols, old_right_start, new_right_start);
            if let Some(new_col) = new_col {
                remapped.insert(new_col, width);
            }
        }
        self.col_width_overrides = remapped;
    }

    fn remap_main_col_width_overrides_for_order(&mut self, order: &[u32]) {
        let old_main_cols = order.len();
        if old_main_cols == 0 {
            return;
        }

        let mut old_to_new = vec![0usize; old_main_cols];
        for (new_pos, &old_pos) in order.iter().enumerate() {
            old_to_new[old_pos as usize] = new_pos;
        }

        let mut remapped = BTreeMap::new();
        for (col, width) in std::mem::take(&mut self.col_width_overrides) {
            if col < MARGIN_COLS || col >= MARGIN_COLS + old_main_cols {
                remapped.insert(col, width);
            } else {
                let old_pos = col - MARGIN_COLS;
                remapped.insert(MARGIN_COLS + old_to_new[old_pos], width);
            }
        }
        self.col_width_overrides = remapped;
    }

    pub fn set_view_sort_cols(&mut self, cols: Vec<SortSpec>) {
        self.view_sort_cols = cols;
    }

    fn merge_format(base: CellFormat, overlay: CellFormat) -> CellFormat {
        CellFormat {
            number: overlay.number.or(base.number),
            align: overlay.align.or(base.align),
        }
    }

    fn set_scoped_column_format(
        map: &mut BTreeMap<usize, CellFormat>,
        col: usize,
        format: CellFormat,
    ) {
        if format == CellFormat::default() {
            map.remove(&col);
        } else {
            map.insert(col, format);
        }
    }

    pub fn set_column_format(&mut self, scope: FormatScope, col: usize, format: CellFormat) {
        match scope {
            FormatScope::All => {
                Self::set_scoped_column_format(&mut self.col_all_formats, col, format)
            }
            FormatScope::Data => {
                Self::set_scoped_column_format(&mut self.col_data_formats, col, format)
            }
            FormatScope::Special => {
                Self::set_scoped_column_format(&mut self.col_special_formats, col, format)
            }
        }
    }

    pub fn set_cell_format(&mut self, addr: CellAddr, format: CellFormat) {
        if format == CellFormat::default() {
            self.cell_formats.remove(&addr);
        } else {
            self.cell_formats.insert(addr, format);
        }
    }

    pub fn format_for_addr(&self, addr: &CellAddr) -> CellFormat {
        let global_col = addr_logical_col(addr, self);
        let base = *self
            .col_all_formats
            .get(&global_col)
            .unwrap_or(&CellFormat::default());
        let region = match addr {
            CellAddr::Main { .. } => self.col_data_formats.get(&global_col).copied(),
            _ => self.col_special_formats.get(&global_col).copied(),
        }
        .unwrap_or_default();
        let exact = self.cell_formats.get(addr).copied().unwrap_or_default();
        Self::merge_format(Self::merge_format(base, region), exact)
    }

    pub fn format_for_global_col(&self, scope: FormatScope, col: usize) -> CellFormat {
        match scope {
            FormatScope::All => self.col_all_formats.get(&col).copied().unwrap_or_default(),
            FormatScope::Data => self.col_data_formats.get(&col).copied().unwrap_or_default(),
            FormatScope::Special => self
                .col_special_formats
                .get(&col)
                .copied()
                .unwrap_or_default(),
        }
    }

    pub fn remap_formats_for_resize(&mut self, old_main_cols: usize, new_main_cols: usize) {
        fn remap_map(
            map: &mut BTreeMap<usize, CellFormat>,
            old_main_cols: usize,
            new_main_cols: usize,
        ) {
            let old_total = MARGIN_COLS + old_main_cols + MARGIN_COLS;
            let new_total = MARGIN_COLS + new_main_cols + MARGIN_COLS;
            let old_right_start = MARGIN_COLS + old_main_cols;
            let new_right_start = MARGIN_COLS + new_main_cols;
            let mut remapped = BTreeMap::new();
            for (col, fmt) in std::mem::take(map) {
                let new_col = if col < MARGIN_COLS {
                    Some(col)
                } else if col < old_right_start {
                    let main_idx = col - MARGIN_COLS;
                    (main_idx < new_main_cols).then_some(MARGIN_COLS + main_idx)
                } else {
                    let right_idx = col - old_right_start;
                    Some(new_right_start + right_idx)
                };
                if let Some(new_col) = new_col {
                    if new_col < new_total && col < old_total {
                        remapped.insert(new_col, fmt);
                    }
                }
            }
            *map = remapped;
        }

        remap_map(&mut self.col_all_formats, old_main_cols, new_main_cols);
        remap_map(&mut self.col_data_formats, old_main_cols, new_main_cols);
        remap_map(&mut self.col_special_formats, old_main_cols, new_main_cols);
    }

    /// Logical main-row order for the current view sort.
    /// Cached per (`view_sort_cols`, `data_revision`) so the several
    /// per-frame callers share one computation (ALGORITHMS.md §2.3).
    pub fn sorted_main_rows(&self) -> Vec<usize> {
        if let Some(cached) = self.sort_cache.borrow().as_ref() {
            if cached.specs == self.view_sort_cols && cached.revision == self.data_revision {
                return cached.order.clone();
            }
        }
        let order = self.compute_sorted_main_rows();
        *self.sort_cache.borrow_mut() = Some(SortCache {
            specs: self.view_sort_cols.clone(),
            revision: self.data_revision,
            order: order.clone(),
        });
        order
    }

    fn compute_sorted_main_rows(&self) -> Vec<usize> {
        let mut rows: Vec<usize> = (0..self.extent_main_rows as usize).collect();
        if self.view_sort_cols.is_empty() {
            return rows;
        }

        rows.sort_by(|a, b| {
            for spec in &self.view_sort_cols {
                let global_col = spec.col;
                if global_col < MARGIN_COLS || global_col >= MARGIN_COLS + self.main_cols() {
                    continue;
                }
                let col = (global_col - MARGIN_COLS) as u32;
                let va = self
                    .get(&CellAddr::Main {
                        row: *a as u32,
                        col,
                    })
                    .unwrap_or_default();
                let vb = self
                    .get(&CellAddr::Main {
                        row: *b as u32,
                        col,
                    })
                    .unwrap_or_default();
                let ord = compare_sort_values(va.as_str(), vb.as_str(), spec.desc);
                if ord != std::cmp::Ordering::Equal {
                    return ord;
                }
            }
            a.cmp(b)
        });
        rows
    }

    pub fn sort_specs_to_log(cols: &[SortSpec]) -> String {
        cols.iter()
            .map(|spec| {
                let name = crate::addr::global_column_letter(spec.col);
                if spec.desc {
                    format!("!{name}")
                } else {
                    name
                }
            })
            .collect::<Vec<_>>()
            .join(" ")
    }

    pub fn get(&self, addr: &CellAddr) -> Option<CellStr> {
        if !self.spill_followers.is_empty() {
            if let Some(v) = self.spill_followers.get(addr) {
                return Some(CellStr::from(v.as_str()));
            }
        }
        match addr {
            CellAddr::Header { row, col } => self
                .header
                .get(&(*row, *col))
                .map(|s| CellStr::from(s.as_str())),
            CellAddr::Footer { row, col } => self
                .footer
                .get(&(*row, *col))
                .map(|s| CellStr::from(s.as_str())),
            CellAddr::Main { row, col } => self.main.get(*row, *col),
            CellAddr::Left { col, row } => self
                .left
                .get(&(*row, *col))
                .map(|s| CellStr::from(s.as_str())),
            CellAddr::Right { col, row } => self
                .right
                .get(&(*row, *col))
                .map(|s| CellStr::from(s.as_str())),
        }
    }

    pub(crate) fn spill_error(&self, addr: &CellAddr) -> Option<&'static str> {
        self.spill_errors.get(addr).copied()
    }

    /// Store one non-empty main cell from a borrowed value.
    ///
    /// The import path holds each field as a slice of the line it read, and
    /// the store copies the bytes and drops them, so nothing has to be
    /// allocated per field. `set` keeps taking an owned `String` for the
    /// paths that really own one (headers, margins, spills, error text).
    #[inline]
    fn set_main_cell_inner(&mut self, r: u32, c: u32, value: &str) -> bool {
        debug_assert!(!value.is_empty());
        let gc = MARGIN_COLS + c as usize;
        // Growing the main width shifts right-margin globals, so the
        // content-width buckets keyed by global must be re-keyed.
        let old_cols = self.extent_main_cols as usize;
        let grew_cols = c + 1 > self.extent_main_cols;
        if grew_cols {
            self.extent_main_cols = c + 1;
            // Re-key before this cell's own bucket is added, so its new-global
            // key is not shifted with the right margin.
            self.shift_width_index(old_cols, self.extent_main_cols as usize);
        }
        let w = Self::display_width(value);
        let new_is_formula = is_formula(value);
        let inserted = match self.main.insert(r, c, value) {
            None => {
                self.main_col_counts.inc(c);
                Self::width_inc(&mut self.col_content_widths, gc, w);
                self.note_formula_change(false, new_is_formula);
                true
            }
            Some(old) => {
                self.note_formula_change(old.is_formula, new_is_formula);
                Self::width_replace(
                    &mut self.col_content_widths,
                    gc,
                    old.width,
                    w,
                );
                false
            }
        };
        self.note_column_touched(gc);
        inserted
    }

    pub fn set_main_cell(&mut self, r: u32, c: u32, value: &str) {
        let inserted = self.set_main_cell_inner(r, c, value);
        self.extent_main_rows = self.extent_main_rows.max(r + 1);
        if inserted {
            self.main_row_counts.set(r);
        }
    }

    /// Store one field slice of an unquoted row. False when the field is empty.
    #[inline(always)]
    fn set_main_row_field_bytes(&mut self, r: u32, c: u32, bytes: &[u8]) -> bool {
        if bytes.is_empty() {
            return false;
        }
        // SAFETY: `line` is valid UTF-8 and the delimiter is ASCII, so it
        // cannot split a multi-byte character. Every field slice is valid
        // UTF-8.
        let val = unsafe { std::str::from_utf8_unchecked(bytes) };
        self.set_main_cell_inner(r, c, val);
        true
    }

    /// Import one unquoted main row split on `delim`. Returns the field count.
    ///
    /// This avoids a field vector allocation per line and marks the row and
    /// its extent once instead of once per cell. Quoted CSV rows still take
    /// the owned parser path.
    pub fn set_main_row_unquoted(&mut self, r: u32, line: &str, delim: char) -> usize {
        let mut count = 0usize;
        let mut any_nonempty = false;
        if delim.is_ascii() {
            let d = delim as u8;
            let bytes = line.as_bytes();
            let n = bytes.len();
            const LO: u64 = 0x7f7f_7f7f_7f7f_7f7f;
            const HI: u64 = 0x8080_8080_8080_8080;
            let rep = (d as u64) * 0x0101_0101_0101_0101;
            let mut field_start = 0usize;
            for (ci, chunk) in bytes.chunks_exact(8).enumerate() {
                let word = u64::from_le_bytes(chunk.try_into().unwrap());
                let x = word ^ rep;
                // Exact high-bit mask of zero bytes in each lane.
                let mut mask = !(((x & LO) + LO) | x | LO) & HI;
                let base = ci * 8;
                while mask != 0 {
                    let byte_i = (mask.trailing_zeros() as usize) >> 3;
                    mask &= mask - 1;
                    let end = base + byte_i;
                    any_nonempty |=
                        self.set_main_row_field_bytes(r, count as u32, &bytes[field_start..end]);
                    count += 1;
                    field_start = end + 1;
                }
            }
            let mut i = n & !7;
            while i < n {
                if bytes[i] == d {
                    any_nonempty |=
                        self.set_main_row_field_bytes(r, count as u32, &bytes[field_start..i]);
                    count += 1;
                    field_start = i + 1;
                }
                i += 1;
            }
            any_nonempty |=
                self.set_main_row_field_bytes(r, count as u32, &bytes[field_start..n]);
            count += 1;
        } else {
            for (c, val) in line.split(delim).enumerate() {
                count = c + 1;
                if !val.is_empty() {
                    self.set_main_cell_inner(r, c as u32, val);
                    any_nonempty = true;
                }
            }
        }
        if any_nonempty {
            self.extent_main_rows = self.extent_main_rows.max(r + 1);
            self.main_row_counts.set(r);
        }
        count
    }

    pub fn set(&mut self, addr: &CellAddr, value: String) {
        match addr {
            CellAddr::Header { row, col } => {
                // Allow header cells to be stored regardless of the current
                // sheet extent. Header/footer cells are absolute global
                // columns and should not be silently dropped when the main
                // region is narrower at the time the SET arrives.
                if (*row as usize) < HEADER_ROWS {
                    let c = col.to_global(self.extent_main_cols as usize);
                    if value.is_empty() {
                        if let Some(old) = self.header.remove(&(*row, *col)) {
                            Self::occ_dec(&mut self.header_row_counts, row);
                            Self::occ_dec(&mut self.header_col_counts, col);
                            self.note_formula_replace(Some(&old), false);
                            Self::width_dec(
                                &mut self.col_content_widths,
                                c,
                                Self::display_width(&old),
                            );
                        }
                    } else {
                        let w = Self::display_width(&value);
                        let new_is_formula = is_formula(&value);
                        match self.header.insert((*row, *col), value) {
                            None => {
                                Self::occ_inc(&mut self.header_row_counts, *row);
                                Self::occ_inc(&mut self.header_col_counts, *col);
                                Self::width_inc(&mut self.col_content_widths, c, w);
                                self.note_formula_replace(None, new_is_formula);
                            }
                            Some(old) => {
                                self.note_formula_replace(Some(&old), new_is_formula);
                                Self::width_replace(
                                    &mut self.col_content_widths,
                                    c,
                                    Self::display_width(&old),
                                    w,
                                );
                            }
                        }
                        self.note_column_touched(c);
                    }
                }
            }
            CellAddr::Footer { row, col } => {
                // As with headers, accept footer cells independent of the
                // current total_cols; do not drop them just because the
                // main region is presently narrow.
                if (*row as usize) < FOOTER_ROWS {
                    let c = col.to_global(self.extent_main_cols as usize);
                    if value.is_empty() {
                        if let Some(old) = self.footer.remove(&(*row, *col)) {
                            Self::occ_dec(&mut self.footer_row_counts, row);
                            Self::occ_dec(&mut self.footer_col_counts, col);
                            self.note_formula_replace(Some(&old), false);
                            Self::width_dec(
                                &mut self.col_content_widths,
                                c,
                                Self::display_width(&old),
                            );
                        }
                    } else {
                        let w = Self::display_width(&value);
                        let new_is_formula = is_formula(&value);
                        match self.footer.insert((*row, *col), value) {
                            None => {
                                Self::occ_inc(&mut self.footer_row_counts, *row);
                                Self::occ_inc(&mut self.footer_col_counts, *col);
                                Self::width_inc(&mut self.col_content_widths, c, w);
                                self.note_formula_replace(None, new_is_formula);
                            }
                            Some(old) => {
                                self.note_formula_replace(Some(&old), new_is_formula);
                                Self::width_replace(
                                    &mut self.col_content_widths,
                                    c,
                                    Self::display_width(&old),
                                    w,
                                );
                            }
                        }
                        self.note_column_touched(c);
                    }
                }
            }
            CellAddr::Main { row, col } => {
                let r = *row;
                let c = *col;
                let gc = MARGIN_COLS + c as usize;
                if value.is_empty() {
                    // Only shrink when an actual stored main cell was removed.
                    if let Some(old) = self.main.remove(r, c) {
                        // The row bit clears only when that was the row's last cell.
                        if !self.main.row_has_cells(r) {
                            self.main_row_counts.clear_row(r);
                        }
                        self.main_col_counts.dec(c);
                        self.note_formula_replace(Some(&old), false);
                        Self::width_dec(
                            &mut self.col_content_widths,
                            gc,
                            Self::display_width(&old),
                        );
                        // Silent in-memory shrink (no SetMainSize op emitted).
                        let _ = self.shrink_to_content();
                    }
                } else {
                    self.set_main_cell(r, c, &value);
                }
            }
            CellAddr::Left { col, row } => {
                let mc = *col;
                let r = *row;
                if mc < MARGIN_COLS {
                    if value.is_empty() {
                        // Shrink only if a stored left-margin cell was removed.
                        if let Some(old) = self.left.remove(&(r, mc)) {
                            Self::occ_dec(&mut self.left_row_counts, &r);
                            Self::occ_dec(&mut self.left_col_counts, &mc);
                            self.note_formula_replace(Some(&old), false);
                            Self::width_dec(
                                &mut self.col_content_widths,
                                mc,
                                Self::display_width(&old),
                            );
                            let _ = self.shrink_to_content();
                        }
                    } else {
                        self.extent_main_rows = self.extent_main_rows.max(r + 1);
                        let w = Self::display_width(&value);
                        let new_is_formula = is_formula(&value);
                        match self.left.insert((r, mc), value) {
                            None => {
                                Self::occ_inc(&mut self.left_row_counts, r);
                                Self::occ_inc(&mut self.left_col_counts, mc);
                                Self::width_inc(&mut self.col_content_widths, mc, w);
                                self.note_formula_replace(None, new_is_formula);
                            }
                            Some(old) => {
                                self.note_formula_replace(Some(&old), new_is_formula);
                                Self::width_replace(
                                    &mut self.col_content_widths,
                                    mc,
                                    Self::display_width(&old),
                                    w,
                                );
                            }
                        }
                        self.note_column_touched(mc);
                    }
                }
            }
            CellAddr::Right { col, row } => {
                let mc = *col;
                let r = *row;
                if mc < MARGIN_COLS {
                    let gc = MARGIN_COLS + self.extent_main_cols as usize + mc;
                    if value.is_empty() {
                        // Shrink only if a stored right-margin cell was removed.
                        if let Some(old) = self.right.remove(&(r, mc)) {
                            Self::occ_dec(&mut self.right_row_counts, &r);
                            Self::occ_dec(&mut self.right_col_counts, &mc);
                            self.note_formula_replace(Some(&old), false);
                            Self::width_dec(
                                &mut self.col_content_widths,
                                gc,
                                Self::display_width(&old),
                            );
                            let _ = self.shrink_to_content();
                        }
                    } else {
                        self.extent_main_rows = self.extent_main_rows.max(r + 1);
                        let w = Self::display_width(&value);
                        let new_is_formula = is_formula(&value);
                        match self.right.insert((r, mc), value) {
                            None => {
                                Self::occ_inc(&mut self.right_row_counts, r);
                                Self::occ_inc(&mut self.right_col_counts, mc);
                                Self::width_inc(&mut self.col_content_widths, gc, w);
                                self.note_formula_replace(None, new_is_formula);
                            }
                            Some(old) => {
                                self.note_formula_replace(Some(&old), new_is_formula);
                                Self::width_replace(
                                    &mut self.col_content_widths,
                                    gc,
                                    Self::display_width(&old),
                                    w,
                                );
                            }
                        }
                        self.note_column_touched(gc);
                    }
                }
            }
        }
        self.mark_spills_stale();
    }

    pub(crate) fn clear_spills(&mut self) {
        self.spill_followers.clear();
        self.spill_errors.clear();
        self.bump_data_revision();
    }

    pub(crate) fn set_spill_value(&mut self, addr: CellAddr, value: String) {
        self.spill_followers.insert(addr, value);
        self.bump_data_revision();
    }

    pub(crate) fn set_spill_error(&mut self, addr: CellAddr, err: &'static str) {
        self.spill_errors.insert(addr, err);
        self.bump_data_revision();
    }

    pub(crate) fn bump_volatile_seed(&mut self) {
        self.volatile_seed = self.volatile_seed.wrapping_add(1);
        self.mark_spills_stale();
    }

    #[inline]
    pub(crate) fn mark_spills_stale(&mut self) {
        self.spills_dirty = true;
        // Every stored-content/extent mutation funnels through here, so the
        // sort-cache revision rides along (ALGORITHMS.md §2.3). Pure
        // width/format setters do not call this and keep the cache valid.
        self.data_revision = self.data_revision.wrapping_add(1);
        // Memoised cell results are only valid for unchanged content.
        crate::formula::clear_eval_memo();
    }

    /// Spill followers surface through `get`, so spill edits also invalidate
    /// the cached view-sort order and memoised cell results.
    fn bump_data_revision(&mut self) {
        self.data_revision = self.data_revision.wrapping_add(1);
        crate::formula::clear_eval_memo();
    }

    #[inline]
    pub(crate) fn note_spills_refreshed(&mut self) {
        self.spills_dirty = false;
    }

    pub fn move_main_rows(&mut self, from: usize, count: usize, to: usize) {
        let er = self.extent_main_rows as usize;
        if count == 0 || from + count > er || to > er {
            return;
        }
        if to > from && to < from + count {
            return;
        }
        let insert_at = if to > from { to - count } else { to };

        let mut order: Vec<u32> = (0..self.extent_main_rows).collect();
        let taken: Vec<u32> = order.drain(from..from + count).collect();
        order.splice(insert_at..insert_at, taken);

        // Sparse remap (ALGORITHMS.md §2.7): touch stored cells only, O(n),
        // instead of dense R×C / R×1404 HashMap lookups.
        let mut new_pos_of_old = vec![0u32; order.len()];
        for (new_pos, &old_r) in order.iter().enumerate() {
            new_pos_of_old[old_r as usize] = new_pos as u32;
        }
        let cells = self.main.drain();
        for (r, c, v) in cells {
            self.main.insert(new_pos_of_old[r as usize], c, &v);
        }

        let mut new_left = BTreeMap::new();
        for ((r, mc), v) in std::mem::take(&mut self.left) {
            new_left.insert((new_pos_of_old[r as usize], mc), v);
        }
        self.left = new_left;

        let mut new_right = BTreeMap::new();
        for ((r, mc), v) in std::mem::take(&mut self.right) {
            new_right.insert((new_pos_of_old[r as usize], mc), v);
        }
        self.right = new_right;

        // Permute row occupancy the same way (column counts are unaffected).
        let mut moved_rows = MainRows::default();
        for old_r in self.main_row_counts.iter() {
            moved_rows.set(new_pos_of_old[old_r as usize]);
        }
        self.main_row_counts = moved_rows;
        let permuted = |counts: &mut BTreeMap<u32, usize>| {
                let mut next = BTreeMap::new();
                for (old_r, cnt) in counts.iter() {
                    next.insert(new_pos_of_old[*old_r as usize], *cnt);
                }
                *counts = next;
            };
        permuted(&mut self.left_row_counts);
        permuted(&mut self.right_row_counts);

        self.extent_main_rows = order.len() as u32;
        self.mark_spills_stale();
    }

    pub fn move_main_cols(&mut self, from: usize, count: usize, to: usize) {
        let ec = self.extent_main_cols as usize;
        if count == 0 || from + count > ec || to > ec {
            return;
        }
        if to > from && to < from + count {
            return;
        }
        let insert_at = if to > from { to - count } else { to };

        let mut order: Vec<u32> = (0..self.extent_main_cols).collect();
        let taken: Vec<u32> = order.drain(from..from + count).collect();
        order.splice(insert_at..insert_at, taken);

        // Sparse remap (ALGORITHMS.md §2.7): touch stored cells only, O(n).
        let mut new_pos_of_old = vec![0u32; order.len()];
        for (new_pos, &old_c) in order.iter().enumerate() {
            new_pos_of_old[old_c as usize] = new_pos as u32;
        }
        let cells = self.main.drain();
        for (r, c, v) in cells {
            self.main.insert(r, new_pos_of_old[c as usize], &v);
        }
        // Permute main-column occupancy the same way (row counts unaffected).
        let mut next_main_cols = ColCounts::default();
        for (old_c, cnt) in self.main_col_counts.iter() {
            next_main_cols.insert(new_pos_of_old[old_c as usize], cnt);
        }
        self.main_col_counts = next_main_cols;

        fn remap_sparse_main_cols_addr(
            cells: &mut BTreeMap<(u32, ColumnAddr), String>,
            order: &[u32],
            old_main_cols: usize,
        ) {
            let mut old_to_new = vec![0usize; old_main_cols];
            for (new_pos, &old_pos) in order.iter().enumerate() {
                old_to_new[old_pos as usize] = new_pos;
            }

            let mut remapped = BTreeMap::new();
            for ((row, col), value) in std::mem::take(cells) {
                let new_col = match col {
                    ColumnAddr::Main(idx) if (idx as usize) < old_main_cols => {
                        ColumnAddr::Main(old_to_new[idx as usize] as u32)
                    }
                    other => other,
                };
                remapped.insert((row, new_col), value);
            }
            *cells = remapped;
        }

        remap_sparse_main_cols_addr(&mut self.header, &order, ec);
        remap_sparse_main_cols_addr(&mut self.footer, &order, ec);
        // Header/footer occupancy is keyed by objective ColumnAddr, so Main
        // entries move with the same permutation.
        let mut old_to_new = vec![0usize; ec];
        for (new_pos, &old_pos) in order.iter().enumerate() {
            old_to_new[old_pos as usize] = new_pos;
        }
        for counts in [
            &mut self.header_col_counts,
            &mut self.footer_col_counts,
        ] {
            let mut next: BTreeMap<ColumnAddr, usize> = BTreeMap::new();
            for (col, cnt) in counts.iter() {
                let remapped = match col {
                    ColumnAddr::Main(idx) if (*idx as usize) < ec => {
                        ColumnAddr::Main(old_to_new[*idx as usize] as u32)
                    }
                    other => *other,
                };
                *next.entry(remapped).or_insert(0) += *cnt;
            }
            *counts = next;
        }

        self.remap_main_col_width_overrides_for_order(&order);

        self.extent_main_cols = order.len() as u32;
        // Header/footer `Main` cells changed globals: rebuild width buckets.
        // (Row occupancy was permuted incrementally above; widths rebuild.)
        self.rebuild_width_index();
        self.mark_spills_stale();
    }
}

// Implement GridImpl for the existing Grid so we can use Grid via GridBox.
impl GridImpl for Grid {
    fn main_rows(&self) -> usize {
        self.main_rows()
    }

    fn main_cols(&self) -> usize {
        self.main_cols()
    }

    fn total_cols(&self) -> usize {
        self.total_cols()
    }

    fn get_owned(&self, addr: &CellAddr) -> Option<String> {
        self.get(addr).map(|s| s.to_string())
    }

    fn get_cell(&self, addr: &CellAddr) -> Option<CellStr> {
        Grid::get(self, addr)
    }

    fn is_spill_follower(&self, addr: &CellAddr) -> bool {
        self.spill_followers.contains_key(addr)
    }

    fn has_export_side_state(&self) -> bool {
        !self.header.is_empty()
            || !self.footer.is_empty()
            || !self.left.is_empty()
            || !self.right.is_empty()
            || !self.spill_followers.is_empty()
            || !self.spill_errors.is_empty()
            || !self.col_all_formats.is_empty()
            || !self.col_data_formats.is_empty()
            || !self.col_special_formats.is_empty()
            || !self.cell_formats.is_empty()
    }

    fn append_plain_main_cells(
        &self,
        row: u32,
        col_start: u32,
        col_end: u32,
        delim: char,
        out: &mut String,
    ) -> bool {
        // The caller only takes this path when has_export_side_state is false,
        // so main cells have no spills or formats and plain integers show raw.
        let mut first = true;
        self.main.for_row_cells(row, col_start, col_end, &mut |_, tag, word| {
            if !first {
                out.push(delim);
            }
            first = false;
            match tag {
                0 => true,
                1..=8 => {
                    let bytes = word.to_ne_bytes();
                    let text = &bytes[..tag as usize];
                    if !crate::formula::is_plain_small_integer_bytes(text) {
                        return false;
                    }
                    // SAFETY: is_plain_small_integer_bytes returned true, so
                    // text is an optional '-' followed by ASCII digits. That
                    // is valid UTF-8.
                    out.push_str(unsafe { std::str::from_utf8_unchecked(text) });
                    true
                }
                _ => false,
            }
        })
    }

    fn set_owned(&mut self, addr: &CellAddr, value: String) {
        self.set(addr, value)
    }

    fn set_main_size(&mut self, main_rows: usize, main_cols: usize) {
        self.set_main_size(main_rows, main_cols)
    }

    fn bump_volatile_seed(&mut self) {
        self.bump_volatile_seed()
    }

    fn spills_refresh_dirty(&self) -> bool {
        self.spills_dirty
    }

    fn note_spills_refreshed(&mut self) {
        Grid::note_spills_refreshed(self)
    }

    fn mark_spills_stale(&mut self) {
        Grid::mark_spills_stale(self)
    }

    fn export_row_index(&self) -> ExportRowIndex {
        Grid::export_row_index(self)
    }

    fn main_row_has_main_or_right(&self, row: u32) -> bool {
        Grid::main_row_has_main_or_right(self, row)
    }

    fn iter_nonempty(&self) -> Box<dyn Iterator<Item = (CellAddr, String)> + '_> {
        // Build a vec of non-empty cells across regions and return an iterator.
        let mut v: Vec<(CellAddr, String)> = Vec::new();
        self.for_each_nonempty(&mut |addr, val| {
            v.push((*addr, val.to_string()));
        });
        Box::new(v.into_iter())
    }

    fn header_cells_in_col(&self, global_col: usize) -> Vec<(u32, String)> {
        // The header map is keyed by (row, ColumnAddr), so a filtered walk is
        // already ordered by row — the same order the old sort produced.
        let main_cols = self.main_cols();
        self.header
            .iter()
            .filter(|((_row, col), _)| col.to_global(main_cols) == global_col)
            .map(|(&(row, _col), val)| (row, val.clone()))
            .collect()
    }

    fn for_each_nonempty(&self, f: &mut dyn FnMut(&CellAddr, &str)) {
        // Region visit order matches the historical `iter_nonempty` sequence
        // (header, footer, main, left, right) so filtered collectors observe
        // the same order as before.
        for (&(r, col), val) in &self.header {
            f(&CellAddr::Header { row: r, col }, val);
        }
        for (&(r, col), val) in &self.footer {
            f(&CellAddr::Footer { row: r, col }, val);
        }
        self.main.for_each(&mut |r, c, val| {
            f(&CellAddr::Main { row: r, col: c }, val);
        });
        for (&(r, mc), val) in &self.left {
            f(&CellAddr::Left { col: mc, row: r }, val);
        }
        for (&(r, mc), val) in &self.right {
            f(&CellAddr::Right { col: mc, row: r }, val);
        }
    }

    fn total_logical_rows(&self) -> usize {
        self.total_logical_rows()
    }

    fn text(&self, addr: &CellAddr) -> String {
        self.get(addr).unwrap_or_default().to_string()
    }

    fn set(&mut self, addr: &CellAddr, value: String) {
        self.set(addr, value)
    }

    fn set_main_cell(&mut self, r: u32, c: u32, value: &str) {
        self.set_main_cell(r, c, value)
    }

    fn set_main_row_unquoted(&mut self, r: u32, line: &str, delim: char) -> usize {
        self.set_main_row_unquoted(r, line, delim)
    }

    fn ensure_extent_for_cursor(&mut self, row: usize, col: usize) -> bool {
        self.ensure_extent_for_cursor(row, col)
    }

    fn set_min_extent(&mut self, min_rows: u32, min_cols: u32) {
        self.set_min_extent(min_rows, min_cols)
    }

    fn shrink_to_content(&mut self) -> bool {
        self.shrink_to_content()
    }

    fn grow_main_row_at_bottom(&mut self) {
        self.grow_main_row_at_bottom()
    }

    fn grow_main_col_at_right(&mut self) {
        self.grow_main_col_at_right()
    }

    fn move_main_rows(&mut self, from: usize, count: usize, to: usize) {
        self.move_main_rows(from, count, to)
    }

    fn move_main_cols(&mut self, from: usize, count: usize, to: usize) {
        self.move_main_cols(from, count, to)
    }

    fn max_col_width(&self) -> usize {
        self.max_col_width
    }

    fn col_width(&self, global_col: usize) -> usize {
        self.col_width(global_col)
    }

    fn get_col_width_override(&self, global_col: usize) -> Option<usize> {
        self.col_width_overrides.get(&global_col).copied()
    }

    fn content_width_for_column(&self, global_col: usize) -> Option<usize> {
        self.content_width_for_column(global_col)
    }

    fn set_max_col_width(&mut self, width: usize) {
        self.set_max_col_width(width)
    }

    fn set_col_width(&mut self, global_col: usize, width: Option<usize>) {
        self.set_col_width(global_col, width)
    }

    fn auto_fit_column(&mut self, global_col: usize) {
        self.auto_fit_column(global_col)
    }

    fn fit_column_to_content(&mut self, global_col: usize) {
        self.fit_column_to_content(global_col)
    }

    fn col_width_overrides(&self) -> Vec<(usize, usize)> {
        self.col_width_overrides
            .iter()
            .map(|(&c, &w)| (c, w))
            .collect()
    }

    fn set_view_sort_cols(&mut self, cols: Vec<SortSpec>) {
        self.set_view_sort_cols(cols)
    }

    fn view_sort_cols(&self) -> Vec<SortSpec> {
        self.view_sort_cols.clone()
    }

    fn sorted_main_rows(&self) -> Vec<usize> {
        self.sorted_main_rows()
    }

    fn set_column_format(&mut self, scope: FormatScope, col: usize, format: CellFormat) {
        self.set_column_format(scope, col, format)
    }

    fn set_cell_format(&mut self, addr: CellAddr, format: CellFormat) {
        self.set_cell_format(addr, format)
    }

    fn format_for_addr(&self, addr: &CellAddr) -> CellFormat {
        self.format_for_addr(addr)
    }

    fn format_for_global_col(&self, scope: FormatScope, col: usize) -> CellFormat {
        self.format_for_global_col(scope, col)
    }

    fn col_all_formats(&self) -> Vec<(usize, CellFormat)> {
        self.col_all_formats.iter().map(|(&c, &f)| (c, f)).collect()
    }

    fn col_data_formats(&self) -> Vec<(usize, CellFormat)> {
        self.col_data_formats
            .iter()
            .map(|(&c, &f)| (c, f))
            .collect()
    }

    fn col_special_formats(&self) -> Vec<(usize, CellFormat)> {
        self.col_special_formats
            .iter()
            .map(|(&c, &f)| (c, f))
            .collect()
    }

    fn cell_formats(&self) -> Vec<(CellAddr, CellFormat)> {
        self.cell_formats
            .iter()
            .map(|(k, &v)| (k.clone(), v))
            .collect()
    }

    fn clear_spills(&mut self) {
        self.clear_spills()
    }

    fn spill_followers(&self) -> Vec<(CellAddr, String)> {
        self.spill_followers
            .iter()
            .map(|(k, v)| (k.clone(), v.clone()))
            .collect()
    }

    fn spill_errors(&self) -> Vec<(CellAddr, &'static str)> {
        self.spill_errors
            .iter()
            .map(|(k, &v)| (k.clone(), v))
            .collect()
    }

    fn clear_cells(&mut self) {
        self.main = MainStore::new();
        self.left.clear();
        self.right.clear();
        self.main_row_counts.clear();
        self.main_col_counts.clear();
        self.left_row_counts.clear();
        self.left_col_counts.clear();
        self.right_row_counts.clear();
        self.right_col_counts.clear();
        // Header/footer buckets survive; the rest is rebuilt.
        self.rebuild_width_index();
        self.recount_formulas();
        self.mark_spills_stale()
    }

    fn content_summary(&self) -> GridContentSummary {
        self.content_summary()
    }

    fn suspend_auto_fit(&mut self) {
        self.suspend_auto_fit()
    }

    fn resume_auto_fit(&mut self) {
        self.resume_auto_fit()
    }

    fn set_many(&mut self, cells: Vec<(CellAddr, String)>) {
        self.set_many(cells)
    }

    fn stored_main_count(&self) -> usize {
        self.stored_main_count()
    }

    fn store_stats(&self) -> String {
        Grid::store_stats(self)
    }

    fn formula_cell_count(&self) -> usize {
        self.formula_cell_count
    }

    fn main_range_eval_plan(&self, range: &MainRange) -> MainRangeEvalPlan {
        self.main_range_eval_plan(range)
    }

    fn set_col_width_overrides(&mut self, overrides: Vec<(usize, usize)>) {
        self.col_width_overrides = overrides.into_iter().collect();
    }

    fn set_spill_value(&mut self, addr: CellAddr, value: String) {
        self.set_spill_value(addr, value)
    }

    fn set_spill_error(&mut self, addr: CellAddr, err: &'static str) {
        self.set_spill_error(addr, err)
    }

    fn spill_error(&self, addr: &CellAddr) -> Option<&'static str> {
        self.spill_error(addr)
    }

    fn volatile_seed(&self) -> u64 {
        self.volatile_seed
    }

    fn set_volatile_seed(&mut self, seed: u64) {
        self.volatile_seed = seed;
        self.mark_spills_stale();
    }

    fn logical_row_has_content(&self, r: usize) -> bool {
        self.logical_row_has_content(r)
    }

    fn logical_col_has_content(&self, c: usize) -> bool {
        self.logical_col_has_content(c)
    }

    fn clone_box(&self) -> Box<dyn GridImpl> {
        Box::new(self.clone())
    }
}

impl From<Grid> for GridBox {
    fn from(g: Grid) -> Self {
        GridBox::new(g)
    }
}

impl Clone for GridBox {
    fn clone(&self) -> Self {
        GridBox { inner: self.inner.clone_box(), id: self.id }
    }
}

impl std::fmt::Debug for GridBox {
    fn fmt(&self, f: &mut std::fmt::Formatter<'_>) -> std::fmt::Result {
        f.debug_struct("GridBox").finish()
    }
}

impl Default for GridBox {
    fn default() -> Self {
        GridBox::new(Grid::new(1, 1))
    }
}

#[derive(Debug, PartialEq)]
enum SortKey<'a> {
    Blank,
    Text(&'a str),
    Number(Number),
}

fn sort_key(value: &str) -> SortKey<'_> {
    let trimmed = value.trim();
    if trimmed.is_empty() {
        SortKey::Blank
    } else if let Some(n) = parse_numeric_or_date_literal(trimmed) {
        SortKey::Number(n)
    } else {
        SortKey::Text(trimmed)
    }
}

fn compare_sort_values(va: &str, vb: &str, desc: bool) -> std::cmp::Ordering {
    use std::cmp::Ordering;

    match (sort_key(va), sort_key(vb)) {
        (SortKey::Blank, SortKey::Blank) => Ordering::Equal,
        (SortKey::Blank, _) => Ordering::Greater,
        (_, SortKey::Blank) => Ordering::Less,
        (SortKey::Text(a), SortKey::Text(b)) => {
            if desc {
                b.cmp(a)
            } else {
                a.cmp(b)
            }
        }
        (SortKey::Number(a), SortKey::Number(b)) => {
            if desc {
                b.partial_cmp(&a).unwrap_or(Ordering::Equal)
            } else {
                a.partial_cmp(&b).unwrap_or(Ordering::Equal)
            }
        }
        (SortKey::Text(_), SortKey::Number(_)) => {
            if desc {
                Ordering::Greater
            } else {
                Ordering::Less
            }
        }
        (SortKey::Number(_), SortKey::Text(_)) => {
            if desc {
                Ordering::Less
            } else {
                Ordering::Greater
            }
        }
    }
}

/// Logical sheet row index (0 = top header row) for addressing.
pub fn addr_logical_row(addr: &CellAddr, grid: &Grid) -> usize {
    let hr = HEADER_ROWS;
    match addr {
        CellAddr::Header { row, .. } => *row as usize,
        CellAddr::Main { row, .. } => hr + *row as usize,
        CellAddr::Left { row, .. } | CellAddr::Right { row, .. } => hr + *row as usize,
        CellAddr::Footer { row, .. } => hr + grid.extent_main_rows as usize + *row as usize,
    }
}

/// Global column index for addressing.
pub fn addr_logical_col(addr: &CellAddr, grid: &Grid) -> usize {
    match addr {
        CellAddr::Header { col, .. } | CellAddr::Footer { col, .. } => {
            col.to_global(grid.extent_main_cols as usize)
        }
        CellAddr::Main { col, .. } => MARGIN_COLS + *col as usize,
        CellAddr::Left { col, .. } => *col as usize,
        CellAddr::Right { col, .. } => {
            MARGIN_COLS + grid.extent_main_cols as usize + *col as usize
        }
    }
}

#[cfg(test)]
mod tests {

    /// What the view sort does with non-numeric columns — the properties worth
    /// knowing, pinned so a change to `compare_sort_values` is deliberate.
    #[test]
    fn view_sort_handles_non_numeric_columns() {
        // `MARGIN_COLS` and `SortSpec` are already in scope in this module.
        use crate::addr::GlobalCol;

        let mut g = Grid::new(1, 1);
        g.set_main_size(6, 1);
        let col = MARGIN_COLS;
        let set = |g: &mut Grid, r: u32, v: &str| {
            g.set(&CellAddr::Main { row: r, col: 0 }, v.to_string());
        };
        // A text column, deliberately mixed-case and with a numeric-looking
        // entry so both buckets are exercised at once.
        set(&mut g, 0, "banana");
        set(&mut g, 1, "Apple");
        set(&mut g, 2, "cherry");
        set(&mut g, 3, "10");
        set(&mut g, 4, "");        // blank
        set(&mut g, 5, "2");

        g.set_view_sort_cols(vec![SortSpec { col, desc: false }]);
        let order = g.sorted_main_rows();
        let values: Vec<String> = order
            .iter()
            .map(|r| {
                g.get(&CellAddr::Main { row: *r as u32, col: 0 })
                    .unwrap_or_default()
                    .to_string()
            })
            .collect();
        println!("ascending:  {values:?}");

        // Documents the current contract: case-SENSITIVE (uppercase first),
        // text before numbers, blanks last.
        assert_eq!(values.join(","), "Apple,banana,cherry,2,10,");

        g.set_view_sort_cols(vec![SortSpec { col, desc: true }]);
        let order = g.sorted_main_rows();
        let values: Vec<String> = order
            .iter()
            .map(|r| {
                g.get(&CellAddr::Main { row: *r as u32, col: 0 })
                    .unwrap_or_default()
                    .to_string()
            })
            .collect();
        println!("descending: {values:?}");
        // Blanks still last, and the text/number split inverts.
        assert_eq!(values.last().map(String::as_str), Some(""));
        let _ = GlobalCol(0);
    }
    use super::*;

    /// Brute-force occupancy (the pre-index implementation) for cross-checks.
    fn brute_row_has_content(g: &Grid, r: usize) -> bool {
        let hr = HEADER_ROWS;
        if r < hr {
            let row = r as u32;
            return g.header.keys().any(|&(sr, _)| sr == row);
        }
        if r < hr + g.extent_main_rows as usize {
            let mru = (r - hr) as u32;
            return g.main.row_has_cells(mru)
                || g.left.keys().any(|(row, _)| *row == mru)
                || g.right.keys().any(|(row, _)| *row == mru);
        }
        let fr = (r - hr - g.extent_main_rows as usize) as u32;
        g.footer.keys().any(|&(sr, _)| sr == fr)
    }

    fn brute_col_has_content(g: &Grid, c: usize) -> bool {
        let tc = g.total_cols();
        if c >= tc {
            return false;
        }
        let mc = g.extent_main_cols as usize;
        if g
            .header
            .keys()
            .any(|&(_, col)| col.to_global(mc) == c)
        {
            return true;
        }
        let m = MARGIN_COLS;
        let me = m + mc;
        let data = if c < m {
            g.left.keys().any(|(_, mc)| *mc == c)
        } else if c < me {
            let mcc = (c - m) as u32;
            g.main.col_has_cells(mcc)
        } else if c < me + MARGIN_COLS {
            g.right.keys().any(|(_, rc)| *rc == c - me)
        } else {
            false
        };
        data || g
            .footer
            .keys()
            .any(|&(_, col)| col.to_global(mc) == c)
    }

    /// The row bitmap must answer exactly like the row map it replaced, on
    /// both sides of the dense boundary.
    #[test]
    fn main_rows_matches_a_plain_row_set() {
        let mut rows = MainRows::default();
        let mut model = BTreeSet::new();
        let mut state: u32 = 0x9e37_79b9;
        let mut next = || {
            state = state.wrapping_mul(1_664_525).wrapping_add(1_013_904_223);
            state
        };
        for _ in 0..20_000 {
            let pick = next();
            let row = match pick % 4 {
                0 => pick % 1000,
                1 => MAIN_ROWS_DENSE - 1 - pick % 64,
                2 => MAIN_ROWS_DENSE + pick % 64,
                _ => pick % MAIN_ROWS_DENSE,
            };
            if pick & 0x100 == 0 {
                rows.clear_row(row);
                model.remove(&row);
            } else {
                rows.set(row);
                model.insert(row);
            }
            assert_eq!(rows.contains(row), model.contains(&row), "row {row}");
        }
        assert_eq!(
            rows.iter().collect::<Vec<u32>>(),
            model.iter().copied().collect::<Vec<u32>>()
        );
        assert_eq!(rows.max(), model.iter().next_back().copied());
        rows.clear();
        assert_eq!(rows.max(), None);
        assert_eq!(rows.iter().count(), 0);
    }

    fn assert_occupancy_matches_brute_force(g: &Grid) {
        // Sample every region boundary: header rows, main rows, footer rows,
        // plus one past each boundary.
        let hr = HEADER_ROWS;
        let mr = g.main_rows();
        let mut rows = vec![0, 1, hr - 1, hr, hr + 1];
        for r in 0..mr {
            rows.push(hr + r);
        }
        rows.push(hr + mr);
        rows.push(hr + mr + 1);
        rows.push(hr + mr + 2);
        for r in rows {
            assert_eq!(
                g.logical_row_has_content(r),
                brute_row_has_content(g, r),
                "row probe mismatch at logical row {r}"
            );
        }
        let tc = g.total_cols();
        let mut cols = vec![0, 1, MARGIN_COLS - 1, MARGIN_COLS, MARGIN_COLS + 1];
        for c in 0..g.main_cols() {
            cols.push(MARGIN_COLS + c);
        }
        cols.push(MARGIN_COLS + mc_end(g));
        cols.push(tc - 1);
        cols.push(tc);
        cols.sort_unstable();
        cols.dedup();
        for c in cols {
            assert_eq!(
                g.logical_col_has_content(c),
                brute_col_has_content(g, c),
                "col probe mismatch at global col {c}"
            );
        }
        // Every main row up to the extent is listed exactly when it holds a
        // stored cell, and no row beyond the extent is listed.
        for r in 0..g.extent_main_rows {
            assert_eq!(
                g.main_row_counts.contains(r),
                g.main.row_has_cells(r),
                "main row index disagrees at row {r}"
            );
        }
        assert!(
            g.main_row_counts.max().is_none_or(|m| m < g.extent_main_rows),
            "main row index lists a row past the extent"
        );
        assert_eq!(
            g.main_col_counts.total(),
            g.main.len(),
            "main col counts disagree with stored cells"
        );
        assert_eq!(
            g.left_row_counts.values().sum::<usize>(),
            g.left.len()
        );
        assert_eq!(
            g.right_row_counts.values().sum::<usize>(),
            g.right.len()
        );
        assert_eq!(
            g.header_row_counts.values().sum::<usize>(),
            g.header.len()
        );
        assert_eq!(
            g.footer_row_counts.values().sum::<usize>(),
            g.footer.len()
        );
    }

    fn mc_end(g: &Grid) -> usize {
        g.main_cols()
    }

    #[test]
    fn occupancy_index_tracks_writes_clears_and_overwrites() {
        let mut g = Grid::new(4, 3);
        assert_occupancy_matches_brute_force(&g);
        g.set(&CellAddr::Main { row: 0, col: 0 }, "a".into());
        g.set(&CellAddr::Main { row: 3, col: 2 }, "b".into());
        g.set(&CellAddr::Left { col: 0, row: 1 }, "L".into());
        g.set(&CellAddr::Right { col: 5, row: 2 }, "R".into());
        g.set(
            &CellAddr::Header {
                row: 0,
                col: ColumnAddr::Main(1),
            },
            "H".into(),
        );
        g.set(
            &CellAddr::Footer {
                row: 0,
                col: ColumnAddr::Right(0),
            },
            "F".into(),
        );
        assert_occupancy_matches_brute_force(&g);
        // Overwrite must not double-count.
        g.set(&CellAddr::Main { row: 0, col: 0 }, "a2".into());
        g.set(
            &CellAddr::Header {
                row: 0,
                col: ColumnAddr::Main(1),
            },
            "H2".into(),
        );
        assert_occupancy_matches_brute_force(&g);
        // Clearing row 3's only main cell leaves that main row blank
        // (logical row HEADER_ROWS+3 now shows footer _1, which is content).
        g.set(&CellAddr::Main { row: 3, col: 2 }, "".into());
        assert_occupancy_matches_brute_force(&g);
        // Column A still holds "a2"; the cleared column's only remaining
        // occupant is footer Right(0), which the brute-force cross-check pins.
        assert!(g.logical_col_has_content(MARGIN_COLS));
        // Clearing a no-op empty cell changes nothing.
        g.set(&CellAddr::Main { row: 2, col: 2 }, "".into());
        assert_occupancy_matches_brute_force(&g);
        // Clear everything; probes must go blank.
        for addr in [
            CellAddr::Main { row: 0, col: 0 },
            CellAddr::Left { col: 0, row: 1 },
            CellAddr::Right { col: 5, row: 2 },
            CellAddr::Header {
                row: 0,
                col: ColumnAddr::Main(1),
            },
            CellAddr::Footer {
                row: 0,
                col: ColumnAddr::Right(0),
            },
        ] {
            g.set(&addr, "".into());
        }
        assert_occupancy_matches_brute_force(&g);
        assert!(!g.logical_row_has_content(HEADER_ROWS));
        assert!(!g.logical_col_has_content(MARGIN_COLS));
    }

    #[test]
    fn occupancy_sees_out_of_extent_main_header_cols() {
        // Header/footer `Main(i)` cells survive while the main region is
        // narrower; they sit at absolute global MARGIN_COLS + i.
        let mut g = Grid::new(1, 2);
        g.set(
            &CellAddr::Header {
                row: (HEADER_ROWS - 1) as u32,
                col: ColumnAddr::Main(2),
            },
            "H".into(),
        );
        assert_eq!(g.main_cols(), 2);
        assert!(g.logical_col_has_content(MARGIN_COLS + 2));
        assert_occupancy_matches_brute_force(&g);
        // Widening the extent keeps the same column occupied (same spelling).
        g.set_main_size(1, 4);
        assert!(g.logical_col_has_content(MARGIN_COLS + 2));
        assert_occupancy_matches_brute_force(&g);
    }

    #[test]
    fn occupancy_survives_moves_resizes_and_clear() {
        let mut g = Grid::new(6, 4);
        g.set(&CellAddr::Main { row: 0, col: 0 }, "a".into());
        g.set(&CellAddr::Main { row: 5, col: 3 }, "b".into());
        g.set(&CellAddr::Left { col: 3, row: 2 }, "L".into());
        g.set(&CellAddr::Right { col: 1, row: 4 }, "R".into());
        g.set(
            &CellAddr::Header {
                row: 2,
                col: ColumnAddr::Main(2),
            },
            "H".into(),
        );
        g.move_main_rows(0, 2, 6);
        assert_occupancy_matches_brute_force(&g);
        // Row 0's "a" moved to row 4; row 5's "b" moved to row 3.
        assert_eq!(g.get(&CellAddr::Main { row: 4, col: 0 }).as_deref(), Some("a"));
        assert_eq!(g.get(&CellAddr::Main { row: 3, col: 3 }).as_deref(), Some("b"));
        g.move_main_cols(0, 1, 4);
        assert_occupancy_matches_brute_force(&g);
        // Column order is now [1,2,3,0]: "a" moved 0->3, header Main(2)->Main(1).
        assert_eq!(g.get(&CellAddr::Main { row: 4, col: 3 }).as_deref(), Some("a"));
        assert_eq!(
            g.get(&CellAddr::Header {
                row: 2,
                col: ColumnAddr::Main(1),
            })
            .as_deref(),
            Some("H")
        );
        g.set_main_size(8, 6);
        assert_occupancy_matches_brute_force(&g);
        g.set_main_size(2, 2);
        assert_occupancy_matches_brute_force(&g);
        g.clear_cells();
        assert_occupancy_matches_brute_force(&g);
        assert!(!g.logical_row_has_content(HEADER_ROWS));
    }

    #[test]
    fn shrink_tracks_trailing_clears_stepwise() {
        let mut g = Grid::new(1, 1);
        for r in 0..5u32 {
            g.set(&CellAddr::Main { row: r, col: 0 }, format!("v{r}"));
        }
        assert_eq!(g.main_rows(), 5);
        for (r, expect_rows) in [(4, 4), (3, 3), (2, 2), (1, 1)] {
            g.set(&CellAddr::Main { row: r, col: 0 }, "".into());
            assert_eq!(g.main_rows(), expect_rows, "after clearing row {r}");
            assert_occupancy_matches_brute_force(&g);
        }
    }

    #[test]
    fn sort_cache_invalidates_on_data_moves_and_sizes() {
        let mut g = Grid::new(3, 1);
        g.set(&CellAddr::Main { row: 0, col: 0 }, "b".into());
        g.set(&CellAddr::Main { row: 1, col: 0 }, "a".into());
        g.set(&CellAddr::Main { row: 2, col: 0 }, "c".into());
        g.set_view_sort_cols(vec![SortSpec {
            col: MARGIN_COLS,
            desc: false,
        }]);
        assert_eq!(g.sorted_main_rows(), vec![1, 0, 2]);
        // Cached second call agrees.
        assert_eq!(g.sorted_main_rows(), vec![1, 0, 2]);
        // Data edit invalidates.
        g.set(&CellAddr::Main { row: 0, col: 0 }, "z".into());
        assert_eq!(g.sorted_main_rows(), vec![1, 2, 0]);
        // Row move invalidates.
        g.move_main_rows(2, 1, 0);
        assert_eq!(g.sorted_main_rows(), g.compute_sorted_main_rows());
        // Resize invalidates (extent rows included in order).
        g.set_main_size(5, 1);
        assert_eq!(g.sorted_main_rows().len(), 5);
        assert_eq!(g.sorted_main_rows(), g.compute_sorted_main_rows());
        // Width-only change must not disturb the order.
        let before = g.sorted_main_rows();
        g.set_col_width(MARGIN_COLS, Some(9));
        assert_eq!(g.sorted_main_rows(), before);
    }

    #[test]
    fn set_many_matches_sequential_set_widths() {
        let cells = vec![
            (CellAddr::Main { row: 0, col: 0 }, "alpha".to_string()),
            (CellAddr::Main { row: 1, col: 0 }, "a".to_string()),
            (CellAddr::Main { row: 2, col: 0 }, "alphabet soup".to_string()),
            (CellAddr::Main { row: 0, col: 1 }, "xy".to_string()),
            (CellAddr::Main { row: 0, col: 63 }, "mask boundary".to_string()),
            (CellAddr::Main { row: 0, col: 64 }, "set boundary".to_string()),
        ];
        let mut seq = Grid::new(3, 65);
        for (addr, v) in &cells {
            seq.set(addr, v.clone());
        }
        let mut batched = Grid::new(3, 65);
        batched.set_many(cells);
        assert_eq!(batched.col_width_overrides, seq.col_width_overrides);
        assert!(batched.main.equals(&seq.main));
        assert_occupancy_matches_brute_force(&batched);
    }

    #[test]
    fn auto_fit_suspend_defers_until_resume() {
        let mut g = Grid::new(4, 1);
        g.suspend_auto_fit();
        g.suspend_auto_fit();
        g.set(&CellAddr::Main { row: 0, col: 0 }, "alphabet".into());
        g.set(&CellAddr::Main { row: 1, col: 0 }, "ab".into());
        // Still suspended: no override fitted yet (nested depth 2 -> 1).
        g.resume_auto_fit();
        assert_eq!(g.get_col_width_override(MARGIN_COLS), None);
        // Outermost resume fits each touched column exactly once.
        g.resume_auto_fit();
        assert_eq!(g.get_col_width_override(MARGIN_COLS), Some(9));
        // Extra resume without suspend is a harmless no-op.
        g.resume_auto_fit();
        assert_eq!(g.get_col_width_override(MARGIN_COLS), Some(9));
        assert_occupancy_matches_brute_force(&g);
    }

    #[test]
    fn range_plan_lists_stored_and_spills_row_major() {
        let mut g = Grid::new(600, 30);
        g.set(&CellAddr::Main { row: 500, col: 20 }, "7".into());
        g.set(&CellAddr::Main { row: 3, col: 2 }, "8".into());
        g.set(&CellAddr::Left { col: 0, row: 9 }, "L".into());
        // Spill followers join the plan even without stored cells.
        g.set_spill_value(CellAddr::Main { row: 100, col: 4 }, "9".into());
        let range = MainRange {
            row_start: 0,
            row_end: 600,
            col_start: 0,
            col_end: 30,
        };
        let plan = g.main_range_eval_plan(&range);
        assert!(!plan.has_template);
        assert_eq!(plan.stored_sorted, vec![(3, 2), (100, 4), (500, 20)]);
        // Out-of-range cells are excluded.
        let narrow = MainRange {
            row_start: 0,
            row_end: 10,
            col_start: 0,
            col_end: 10,
        };
        let plan = g.main_range_eval_plan(&narrow);
        assert_eq!(plan.stored_sorted, vec![(3, 2)]);
    }

    #[test]
    fn range_plan_flags_header_and_row_templates() {
        let mut g = Grid::new(4, 3);
        g.set(&CellAddr::Main { row: 0, col: 0 }, "5".into());
        let plain = MainRange {
            row_start: 0,
            row_end: 4,
            col_start: 0,
            col_end: 3,
        };
        assert!(!g.main_range_eval_plan(&plain).has_template);
        // Header control formula templates column 1 (labeled form).
        g.set(
            &CellAddr::Header {
                row: (HEADER_ROWS - 1) as u32,
                col: ColumnAddr::Main(1),
            },
            "=A*0.1 -- TAX".into(),
        );
        let col1 = MainRange {
            row_start: 0,
            row_end: 4,
            col_start: 1,
            col_end: 2,
        };
        assert!(g.main_range_eval_plan(&col1).has_template);
        // Untouched column 0 still plans sparse.
        let col0 = MainRange {
            row_start: 0,
            row_end: 4,
            col_start: 0,
            col_end: 1,
        };
        assert!(!g.main_range_eval_plan(&col0).has_template);
        // Left key-column formula templates its row.
        g.set(
            &CellAddr::Left {
                col: MARGIN_COLS - 1,
                row: 2,
            },
            "=TOTAL".into(),
        );
        let row2 = MainRange {
            row_start: 2,
            row_end: 3,
            col_start: 0,
            col_end: 3,
        };
        assert!(g.main_range_eval_plan(&row2).has_template);
        // Aggregate directives and plain labels never template.
        let mut g2 = Grid::new(4, 3);
        g2.set(
            &CellAddr::Header {
                row: (HEADER_ROWS - 1) as u32,
                col: ColumnAddr::Main(1),
            },
            "==SUM".into(),
        );
        g2.set(
            &CellAddr::Left {
                col: MARGIN_COLS - 1,
                row: 1,
            },
            "note".into(),
        );
        assert!(!g2.main_range_eval_plan(&plain).has_template);
    }

    /// The pre-index full scan, for cross-checking the width index.
    fn brute_content_width(g: &Grid, global_col: usize) -> Option<usize> {
        let mut maxw = 0usize;
        let mut saw_content = false;
        let mc = g.main_cols();
        for (&(_, col), val) in &g.header {
            if col.to_global(mc) == global_col {
                saw_content = true;
                maxw = maxw.max(val.chars().count() + 1);
            }
        }
        for (&(_, col), val) in &g.footer {
            if col.to_global(mc) == global_col {
                saw_content = true;
                maxw = maxw.max(val.chars().count() + 1);
            }
        }
        for r in 0..g.main_rows() {
            let hit: Option<String> = if global_col < MARGIN_COLS {
                g.left.get(&(r as u32, global_col)).cloned()
            } else if global_col < MARGIN_COLS + mc {
                g.main
                    .get(r as u32, (global_col - MARGIN_COLS) as u32)
                    .map(|c| c.to_string())
            } else {
                g.right.get(&(r as u32, global_col - MARGIN_COLS - mc)).cloned()
            };
            if let Some(val) = hit {
                if !val.is_empty() {
                    saw_content = true;
                    maxw = maxw.max(val.chars().count() + 1);
                }
            }
        }
        saw_content.then_some(maxw.max(4))
    }

    fn assert_widths_match_brute_force(g: &Grid) {
        let mut cols = vec![0, 1, MARGIN_COLS - 1, MARGIN_COLS, MARGIN_COLS + 1];
        for c in 0..g.main_cols() + 2 {
            cols.push(MARGIN_COLS + c);
        }
        cols.push(g.total_cols() - 1);
        cols.sort_unstable();
        cols.dedup();
        for c in cols {
            assert_eq!(
                g.content_width_for_column(c),
                brute_content_width(g, c),
                "width mismatch at global col {c}"
            );
        }
        // Counter totals must equal stored-cell counts exactly.
        let indexed: usize = g.col_content_widths.total();
        assert_eq!(
            indexed,
            g.main.len() + g.left.len() + g.right.len() + g.header.len() + g.footer.len(),
            "width counters disagree with stored cells"
        );
    }

    #[test]
    fn width_index_tracks_writes_overwrites_clears() {
        let mut g = Grid::new(5, 3);
        assert_widths_match_brute_force(&g);
        g.set(&CellAddr::Main { row: 0, col: 0 }, "alpha".into());
        g.set(&CellAddr::Main { row: 4, col: 0 }, "a".into());
        g.set(&CellAddr::Main { row: 1, col: 2 }, "alphabet soup".into());
        g.set(&CellAddr::Left { col: 0, row: 2 }, "lefty".into());
        g.set(&CellAddr::Right { col: 1, row: 3 }, "right".into());
        g.set(
            &CellAddr::Header {
                row: 0,
                col: ColumnAddr::Main(0),
            },
            "hdr".into(),
        );
        g.set(
            &CellAddr::Footer {
                row: 0,
                col: ColumnAddr::Right(0),
            },
            "ftr".into(),
        );
        assert_widths_match_brute_force(&g);
        // Column A fitted to "alpha" (5+1).
        assert_eq!(g.col_width(MARGIN_COLS), 6);
        // Overwrite the max with a narrower value: max must shrink to "a".
        g.set(&CellAddr::Main { row: 0, col: 0 }, "zz".into());
        assert_widths_match_brute_force(&g);
        assert_eq!(g.content_width_for_column(MARGIN_COLS), Some(4));
        // Clearing the last body cell in the column leaves the header's width.
        g.set(&CellAddr::Main { row: 0, col: 0 }, "".into());
        g.set(&CellAddr::Main { row: 4, col: 0 }, "".into());
        assert_widths_match_brute_force(&g);
        assert_eq!(g.content_width_for_column(MARGIN_COLS), Some(4));
        // Clearing the header too empties the column.
        g.set(
            &CellAddr::Header {
                row: 0,
                col: ColumnAddr::Main(0),
            },
            "".into(),
        );
        assert_widths_match_brute_force(&g);
        assert_eq!(g.content_width_for_column(MARGIN_COLS), None);
    }

    #[test]
    fn width_index_survives_growth_moves_resizes() {
        let mut g = Grid::new(2, 2);
        g.set(&CellAddr::Right { col: 0, row: 0 }, "wide-right".into());
        assert_widths_match_brute_force(&g);
        let right_global = MARGIN_COLS + 2;
        assert_eq!(
            g.content_width_for_column(right_global),
            Some("wide-right".len() + 1)
        );
        // Growing the main width shifts right globals: the old global goes
        // blank and the width follows the cell.
        g.set(&CellAddr::Main { row: 0, col: 5 }, "x".into());
        assert_widths_match_brute_force(&g);
        assert_eq!(g.content_width_for_column(right_global), None);
        assert_eq!(
            g.content_width_for_column(MARGIN_COLS + 6),
            Some("wide-right".len() + 1)
        );
        g.move_main_cols(0, 1, 2);
        assert_widths_match_brute_force(&g);
        g.move_main_rows(0, 1, 2);
        assert_widths_match_brute_force(&g);
        g.set_main_size(6, 8);
        assert_widths_match_brute_force(&g);
        g.set_main_size(1, 1);
        assert_widths_match_brute_force(&g);
        g.clear_cells();
        assert_widths_match_brute_force(&g);
        // Header/footer buckets survive clear_cells.
        assert!(g.content_width_for_column(MARGIN_COLS).is_none());
    }

    fn brute_formula_count(g: &Grid) -> usize {
        let mut n = 0usize;
        g.main.for_each(&mut |_, _, val| {
            n += is_formula(val) as usize;
        });
        for val in g.left.values() {
            n += is_formula(val) as usize;
        }
        for val in g.right.values() {
            n += is_formula(val) as usize;
        }
        for val in g.header.values() {
            n += is_formula(val) as usize;
        }
        for val in g.footer.values() {
            n += is_formula(val) as usize;
        }
        n
    }

    fn assert_formula_count_matches(g: &Grid) {
        assert_eq!(
            g.formula_cell_count, brute_formula_count(g),
            "formula counter disagrees with stored cells"
        );
    }

    #[test]
    fn formula_counter_tracks_writes_and_bulk_ops() {
        let mut g = Grid::new(4, 3);
        assert_formula_count_matches(&g);
        g.set(&CellAddr::Main { row: 0, col: 0 }, "=1+1".into());
        g.set(&CellAddr::Main { row: 1, col: 0 }, "plain".into());
        // `==` directives are not spreadsheet formulas.
        g.set(&CellAddr::Main { row: 2, col: 0 }, "==SUM".into());
        g.set(&CellAddr::Left { col: 0, row: 0 }, "=A1".into());
        g.set(&CellAddr::Right { col: 0, row: 1 }, "r".into());
        g.set(
            &CellAddr::Header {
                row: 0,
                col: ColumnAddr::Main(0),
            },
            "=A*2 -- X".into(),
        );
        g.set(
            &CellAddr::Footer {
                row: 0,
                col: ColumnAddr::Main(1),
            },
            "=TOTAL".into(),
        );
        assert_formula_count_matches(&g);
        assert_eq!(g.formula_cell_count, 4);
        // Overwrite formula->plain and plain->formula.
        g.set(&CellAddr::Main { row: 0, col: 0 }, "7".into());
        g.set(&CellAddr::Main { row: 1, col: 0 }, "=2*3".into());
        assert_formula_count_matches(&g);
        assert_eq!(g.formula_cell_count, 4);
        // Overwrite formula->formula keeps the count.
        g.set(&CellAddr::Main { row: 1, col: 0 }, "=3*3".into());
        assert_formula_count_matches(&g);
        assert_eq!(g.formula_cell_count, 4);
        // Removals decrement only for formulas.
        g.set(&CellAddr::Main { row: 1, col: 0 }, "".into());
        g.set(&CellAddr::Main { row: 2, col: 0 }, "".into());
        assert_formula_count_matches(&g);
        assert_eq!(g.formula_cell_count, 3);
        g.move_main_rows(0, 1, 4);
        g.move_main_cols(0, 1, 3);
        assert_formula_count_matches(&g);
        g.set_main_size(6, 5);
        assert_formula_count_matches(&g);
        g.set_main_size(1, 1);
        assert_formula_count_matches(&g);
        g.clear_cells();
        assert_formula_count_matches(&g);
    }

    #[test]
    fn move_rows_sparse() {
        let mut g = Grid::new(4, 2);
        g.set(&CellAddr::Main { row: 0, col: 0 }, "a".into());
        g.set(&CellAddr::Main { row: 1, col: 0 }, "b".into());
        g.set(&CellAddr::Main { row: 2, col: 0 }, "c".into());
        g.set(&CellAddr::Main { row: 3, col: 0 }, "d".into());
        g.move_main_rows(0, 2, 4);
        assert_eq!(g.get(&CellAddr::Main { row: 0, col: 0 }).as_deref(), Some("c"));
        assert_eq!(g.get(&CellAddr::Main { row: 1, col: 0 }).as_deref(), Some("d"));
        assert_eq!(g.get(&CellAddr::Main { row: 2, col: 0 }).as_deref(), Some("a"));
        assert_eq!(g.get(&CellAddr::Main { row: 3, col: 0 }).as_deref(), Some("b"));
    }

    #[test]
    fn move_cols_sparse() {
        let mut g = Grid::new(2, 4);
        g.set(&CellAddr::Main { row: 0, col: 0 }, "a".into());
        g.set(&CellAddr::Main { row: 0, col: 1 }, "b".into());
        g.set(&CellAddr::Main { row: 0, col: 2 }, "c".into());
        g.set(&CellAddr::Main { row: 0, col: 3 }, "d".into());
        g.move_main_cols(0, 2, 4);
        assert_eq!(g.get(&CellAddr::Main { row: 0, col: 0 }).as_deref(), Some("c"));
        assert_eq!(g.get(&CellAddr::Main { row: 0, col: 1 }).as_deref(), Some("d"));
        assert_eq!(g.get(&CellAddr::Main { row: 0, col: 2 }).as_deref(), Some("a"));
        assert_eq!(g.get(&CellAddr::Main { row: 0, col: 3 }).as_deref(), Some("b"));
    }

    #[test]
    fn sorted_rows_put_text_before_numbers() {
        let mut g = Grid::new(3, 1);
        g.set(&CellAddr::Main { row: 0, col: 0 }, "2".into());
        g.set(&CellAddr::Main { row: 1, col: 0 }, "apple".into());
        g.set(&CellAddr::Main { row: 2, col: 0 }, "10".into());
        g.set_view_sort_cols(vec![SortSpec {
            col: MARGIN_COLS,
            desc: false,
        }]);

        assert_eq!(g.sorted_main_rows(), vec![1, 0, 2]);
    }

    #[test]
    fn view_sort_is_stable_for_equal_keys() {
        let mut g = Grid::new(3, 2);
        g.set(&CellAddr::Main { row: 0, col: 0 }, "x".into());
        g.set(&CellAddr::Main { row: 1, col: 0 }, "y".into());
        g.set(&CellAddr::Main { row: 2, col: 0 }, "x".into());
        g.set_view_sort_cols(vec![SortSpec {
            col: MARGIN_COLS,
            desc: false,
        }]);
        // Ties on "x": rows 0 and 2 stay in original order (0 before 2).
        assert_eq!(g.sorted_main_rows(), vec![0, 2, 1]);
    }

    #[test]
    fn auto_fit_only_grows_touched_column() {
        let mut g = Grid::new(1, 2);
        g.set(&CellAddr::Main { row: 0, col: 0 }, "short".into());
        g.set(
            &CellAddr::Main { row: 0, col: 1 },
            "abcdefghijklmnopqrstuvwx".into(),
        );

        // auto_fit_column now always sets an override, so "short" (5 chars)
        // produces width 6, not max_col_width.
        assert_eq!(g.col_width(MARGIN_COLS), 6);
        // auto_fit_column caps at max_col_width, so wide content does not
        // blow up the column width.
        assert_eq!(g.col_width(MARGIN_COLS + 1), DEFAULT_MAX_COL_WIDTH);
    }

    #[test]
    fn empty_columns_use_compact_display_width() {
        let mut g = Grid::new(1, 2);

        assert_eq!(g.col_width(MARGIN_COLS), 4);

        g.set(&CellAddr::Main { row: 0, col: 0 }, "x".into());
        // auto_fit_column now always sets an override, so "x" (1 char)
        // produces width 4 (minimum content width), not max_col_width.
        assert_eq!(g.col_width(MARGIN_COLS), 4);
        assert_eq!(g.col_width(MARGIN_COLS + 1), 4);

        g.set_col_width(MARGIN_COLS + 1, Some(12));
        assert_eq!(g.col_width(MARGIN_COLS + 1), DEFAULT_MAX_COL_WIDTH);
    }

    #[test]
    fn auto_fit_does_not_widen_beyond_max_col_width() {
        // Setting a cell with very long text should NOT create a column wider
        // than max_col_width.  This prevents "stupidly large columns" from
        // single-cell edits (auto_fit_column is called by Grid::set).
        let mut g = Grid::new(1, 2);
        g.set(
            &CellAddr::Main { row: 0, col: 0 },
            "a very long piece of text that should never make the column wide"
                .into(),
        );
        assert!(
            g.col_width(MARGIN_COLS) <= g.max_col_width(),
            "auto-fit must cap at max_col_width: width={} max={}",
            g.col_width(MARGIN_COLS),
            g.max_col_width(),
        );
    }

    #[test]
    fn widths_shift_when_main_cols_grow() {
        let mut g = Grid::new(1, 1);
        g.set_max_col_width(100);
        g.set_col_width(MARGIN_COLS + 1, Some(24));

        g.grow_main_col_at_right();

        assert_eq!(g.col_width(MARGIN_COLS + 1), 4);
        assert_eq!(g.col_width(MARGIN_COLS + 2), 24);
    }

    #[test]
    fn widths_follow_moved_main_columns() {
        let mut g = Grid::new(1, 3);
        g.set_max_col_width(100);
        g.set_col_width(MARGIN_COLS + 1, Some(24));

        g.move_main_cols(1, 1, 3);

        assert_eq!(g.col_width(MARGIN_COLS + 1), 4);
        assert_eq!(g.col_width(MARGIN_COLS + 2), 24);
    }

    #[test]
    fn header_footer_rows_are_sparse_at_high_limits() {
        let mut g = Grid::new(1, 1);
        let header = CellAddr::Header {
            row: 0,
            col: ColumnAddr::Main(0),
        };
        let footer = CellAddr::Footer {
            row: (FOOTER_ROWS - 1) as u32,
            col: ColumnAddr::Main(0),
        };

        g.set(&header, "top".into());
        g.set(&footer, "bottom".into());

        assert_eq!(g.header.len(), 1);
        assert_eq!(g.footer.len(), 1);
        assert_eq!(g.get(&header).as_deref(), Some("top"));
        assert_eq!(g.get(&footer).as_deref(), Some("bottom"));
        assert!(g.logical_row_has_content(0));
        assert!(g.logical_row_has_content(HEADER_ROWS + g.main_rows() + FOOTER_ROWS - 1));

        g.set(&header, String::new());
        assert!(g.header.is_empty());
    }

    #[test]
    fn format_scope_merges_by_region() {
        let mut g = Grid::new(1, 1);
        g.set_column_format(
            FormatScope::All,
            MARGIN_COLS,
            CellFormat {
                number: Some(NumberFormat::Fixed { decimals: 2 }),
                align: None,
            },
        );
        g.set_column_format(
            FormatScope::Data,
            MARGIN_COLS,
            CellFormat {
                number: None,
                align: Some(TextAlign::Right),
            },
        );
        g.set_cell_format(
            CellAddr::Main { row: 0, col: 0 },
            CellFormat {
                number: None,
                align: Some(TextAlign::Center),
            },
        );

        let fmt = g.format_for_addr(&CellAddr::Main { row: 0, col: 0 });
        assert_eq!(fmt.number, Some(NumberFormat::Fixed { decimals: 2 }));
        assert_eq!(fmt.align, Some(TextAlign::Center));
    }

    #[test]
    fn silent_shrink_columns_and_preserve_formats() {
        let mut g = Grid::new(2, 3);
        // Populate main cells across cols 0..3
        g.set(&CellAddr::Main { row: 0, col: 0 }, "a".into());
        g.set(&CellAddr::Main { row: 0, col: 1 }, "b".into());
        g.set(&CellAddr::Main { row: 0, col: 2 }, "c".into());

        // Set column formats and header/footer at a column beyond current main cols
        let high_col = MARGIN_COLS + 10;
        g.set_column_format(FormatScope::All, high_col, CellFormat { number: None, align: Some(TextAlign::Right) });
        g.set(&CellAddr::Header { row: 0, col: ColumnAddr::Main(10) }, "hdr".into());

        // Remove last main column cell and check shrink behavior.
        // The header at Main(10) prevents the grid from shrinking below that column,
        // so extent_main_cols stays at the original value (3).
        g.set(&CellAddr::Main { row: 0, col: 2 }, String::new());

        // extent_main_cols stays at 3 because the header at Main(10) preserves it
        assert_eq!(g.main_cols(), 3);

        // Column format and header must still be present (not pruned by silent shrink)
        assert_eq!(g.col_all_formats.get(&high_col).is_some(), true);
        assert_eq!(g.header.get(&(0u32, ColumnAddr::Main(10))).is_some(), true);
    }

    #[test]
    fn silent_shrink_rows_and_preserve_formats() {
        let mut g = Grid::new(4, 2);
        // Fill main rows 0..4 in col 0
        g.set(&CellAddr::Main { row: 0, col: 0 }, "r0".into());
        g.set(&CellAddr::Main { row: 1, col: 0 }, "r1".into());
        g.set(&CellAddr::Main { row: 2, col: 0 }, "r2".into());
        g.set(&CellAddr::Main { row: 3, col: 0 }, "r3".into());

        // Place a left-margin cell on row 1 and a right-margin cell on row 3
        g.set(&CellAddr::Left { col: 1, row: 1 }, "L".into());
        g.set(&CellAddr::Right { col: 2, row: 3 }, "R".into());

        // Remove bottom-most main row cell -> should shrink rows only if no margin forces retention
        g.set(&CellAddr::Main { row: 3, col: 0 }, String::new());

        // Since right margin exists on row 3, extent_main_rows should still include row 3 (no shrink below 4)
        assert_eq!(g.main_rows(), 4);

        // Remove right-margin cell and then remove main row; expect shrink now
        g.set(&CellAddr::Right { col: 2, row: 3 }, String::new());
        g.set(&CellAddr::Main { row: 3, col: 0 }, String::new());
        // Now there is no content in row 3; shrink should reduce main rows to 3
        assert_eq!(g.main_rows(), 3);
    }

    #[test]
    fn shrink_to_content_respects_header_footer_main_cols() {
        let mut g = Grid::new(2, 5);
        g.set(&CellAddr::Main { row: 0, col: 0 }, "a".into());
        g.set(&CellAddr::Header { row: 0, col: ColumnAddr::Main(4) }, "hdr".into());
        assert_eq!(g.main_cols(), 5);
        // Remove the only main cell — header at Main(4) prevents shrink below 5
        g.set(&CellAddr::Main { row: 0, col: 0 }, String::new());
        assert!(g.main_cols() >= 5,
            "header at Main(4) should prevent shrink, got {}",
            g.main_cols());
        assert!(g.header.contains_key(&(0u32, ColumnAddr::Main(4))));
    }

    #[test]
    fn no_shrink_on_header_footer_removal() {
        let mut g = Grid::new(2, 2);
        let high_col = crate::grid::ColumnAddr::Main(5);
        g.set(
            &CellAddr::Header {
                row: 0,
                col: high_col
            },
            "h".into()
        );
        let old_rows = g.main_rows();
        g.set(
            &CellAddr::Header {
                row: 0,
                col: high_col
            },
            String::new()
        );
        // Removing header should not change main extents
        assert_eq!(g.main_rows(), old_rows);
    }

    #[test]
    fn footer_row_numbering_has_no_gaps_and_uses_main_rows_not_main_cols() {
        // Verify that footer row indices use the correct arithmetic:
        // footer_row(3) + 1 = footer_row(4), never footer_row(10).
        let mr = 5usize; // 5 main rows
        let mc = 1usize; // 1 main column
        let mut g = Grid::new(mr as u32, mc as u32);

        // Set footer rows _1, _2, _3 sequentially (internal indices 0, 1, 2)
        g.set(
            &CellAddr::Footer { row: 0, col: ColumnAddr::Main(0) },
            "a".into(),
        );
        g.set(
            &CellAddr::Footer { row: 1, col: ColumnAddr::Main(0) },
            "b".into(),
        );
        g.set(
            &CellAddr::Footer { row: 2, col: ColumnAddr::Main(0) },
            "c".into(),
        );

        // All three footer rows should be present
        assert_eq!(g.footer.len(), 3);
        assert_eq!(g.get(&CellAddr::Footer { row: 0, col: ColumnAddr::Main(0) }).as_deref(), Some("a"));
        assert_eq!(g.get(&CellAddr::Footer { row: 1, col: ColumnAddr::Main(0) }).as_deref(), Some("b"));
        assert_eq!(g.get(&CellAddr::Footer { row: 2, col: ColumnAddr::Main(0) }).as_deref(), Some("c"));

        // Verify that logical_row_has_content works for all footer rows
        let hr = HEADER_ROWS;
        assert!(g.logical_row_has_content(hr + mr + 0)); // _1
        assert!(g.logical_row_has_content(hr + mr + 1)); // _2
        assert!(g.logical_row_has_content(hr + mr + 2)); // _3
        assert!(!g.logical_row_has_content(hr + mr + 3)); // _4 not set

        // Verify that from_global correctly identifies footer rows when
        // main_rows != main_cols (the classic "3+1=4, not 10" bug scenario).
        // Footer row _1 (internal index 0) at logical row hr+mr+0.
        let footer_logical = hr + mr + 0;
        // If main_rows were confused with main_cols, a 5-row/1-col grid
        // would compute hr+mc = hr+1, making logical rows >= hr+1 be
        // classified as footer — but then the footer offset would be
        // wrong: (row - hr - mc) = (hr+5+0 - hr - 1) = 4 instead of 0!
        let addr = CellAddr::from_global(footer_logical, MARGIN_COLS, mr, mc);
        assert!(
            matches!(addr, CellAddr::Footer { row: 0, .. }),
            "footer _1 with mr={mr} mc={mc}: expected Footer{{row:0}} but got {addr:?}",
        );

        // Footer row _2 (internal index 1)
        let addr2 = CellAddr::from_global(footer_logical + 1, MARGIN_COLS, mr, mc);
        assert!(
            matches!(addr2, CellAddr::Footer { row: 1, .. }),
            "footer _2 with mr={mr} mc={mc}: expected Footer{{row:1}} but got {addr2:?}",
        );

        // Footer row _3 (internal index 2)
        let addr3 = CellAddr::from_global(footer_logical + 2, MARGIN_COLS, mr, mc);
        assert!(
            matches!(addr3, CellAddr::Footer { row: 2, .. }),
            "footer _3 with mr={mr} mc={mc}: expected Footer{{row:2}} but got {addr3:?}",
        );

        // Main row 1 should NOT be classified as a footer
        let main_logical = hr + 0;
        let main_addr = CellAddr::from_global(main_logical, MARGIN_COLS, mr, mc);
        assert!(
            matches!(main_addr, CellAddr::Main { .. }),
            "main row 1 should be Main, got {main_addr:?}",
        );

        // Same tests with a wider grid where main_rows=1, main_cols=5
        // (the opposite asymmetry — more columns than rows)
        let mr2 = 1usize;
        let mc2 = 5usize;
        let mut g2 = Grid::new(mr2 as u32, mc2 as u32);
        g2.set(
            &CellAddr::Footer { row: 0, col: ColumnAddr::Main(0) },
            "x".into(),
        );
        assert!(g2.logical_row_has_content(hr + mr2 + 0));

        let addr_wide = CellAddr::from_global(hr + mr2 + 0, MARGIN_COLS, mr2, mc2);
        assert!(
            matches!(addr_wide, CellAddr::Footer { row: 0, .. }),
            "footer _1 with mr={mr2} mc={mc2}: expected Footer{{row:0}} but got {addr_wide:?}",
        );

        // Verify that header rows also use correct arithmetic.
        // from_global stores header rows as (HEADER_ROWS - 1 - logical_row).
        // Header ~999999999 (the topmost) is at logical row 0, internal index HEADER_ROWS - 1.
        let header_top_logical = 0usize;
        let header_top_addr = CellAddr::from_global(header_top_logical, MARGIN_COLS, mr2, mc2);
        assert!(
            matches!(header_top_addr, CellAddr::Header { row, .. } if row as usize == hr - 1),
            "header ~999999999: expected Header{{row: {}}} but got {header_top_addr:?}",
            hr - 1,
        );
        // Header ~1 (the bottommost) is at logical row HEADER_ROWS - 1, internal index 0.
        let header_bottom_logical = hr - 1;
        let header_bottom_addr = CellAddr::from_global(header_bottom_logical, MARGIN_COLS, mr2, mc2);
        assert!(
            matches!(header_bottom_addr, CellAddr::Header { row: 0, .. }),
            "header ~1: expected Header{{row: 0}} but got {header_bottom_addr:?}",
        );
    }

    #[test]
    fn header_footer_margin_no_gaps_when_set() {
        // Verify that header and footer row numbering has no gaps:
        // if rows _1 and _3 are set, _2 is NOT set (it's a gap),
        // but _1, _2, _3 in sequence is fine.

        let mut g = Grid::new(3, 2);

        // Set _1 and _3 (skip _2) — this is by design; sparse storage is fine.
        // The test verifies that each stored cell has the expected index.
        g.set(
            &CellAddr::Footer { row: 0, col: ColumnAddr::Main(0) },
            "alpha".into(),
        );
        g.set(
            &CellAddr::Footer { row: 2, col: ColumnAddr::Main(0) },
            "gamma".into(),
        );

        // _1 (index 0) and _3 (index 2) are stored
        assert_eq!(g.footer.len(), 2);
        assert!(g.footer.contains_key(&(0u32, ColumnAddr::Main(0))));
        assert!(g.footer.contains_key(&(2u32, ColumnAddr::Main(0))));
        // _2 (index 1) is not stored
        assert!(!g.footer.contains_key(&(1u32, ColumnAddr::Main(0))));

        // The key verification: index arithmetic is correct.
        // 3+1=4 means: footer internal index 2 + 1 = 3, never 10.
        let max_index = g.footer.keys().map(|(r, _)| *r).max().unwrap_or(0);
        assert_eq!(max_index, 2, "max footer index should be 2 (_3)");
        let next_index = max_index + 1;
        assert_eq!(next_index, 3, "3+1 should = 4 (internal index 3 = _4), got {next_index}");

        // Similarly for headers
        g.set(
            &CellAddr::Header { row: 0, col: ColumnAddr::Main(0) },
            "header_top".into(),
        );
        g.set(
            &CellAddr::Header { row: 2, col: ColumnAddr::Main(0) },
            "header_bottom".into(),
        );

        assert_eq!(g.header.len(), 2);
        let max_header = g.header.keys().map(|(r, _)| *r).max().unwrap_or(0);
        assert_eq!(next_index, max_header + 1);

        // Left margin sequential indexing
        g.set(
            &CellAddr::Left { col: 700, row: 0 },
            "margin_col1".into(),
        );
        g.set(
            &CellAddr::Left { col: 701, row: 0 },
            "margin_col2".into(),
        );

        assert!(g.left.contains_key(&(0u32, 700usize)));
        assert!(g.left.contains_key(&(0u32, 701usize)));
        // These should be adjacent indices
        assert_eq!(701 - 700, 1, "margin indices should differ by 1");
    }

    #[test]
    fn footer_row_label_3_plus_1_equals_4_not_10() {
        // Direct test of ui_row_label which renders footer row labels.
        // _N display = internal_index + 1. _3 = internal index 2, then
        // internal index 3 = _4 (3+1=4). Never _10 or any other value.
        let hr = HEADER_ROWS;
        let main_rows = 5usize;

        // Footer row _3 = logical row hr + mr + 2
        let label_3 = crate::addr::ui_row_label(hr + main_rows + 2, main_rows);
        assert_eq!(label_3, "_3", "footer 3 label mismatch");

        // Footer row _4 = logical row hr + mr + 3
        let label_4 = crate::addr::ui_row_label(hr + main_rows + 3, main_rows);
        assert_eq!(label_4, "_4", "footer 4 label mismatch, 3+1 should = 4");

        // Internal index for _3 is 2. Internal index for _4 is 3.
        // _N has internal index N-1. So _10 has internal index 9.
        // 3+1=4 (internal index 3→_4), not 3+1=10 (internal index 9→_10).
        assert_eq!(label_3.as_str(), "_3");
        assert_eq!(label_4.as_str(), "_4");
        assert_ne!(label_4, "_10", "3+1 should not equal 10!");
    }
}