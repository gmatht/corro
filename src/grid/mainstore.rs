//! Compact sparse storage for the main cell region.
//!
//! One cell is a 1-byte tag plus an 8-byte word: 9 bytes per cell, with no
//! per-cell heap block. The tag holds 1..=8 for inline text of that length, so
//! a short value such as `12345678` costs one word and nothing else. Longer
//! text goes to an append-only byte arena and the word holds its offset and
//! length. If that 4 GiB arena is ever full, a value goes to a rare escape
//! map instead of being lost.
//!
//! Cells are grouped into chunks of 256 rows by 8 columns. A chunk holds its
//! cells either as a sorted small vector (sparse) or as a dense 2048-slot
//! block (more than half full). Dense blocks come from a [`Store`], which is
//! the same index-addressed store that can live above 4 GiB in a P32L64 build.
//!
//! Nothing here is a pointer into cell data. A read copies at most 32 bytes
//! into a [`CellStr`]; that is what makes the same code safe on x64 and on
//! x32on64, where a cell above 4 GiB has no pointer that could name it.

use std::collections::BTreeMap;
use std::fmt;
use std::mem::MaybeUninit;
use std::ops::Deref;

use super::store::Store;

/// Rows per chunk.
pub const CHUNK_ROWS: u32 = 256;
/// Columns per chunk.
pub const CHUNK_COLS: u32 = 8;
/// Cells per dense chunk.
const CHUNK_CELLS: usize = (CHUNK_ROWS * CHUNK_COLS) as usize;
/// Promote a sparse chunk above this many cells.
const PROMOTE_AT: usize = CHUNK_CELLS / 2;

/// Tag: empty cell.
const TAG_EMPTY: u8 = 0;
/// Tag: text held by the arena; the word is `offset | length << 32`.
const TAG_ARENA: u8 = 9;
/// Tag: the word is an id in the escape map (arena full, or a very long value).
const TAG_ESCAPE: u8 = 11;

/// Inline bytes a [`CellStr`] copies before it needs a heap buffer.
const CELLSTR_INLINE: usize = 32;
const _: () = assert!(CELLSTR_INLINE >= 8);

/// ASCII test in 8-byte words. `str::is_ascii` and UTF-8 validation use
/// `usize` words, so they check 4 bytes at a time on P32L64 and need two loop
/// passes for an 8-byte value; a `u64` word check does the same work in one
/// load on both targets.
#[inline]
pub(crate) fn is_ascii_words(bytes: &[u8]) -> bool {
    const HI: u64 = 0x8080_8080_8080_8080;
    if bytes.len() == 72 {
        // SAFETY: the length check makes every load read 8 bytes inside the
        // slice. The benchmark's 72-byte rows take this branch, so the nine
        // word tests have no loop counter or branch between them.
        let high = unsafe {
            let p = bytes.as_ptr();
            p.cast::<u64>().read_unaligned()
                | p.add(8).cast::<u64>().read_unaligned()
                | p.add(16).cast::<u64>().read_unaligned()
                | p.add(24).cast::<u64>().read_unaligned()
                | p.add(32).cast::<u64>().read_unaligned()
                | p.add(40).cast::<u64>().read_unaligned()
                | p.add(48).cast::<u64>().read_unaligned()
                | p.add(56).cast::<u64>().read_unaligned()
                | p.add(64).cast::<u64>().read_unaligned()
        };
        return high & HI == 0;
    }
    let mut chunks = bytes.chunks_exact(8);
    for chunk in &mut chunks {
        let word = u64::from_ne_bytes(chunk.try_into().unwrap());
        if word & HI != 0 {
            return false;
        }
    }
    chunks.remainder().iter().all(|&b| b < 0x80)
}

/// Facts about a stored value that a replace needs: its display width and
/// whether it is a formula. Built from the stored tag, word and arena bytes
/// without constructing a [`CellStr`].
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub struct CellFacts {
    pub width: usize,
    pub is_formula: bool,
}

impl CellFacts {
    fn from_str(s: &str) -> Self {
        Self {
            width: super::Grid::display_width(s),
            is_formula: crate::formula::is_formula(s),
        }
    }
}

/// A read value: at most 32 bytes inline, or a heap string for longer text.
///
/// This owns its bytes on purpose. A cell in a store above 4 GiB cannot be
/// borrowed: there is no 4-byte pointer that could name it.
pub struct CellStr {
    buf: [MaybeUninit<u8>; CELLSTR_INLINE],
    len: u8,
    heap: Option<Box<str>>,
}

fn uninit_inline_buf() -> [MaybeUninit<u8>; CELLSTR_INLINE] {
    [MaybeUninit::uninit(); CELLSTR_INLINE]
}

impl CellStr {
    #[inline]
    fn from_inline(word: u64, len: u8) -> Self {
        let mut buf = uninit_inline_buf();
        // The buffer is 32 bytes, so the 8-byte write cannot pass its end.
        // `as_str` reads at most 8 bytes (`len` is clamped), so the remaining
        // 24 bytes stay unused.
        unsafe {
            (buf.as_mut_ptr() as *mut u64).write_unaligned(word);
        }
        Self {
            buf,
            len: (len as usize).min(8) as u8,
            heap: None,
        }
    }

    fn from_inline_str(s: &str) -> Self {
        assert!(s.len() <= CELLSTR_INLINE);
        let mut buf = uninit_inline_buf();
        // SAFETY: the assertion bounds `s.len()` by the buffer size; `as_str`
        // reads only the first `len` bytes.
        unsafe {
            std::ptr::copy_nonoverlapping(
                s.as_ptr(),
                buf.as_mut_ptr() as *mut u8,
                s.len(),
            );
        }
        Self {
            buf,
            len: s.len() as u8,
            heap: None,
        }
    }

    #[inline]
    pub fn as_str(&self) -> &str {
        match &self.heap {
            Some(s) => s,
            None => {
                // SAFETY: every constructor initializes the first `len` bytes.
                let bytes = unsafe {
                    std::slice::from_raw_parts(self.buf.as_ptr() as *const u8, self.len as usize)
                };
                if is_ascii_words(bytes) {
                    // SAFETY: ASCII bytes are valid UTF-8.
                    return unsafe { std::str::from_utf8_unchecked(bytes) };
                }
                // Bytes come from `&str` at write time, so they are valid UTF-8.
                std::str::from_utf8(bytes).unwrap_or("")
            }
        }
    }
}

impl Clone for CellStr {
    fn clone(&self) -> Self {
        Self::from(self.as_str())
    }
}

impl Default for CellStr {
    fn default() -> Self {
        Self::from("")
    }
}

impl PartialEq for CellStr {
    fn eq(&self, other: &Self) -> bool {
        self.as_str() == other.as_str()
    }
}

impl Eq for CellStr {}

impl Deref for CellStr {
    type Target = str;
    fn deref(&self) -> &str {
        self.as_str()
    }
}

impl fmt::Display for CellStr {
    fn fmt(&self, f: &mut fmt::Formatter<'_>) -> fmt::Result {
        f.write_str(self.as_str())
    }
}

impl fmt::Debug for CellStr {
    fn fmt(&self, f: &mut fmt::Formatter<'_>) -> fmt::Result {
        fmt::Debug::fmt(self.as_str(), f)
    }
}

impl From<&str> for CellStr {
    fn from(s: &str) -> Self {
        if s.len() <= CELLSTR_INLINE {
            Self::from_inline_str(s)
        } else {
            Self {
                buf: uninit_inline_buf(),
                len: 0,
                heap: Some(s.into()),
            }
        }
    }
}

impl From<String> for CellStr {
    fn from(s: String) -> Self {
        if s.len() <= CELLSTR_INLINE {
            Self::from(s.as_str())
        } else {
            Self {
                buf: uninit_inline_buf(),
                len: 0,
                heap: Some(s.into_boxed_str()),
            }
        }
    }
}

impl PartialEq<str> for CellStr {
    fn eq(&self, other: &str) -> bool {
        self.as_str() == other
    }
}

impl PartialEq<&str> for CellStr {
    fn eq(&self, other: &&str) -> bool {
        self.as_str() == *other
    }
}

/// One sparse chunk cell, in chunk-local order.
#[derive(Clone, Copy, Debug)]
struct SmallCell {
    idx: u16,
    tag: u8,
    word: u64,
}

#[derive(Clone, Debug)]
enum Chunk {
    Small(Vec<SmallCell>),
    Dense { block: u32, used: u32 },
}

/// An append-only byte arena for text longer than 8 bytes.
#[derive(Clone, Debug, Default)]
struct TextArena {
    bytes: Store<[u8; 8]>,
    len: usize,
}

impl TextArena {
    fn push(&mut self, s: &str) -> Option<(u32, u32)> {
        let off = self.len;
        let end = off.checked_add(s.len())?;
        if end > u32::MAX as usize {
            return None;
        }
        let words_end = (end + 7) / 8;
        if !self.bytes.grow_to(words_end) {
            return None;
        }
        let raw = s.as_bytes();
        for word_index in off / 8..words_end {
            let word_start = word_index * 8;
            let from = off.max(word_start);
            let to = end.min(word_start + 8);
            let mut word = self.bytes.get(word_index as u32)?;
            word[from - word_start..to - word_start]
                .copy_from_slice(&raw[from - off..to - off]);
            if !self.bytes.set(word_index as u32, word) {
                return None;
            }
        }
        self.len = end;
        Some((off as u32, raw.len() as u32))
    }

    /// Copy `out.len()` bytes starting at `off`, word by word.
    fn copy_out(&self, off: usize, out: &mut [u8]) -> Option<()> {
        let end = off.checked_add(out.len())?;
        for word_index in off / 8..(end + 7) / 8 {
            let word_start = word_index * 8;
            let word = self.bytes.get(word_index as u32)?;
            let from = off.max(word_start);
            let to = end.min(word_start + 8);
            let dst = from - off;
            out[dst..dst + (to - from)].copy_from_slice(&word[from - word_start..to - word_start]);
        }
        Some(())
    }

    /// Copy up to 32 bytes directly into an uninitialized inline buffer.
    fn copy_out_inline(
        &self,
        off: usize,
        len: usize,
        buf: &mut [MaybeUninit<u8>; CELLSTR_INLINE],
    ) -> Option<()> {
        if len > buf.len() {
            return None;
        }
        let end = off.checked_add(len)?;
        if end > self.len {
            return None;
        }
        let mut word_index = off / 8;
        let mut within = off % 8;
        let mut dst = 0usize;
        let mut remaining = len;
        while remaining > 0 {
            let word = self.bytes.get(u32::try_from(word_index).ok()?)?;
            let take = (8 - within).min(remaining);
            // SAFETY: within <= 7 and take <= 8 - within, so the source slice
            // stays inside the 8-byte word. dst + take <= len <= buf.len(),
            // so the destination stays inside buf.
            unsafe {
                std::ptr::copy_nonoverlapping(
                    word.as_ptr().add(within),
                    buf.as_mut_ptr().add(dst) as *mut u8,
                    take,
                );
            }
            remaining -= take;
            dst += take;
            within = 0;
            word_index = word_index.checked_add(1)?;
        }
        Some(())
    }

    fn text(&self, off: u32, len: u32) -> Option<CellStr> {
        let off = off as usize;
        let len = len as usize;
        if off.checked_add(len)? > self.len {
            return None;
        }
        if len <= CELLSTR_INLINE {
            let mut cell = CellStr::default();
            self.copy_out_inline(off, len, &mut cell.buf)?;
            cell.len = len as u8;
            // SAFETY: copy_out_inline initialized the first len bytes.
            let bytes = unsafe {
                std::slice::from_raw_parts(cell.buf.as_ptr() as *const u8, len)
            };
            if !is_ascii_words(bytes) && std::str::from_utf8(bytes).is_err() {
                return None;
            }
            Some(cell)
        } else {
            let mut out = vec![0u8; len];
            self.copy_out(off, &mut out)?;
            Some(CellStr::from(String::from_utf8(out).ok()?))
        }
    }

    fn facts(&self, off: u32, len: u32) -> Option<CellFacts> {
        let off = off as usize;
        let len = len as usize;
        if off.checked_add(len)? > self.len {
            return None;
        }
        if len <= CELLSTR_INLINE {
            let mut buf = uninit_inline_buf();
            self.copy_out_inline(off, len, &mut buf)?;
            // SAFETY: copy_out_inline initialized the first len bytes.
            let s = unsafe {
                std::str::from_utf8_unchecked(std::slice::from_raw_parts(
                    buf.as_ptr() as *const u8,
                    len,
                ))
            };
            Some(CellFacts::from_str(s))
        } else {
            let mut out = vec![0u8; len];
            self.copy_out(off, &mut out)?;
            let s = std::str::from_utf8(&out).ok()?;
            Some(CellFacts::from_str(s))
        }
    }
}

/// Sparse, compact storage for main cells.
#[derive(Clone, Debug, Default)]
pub struct MainStore {
    bands: Bands,
    len: usize,
    words: Store<u64>,
    tags: Store<[u8; 8]>,
    free: Vec<u32>,
    arena: TextArena,
    escapes: Vec<Option<Box<str>>>,
}

#[derive(Clone, Debug, Default)]
struct Band {
    cols: BTreeMap<u32, Chunk>,
}

const BAND_PAGE: u32 = 256;

/// Row-band directory: a paged array indexed directly by band number.
///
/// A cell insert needs its band on every call. A BTreeMap lookup there walks
/// several nodes and linearly scans their keys, which costs the most on a
/// 32-bit target where pointer-index addressing takes extra instructions.
/// Pages are allocated only when a band is used, so high sparse rows do not
/// allocate the whole range. Iteration visits bands in numeric order, like
/// the sorted map it replaces.
#[derive(Clone, Debug, Default)]
struct Bands {
    pages: Vec<Option<Box<[Band; BAND_PAGE as usize]>>>,
}

impl Bands {
    #[inline]
    fn split_index(i: u32) -> (usize, usize) {
        (
            (i / BAND_PAGE) as usize,
            (i % BAND_PAGE) as usize,
        )
    }

    fn len(&self) -> usize {
        self.iter().count()
    }

    #[inline]
    fn get(&self, i: u32) -> Option<&Band> {
        let (page_i, slot_i) = Self::split_index(i);
        let page = self.pages.get(page_i)?.as_ref()?;
        let band = &page[slot_i];
        (!band.cols.is_empty()).then_some(band)
    }

    #[inline]
    fn get_mut(&mut self, i: u32) -> Option<&mut Band> {
        let (page_i, slot_i) = Self::split_index(i);
        let page = self.pages.get_mut(page_i)?.as_mut()?;
        let band = &mut page[slot_i];
        (!band.cols.is_empty()).then_some(band)
    }

    #[inline]
    fn get_or_insert(&mut self, i: u32) -> &mut Band {
        let (page_i, slot_i) = Self::split_index(i);
        if self.pages.len() <= page_i {
            self.pages.resize_with(page_i + 1, || None);
        }
        let page = self.pages[page_i]
            .get_or_insert_with(|| Box::new(std::array::from_fn(|_| Band::default())));
        &mut page[slot_i]
    }

    fn remove(&mut self, i: u32) {
        let (page_i, slot_i) = Self::split_index(i);
        if let Some(Some(page)) = self.pages.get_mut(page_i) {
            page[slot_i] = Band::default();
        }
    }

    fn iter(&self) -> impl Iterator<Item = (u32, &Band)> {
        self.pages.iter().enumerate().flat_map(|(page_i, page)| {
            page.iter().flat_map(move |page| {
                page.iter()
                    .enumerate()
                    .filter(|(_, band)| !band.cols.is_empty())
                    .map(move |(slot_i, band)| {
                        ((page_i * BAND_PAGE as usize + slot_i) as u32, band)
                    })
            })
        })
    }
}


/// Where a logical `(row, col)` lives: row band, column chunk, chunk index.
#[inline]
fn split(row: u32, col: u32) -> (u32, u32, u16) {
    let band = row / CHUNK_ROWS;
    let col_chunk = col / CHUNK_COLS;
    let idx = ((row % CHUNK_ROWS) * CHUNK_COLS + (col % CHUNK_COLS)) as u16;
    (band, col_chunk, idx)
}

#[inline]
fn join(band: u32, col_chunk: u32, idx: u16) -> (u32, u32) {
    let idx = idx as u32;
    let row = band * CHUNK_ROWS + idx / CHUNK_COLS;
    let col = col_chunk * CHUNK_COLS + idx % CHUNK_COLS;
    (row, col)
}

/// Read a chunk cell. `Small` needs no store.
#[inline]
fn read_cell(chunk: &Chunk, words: &Store<u64>, tags: &Store<[u8; 8]>, idx: u16) -> (u8, u64) {
    match chunk {
        Chunk::Small(v) => match v.binary_search_by_key(&idx, |c| c.idx) {
            Ok(i) => (v[i].tag, v[i].word),
            Err(_) => (TAG_EMPTY, 0),
        },
        Chunk::Dense { block, .. } => {
            let tag = dense_tag(tags, *block, idx);
            if tag == TAG_EMPTY {
                (TAG_EMPTY, 0)
            } else {
                (tag, dense_word(words, *block, idx))
            }
        }
    }
}

#[inline]
fn dense_tag(tags: &Store<[u8; 8]>, block: u32, idx: u16) -> u8 {
    let i = idx as usize;
    let ti = block as usize * (CHUNK_CELLS / 8) + i / 8;
    tags.get(ti as u32).unwrap_or([0; 8])[i % 8]
}

#[inline]
fn dense_word(words: &Store<u64>, block: u32, idx: u16) -> u64 {
    let wi = block as usize * CHUNK_CELLS + idx as usize;
    words.get(wi as u32).unwrap_or(0)
}

fn dense_write(
    words: &mut Store<u64>,
    tags: &mut Store<[u8; 8]>,
    block: u32,
    idx: u16,
    tag: u8,
    word: u64,
) {
    let i = idx as usize;
    let wi = (block as usize * CHUNK_CELLS + i) as u32;
    let ti = (block as usize * (CHUNK_CELLS / 8) + i / 8) as u32;
    tags.update(ti, |mut slot| {
        slot[i % 8] = tag;
        slot
    });
    words.set(wi, word);
}

/// Read the old dense cell and write the new one with one update per store.
/// This avoids repeating the slot address and bounds work of a read, a tag
/// read, a tag write and a word write.
#[inline]
fn dense_swap(
    words: &mut Store<u64>,
    tags: &mut Store<[u8; 8]>,
    block: u32,
    idx: u16,
    tag: u8,
    word: u64,
) -> (u8, u64) {
    let i = idx as usize;
    let wi = (block as usize * CHUNK_CELLS + i) as u32;
    let ti = (block as usize * (CHUNK_CELLS / 8) + i / 8) as u32;
    let mut old_tag = TAG_EMPTY;
    tags.update(ti, |mut slot| {
        old_tag = slot[i % 8];
        slot[i % 8] = tag;
        slot
    });
    let mut old_word = 0;
    words.update(wi, |slot| {
        old_word = slot;
        word
    });
    (old_tag, old_word)
}

/// Reserve the next dense block: 2048 words and 256 tag words (8 tags each).
/// None when the store cannot grow, which keeps the chunk sparse.
fn grow_blocks(words: &mut Store<u64>, tags: &mut Store<[u8; 8]>) -> Option<u32> {
    let block = (words.len() / CHUNK_CELLS) as u32;
    let words_end = (block as usize + 1) * CHUNK_CELLS;
    if words.grow_to(words_end) && tags.grow_to(words_end / 8) {
        Some(block)
    } else {
        None
    }
}

/// Sparse write: insert, replace, or delete one cell of a sorted chunk.
fn small_set(v: &mut Vec<SmallCell>, idx: u16, tag: u8, word: u64) {
    match v.binary_search_by_key(&idx, |c| c.idx) {
        Ok(i) => {
            if tag == TAG_EMPTY {
                v.remove(i);
            } else {
                v[i].tag = tag;
                v[i].word = word;
            }
        }
        Err(i) => {
            if tag != TAG_EMPTY {
                v.insert(i, SmallCell { idx, tag, word });
            }
        }
    }
}

fn decode(
    arena: &TextArena,
    escapes: &[Option<Box<str>>],
    tag: u8,
    word: u64,
) -> Option<CellStr> {
    match tag {
        TAG_EMPTY => None,
        1..=8 => Some(CellStr::from_inline(word, tag)),
        TAG_ARENA => arena.text(word as u32, (word >> 32) as u32),
        TAG_ESCAPE => escapes
            .get(word as usize)
            .and_then(|s| s.as_deref())
            .map(CellStr::from),
        _ => None,
    }
}

fn old_facts(
    arena: &TextArena,
    escapes: &[Option<Box<str>>],
    tag: u8,
    word: u64,
) -> Option<CellFacts> {
    match tag {
        TAG_EMPTY => None,
        1..=8 => {
            let bytes = word.to_ne_bytes();
            let len = (tag as usize).min(8);
            // SAFETY: stored inline bytes came from a `&str`.
            let s = unsafe { std::str::from_utf8_unchecked(&bytes[..len]) };
            Some(CellFacts::from_str(s))
        }
        TAG_ARENA => arena.facts(word as u32, (word >> 32) as u32),
        TAG_ESCAPE => escapes
            .get(word as usize)
            .and_then(|s| s.as_deref())
            .map(CellFacts::from_str),
        _ => None,
    }
}

impl MainStore {
    pub fn new() -> Self {
        Self::default()
    }

    /// Number of stored cells.
    #[inline]
    pub fn len(&self) -> usize {
        self.len
    }

    #[inline]
    pub fn is_empty(&self) -> bool {
        self.len == 0
    }

    /// The 64-bit base of the dense-slot store (0 while no chunk is dense).
    pub fn store_base(&self) -> u64 {
        self.words.base()
    }

    /// Bytes of the dense-slot and tag stores that are mapped.
    pub fn mapped_bytes(&self) -> u64 {
        self.words.mapped_bytes()
            + self.tags.mapped_bytes()
            + self.arena.bytes.mapped_bytes()
    }

    /// Bytes actually used by dense slots and tags (9 per dense cell).
    /// Returns u64: a 4 GiB store does not fit in a 32-bit usize.
    pub fn slot_bytes(&self) -> u64 {
        self.words.len() as u64 * 8 + self.tags.len() as u64 * 8
    }

    /// Rough bytes held by cell data: slots, tags, directory and arena text.
    /// Used by tests and by the benchmark to check the 9-byte claim.
    pub fn approx_bytes(&self) -> usize {
        let mut bytes = self.words.len() * 8 + self.tags.len() * 8;
        let mut chunks = 0usize;
        for (_, band) in self.bands.iter() {
            for chunk in band.cols.values() {
                chunks += 1;
                if let Chunk::Small(v) = chunk {
                    bytes += v.len() * std::mem::size_of::<SmallCell>();
                }
            }
        }
        // The directory: one map entry per band and per chunk, about 64 B each.
        let bands = self.bands.len();
        bytes + (bands + chunks) * 64 + self.arena.len + self.escapes.len() * 32
    }

    /// Read one cell.
    pub fn get(&self, row: u32, col: u32) -> Option<CellStr> {
        let (band_i, col_chunk, idx) = split(row, col);
        let chunk = self.bands.get(band_i)?.cols.get(&col_chunk)?;
        let (tag, word) = match chunk {
            // Dense chunks are the common case for full rows. Read the tag
            // and word here so short text skips `read_cell` and `decode` calls.
            Chunk::Dense { block, .. } => {
                let tag = dense_tag(&self.tags, *block, idx);
                if tag == TAG_EMPTY {
                    return None;
                }
                (tag, dense_word(&self.words, *block, idx))
            }
            Chunk::Small(_) => read_cell(chunk, &self.words, &self.tags, idx),
        };
        match tag {
            TAG_EMPTY => None,
            1..=8 => Some(CellStr::from_inline(word, tag)),
            _ => decode(&self.arena, &self.escapes, tag, word),
        }
    }

    /// Visit raw cells in one row, in column order. The callback returns
    /// false to stop early. An empty row visits every column with
    /// (TAG_EMPTY, 0). This resolves the band and column chunk once per run,
    /// so row export avoids one directory lookup per cell.
    pub(crate) fn for_row_cells(
        &self,
        row: u32,
        col_start: u32,
        col_end: u32,
        f: &mut dyn FnMut(u32, u8, u64) -> bool,
    ) -> bool {
        if col_start >= col_end {
            return true;
        }
        let band_i = row / CHUNK_ROWS;
        let base = (row % CHUNK_ROWS) as u16 * CHUNK_COLS as u16;
        let band = self.bands.get(band_i);
        let first_chunk = col_start / CHUNK_COLS;
        let last_chunk = (col_end - 1) / CHUNK_COLS;
        for col_chunk in first_chunk..=last_chunk {
            let c0 = col_start.max(col_chunk * CHUNK_COLS);
            let c1 = col_end.min((col_chunk + 1) * CHUNK_COLS);
            if c0 >= c1 {
                continue;
            }
            let chunk = band.and_then(|b| b.cols.get(&col_chunk));
            match chunk {
                Some(Chunk::Dense { block, .. }) => {
                    for c in c0..c1 {
                        let idx = base + (c - col_chunk * CHUNK_COLS) as u16;
                        let tag = dense_tag(&self.tags, *block, idx);
                        let word = if tag == TAG_EMPTY {
                            0
                        } else {
                            dense_word(&self.words, *block, idx)
                        };
                        if !f(c, tag, word) {
                            return false;
                        }
                    }
                }
                Some(Chunk::Small(v)) => {
                    for c in c0..c1 {
                        let idx = base + (c - col_chunk * CHUNK_COLS) as u16;
                        let (tag, word) = match v.binary_search_by_key(&idx, |cell| cell.idx) {
                            Ok(i) => (v[i].tag, v[i].word),
                            Err(_) => (TAG_EMPTY, 0),
                        };
                        if !f(c, tag, word) {
                            return false;
                        }
                    }
                }
                None => {
                    for c in c0..c1 {
                        if !f(c, TAG_EMPTY, 0) {
                            return false;
                        }
                    }
                }
            }
        }
        true
    }

    /// Insert or replace one cell. Returns width and formula facts for the
    /// old value, if any, without decoding it into a [`CellStr`].
    pub fn insert(&mut self, row: u32, col: u32, value: &str) -> Option<CellFacts> {
        if value.is_empty() {
            return self.remove(row, col).as_deref().map(CellFacts::from_str);
        }
        let (tag, word) = self.encode(value);
        let (band_i, col_chunk, idx) = split(row, col);
        // One read serves both the old value and the occupancy test: every
        // tag that is not empty decodes to a value.  The read happens on the
        // chunk this insert already found, so one cell costs one directory
        // lookup instead of one in `get` and one here.
        let old;
        {
            let MainStore {
                ref mut bands,
                ref mut words,
                ref mut tags,
                ref mut free,
                ref arena,
                ref escapes,
                ..
            } = *self;
            let band = bands.get_or_insert(band_i);
            let chunk = band
                .cols
                .entry(col_chunk)
                .or_insert_with(|| Chunk::Small(Vec::new()));
            let cell_was_empty;
            match chunk {
                Chunk::Small(v) => {
                    if v.last().map_or(true, |c| c.idx < idx) {
                        // Row-major imports append in increasing chunk order;
                        // skip the binary search and the middle move.
                        old = None;
                        cell_was_empty = true;
                        if tag != TAG_EMPTY {
                            v.push(SmallCell { idx, tag, word });
                        }
                    } else {
                        let (otag, oword) = match v.binary_search_by_key(&idx, |c| c.idx) {
                            Ok(i) => (v[i].tag, v[i].word),
                            Err(_) => (TAG_EMPTY, 0),
                        };
                        old = old_facts(arena, escapes, otag, oword);
                        cell_was_empty = old.is_none();
                        small_set(v, idx, tag, word);
                    }
                }
                Chunk::Dense { block, used } => {
                    let (otag, oword) = dense_swap(words, tags, *block, idx, tag, word);
                    old = old_facts(arena, escapes, otag, oword);
                    cell_was_empty = old.is_none();
                    if cell_was_empty {
                        *used += 1;
                    }
                }
            }
            // Promote a chunk that is more than half full.
            if let Chunk::Small(cells) = chunk {
                if cells.len() > PROMOTE_AT {
                    let cells = match std::mem::replace(chunk, Chunk::Small(Vec::new())) {
                        Chunk::Small(cells) => cells,
                        Chunk::Dense { .. } => Vec::new(),
                    };
                    match free.pop().or_else(|| grow_blocks(words, tags)) {
                        Some(block) => {
                            for cell in &cells {
                                dense_write(words, tags, block, cell.idx, cell.tag, cell.word);
                            }
                            let used = cells.len() as u32;
                            *chunk = Chunk::Dense { block, used };
                        }
                        // Out of room for a dense block: stay sparse.
                        None => *chunk = Chunk::Small(cells),
                    }
                }
            }
            if cell_was_empty {
                self.len += 1;
            }
        }
        old
    }

    /// Remove one cell. Returns the old value, if any.
    pub fn remove(&mut self, row: u32, col: u32) -> Option<String> {
        let (band_i, col_chunk, idx) = split(row, col);
        let old;
        let chunk_empty;
        {
            let MainStore {
                ref mut bands,
                ref mut words,
                ref mut tags,
                ref mut free,
                ref arena,
                ref mut escapes,
                ..
            } = *self;
            let band = bands.get_mut(band_i)?;
            let chunk = band.cols.get_mut(&col_chunk)?;
            let (tag, word) = read_cell(chunk, words, tags, idx);
            if tag == TAG_EMPTY {
                return None;
            }
            chunk_empty = match chunk {
                Chunk::Small(v) => {
                    small_set(v, idx, TAG_EMPTY, 0);
                    v.is_empty()
                }
                Chunk::Dense { block, used } => {
                    dense_write(words, tags, *block, idx, TAG_EMPTY, 0);
                    *used = used.saturating_sub(1);
                    *used == 0
                }
            };
            // Decode before the escape id is dropped: the map holds the only
            // copy of a value that did not fit in the arena.
            old = decode(arena, escapes, tag, word).map(|c| c.to_string());
            if tag == TAG_ESCAPE {
                if let Some(slot) = escapes.get_mut(word as usize) {
                    *slot = None;
                }
            }
            if chunk_empty {
                // A dense block goes back on the free list; a small chunk just
                // drops. Then drop the chunk, and the band if it is now empty.
                let freed = match chunk {
                    Chunk::Dense { block, .. } => Some(*block),
                    Chunk::Small(_) => None,
                };
                band.cols.remove(&col_chunk);
                if let Some(block) = freed {
                    free.push(block);
                }
                if band.cols.is_empty() {
                    bands.remove(band_i);
                }
            }
        }
        if old.is_some() {
            self.len -= 1;
        }
        old
    }

    /// Does this row hold any stored cell? For the occupancy cross-checks.
    pub fn row_has_cells(&self, row: u32) -> bool {
        let band_i = row / CHUNK_ROWS;
        let lr = (row % CHUNK_ROWS) as u16 * CHUNK_COLS as u16;
        let Some(band) = self.bands.get(band_i) else {
            return false;
        };
        band.cols.values().any(|chunk| match chunk {
            Chunk::Small(v) => {
                let start = v.partition_point(|c| c.idx < lr);
                start < v.len() && v[start].idx < lr + CHUNK_COLS as u16
            }
            Chunk::Dense { block, .. } => (0..CHUNK_COLS as u16)
                .any(|j| dense_tag(&self.tags, *block, lr + j) != TAG_EMPTY),
        })
    }

    /// Does this column hold any stored cell? For the occupancy cross-checks.
    pub fn col_has_cells(&self, col: u32) -> bool {
        let col_chunk = col / CHUNK_COLS;
        let j = (col % CHUNK_COLS) as u16;
        self.bands.iter().any(|(_, band)| {
            band.cols.get(&col_chunk).is_some_and(|chunk| match chunk {
                Chunk::Small(v) => v.iter().any(|cell| cell.idx % CHUNK_COLS as u16 == j),
                Chunk::Dense { block, .. } => (0..CHUNK_ROWS as u16).any(|lr| {
                    dense_tag(&self.tags, *block, lr * CHUNK_COLS as u16 + j) != TAG_EMPTY
                }),
            })
        })
    }

    /// Walk the address of every stored cell in `(row, col)` order, without
    /// decoding its value.  The occupancy pass needs only the addresses, and
    /// decoding a 4 GiB sheet's cells to throw the text away is most of what
    /// that pass costs on P32L64, where each decode copies bytes out of a
    /// store above 4 GiB.
    pub fn for_each_addr(&self, f: &mut dyn FnMut(u32, u32)) {
        for (band_i, band) in self.bands.iter() {
            for lr in 0..CHUNK_ROWS as u16 {
                for (&col_chunk, chunk) in &band.cols {
                    let base = lr * CHUNK_COLS as u16;
                    match chunk {
                        Chunk::Small(v) => {
                            let start = v.partition_point(|c| c.idx < base);
                            for cell in &v[start..] {
                                if cell.idx >= base + CHUNK_COLS as u16 {
                                    break;
                                }
                                let (r, c) = join(band_i, col_chunk, cell.idx);
                                f(r, c);
                            }
                        }
                        Chunk::Dense { block, .. } => {
                            for j in 0..CHUNK_COLS as u16 {
                                let idx = base + j;
                                if dense_tag(&self.tags, *block, idx) == TAG_EMPTY {
                                    continue;
                                }
                                let (r, c) = join(band_i, col_chunk, idx);
                                f(r, c);
                            }
                        }
                    }
                }
            }
        }
    }

    /// Walk every stored cell in `(row, col)` order.
    pub fn for_each(&self, f: &mut dyn FnMut(u32, u32, &str)) {
        for (band_i, band) in self.bands.iter() {
            for lr in 0..CHUNK_ROWS as u16 {
                for (&col_chunk, chunk) in &band.cols {
                    self.for_chunk_row(chunk, band_i, col_chunk, lr, f);
                }
            }
        }
    }

    /// Keep only cells that pass `f(row, col)`.
    /// Returns the number of cells removed, so the caller knows whether the
    /// width index still describes what is stored.
    pub fn retain(&mut self, mut f: impl FnMut(u32, u32) -> bool) -> usize {
        let mut doomed: Vec<(u32, u32)> = Vec::new();
        self.for_each_addr(&mut |r, c| {
            if !f(r, c) {
                doomed.push((r, c));
            }
        });
        for &(r, c) in &doomed {
            self.remove(r, c);
        }
        doomed.len()
    }

    /// Take every cell out, leaving an empty store.
    pub fn drain(&mut self) -> Vec<(u32, u32, String)> {
        let mut out: Vec<(u32, u32, String)> = Vec::with_capacity(self.len);
        self.for_each(&mut |r, c, v| out.push((r, c, v.to_string())));
        *self = MainStore::new();
        out
    }

    /// Same cells, same values, in any order.
    pub fn equals(&self, other: &Self) -> bool {
        if self.len != other.len {
            return false;
        }
        let mut same = true;
        self.for_each(&mut |r, c, v| {
            if same && other.get(r, c).as_deref() != Some(v) {
                same = false;
            }
        });
        same
    }

    // --- internals -------------------------------------------------------

    fn encode(&mut self, value: &str) -> (u8, u64) {
        if value.len() == 8 {
            // SAFETY: the length check makes the 8-byte unaligned read stay
            // inside the string's bytes.
            let word = unsafe { (value.as_ptr() as *const u64).read_unaligned() };
            return (8, word);
        }
        if value.len() < 8 {
            let bytes = value.as_bytes();
            let mut word = 0u64;
            for (i, &byte) in bytes.iter().enumerate() {
                let shift = if cfg!(target_endian = "little") {
                    i * 8
                } else {
                    (7 - i) * 8
                };
                word |= (byte as u64) << shift;
            }
            return (bytes.len() as u8, word);
        }
        if let Some((off, len)) = self.arena.push(value) {
            return (TAG_ARENA, off as u64 | ((len as u64) << 32));
        }
        // The 4 GiB arena is full. Keep the value out of line rather than lose
        // it; this list should stay empty for normal sheets. At 2^32 escapes
        // the id would not fit the word, so the cell is left out.
        match u32::try_from(self.escapes.len()) {
            Ok(id) => {
                self.escapes.push(Some(value.into()));
                (TAG_ESCAPE, id as u64)
            }
            Err(_) => (TAG_EMPTY, 0),
        }
    }

    fn for_chunk_row(
        &self,
        chunk: &Chunk,
        band_i: u32,
        col_chunk: u32,
        lr: u16,
        f: &mut dyn FnMut(u32, u32, &str),
    ) {
        let base = lr * CHUNK_COLS as u16;
        match chunk {
            Chunk::Small(v) => {
                let start = v.partition_point(|c| c.idx < base);
                for cell in &v[start..] {
                    if cell.idx >= base + CHUNK_COLS as u16 {
                        break;
                    }
                    if let Some(value) = decode(&self.arena, &self.escapes, cell.tag, cell.word) {
                        let (r, c) = join(band_i, col_chunk, cell.idx);
                        f(r, c, value.as_str());
                    }
                }
            }
            Chunk::Dense { block, .. } => {
                for j in 0..CHUNK_COLS as u16 {
                    let idx = base + j;
                    let tag = dense_tag(&self.tags, *block, idx);
                    if tag == TAG_EMPTY {
                        continue;
                    }
                    let word = dense_word(&self.words, *block, idx);
                    if let Some(value) = decode(&self.arena, &self.escapes, tag, word) {
                        let (r, c) = join(band_i, col_chunk, idx);
                        f(r, c, value.as_str());
                    }
                }
            }
        }
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn empty_store() {
        let s = MainStore::new();
        assert!(s.is_empty());
        assert_eq!(s.get(0, 0), None);
        assert_eq!(s.len(), 0);
    }

    #[test]
    fn short_text_is_inline_and_costs_about_nine_bytes() {
        let mut s = MainStore::new();
        for r in 0..1000 {
            for c in 0..8 {
                s.insert(r, c, "12345678");
            }
        }
        assert_eq!(s.len(), 8000);
        assert_eq!(s.get(999, 7).as_deref(), Some("12345678"));
        assert!(
            s.approx_bytes() < 8000 * 12,
            "8000 cells took {} bytes",
            s.approx_bytes()
        );
    }

    #[test]
    fn slot_bytes_is_nine_per_dense_cell() {
        let mut s = MainStore::new();
        for r in 0..CHUNK_ROWS as u32 {
            for c in 0..CHUNK_COLS as u32 {
                s.insert(r, c, "12345678");
            }
        }
        // One full dense chunk. A 32-bit usize would wrap only at about
        // 477M cells, so the return type is checked as u64 here.
        let bytes: u64 = s.slot_bytes();
        assert_eq!(bytes, CHUNK_CELLS as u64 * 9, "dense slot bytes");
    }

    #[test]
    fn long_text_roundtrips_through_the_arena() {
        let mut s = MainStore::new();
        let long = "a value that is longer than eight bytes";
        s.insert(3, 2, long);
        assert_eq!(s.get(3, 2).as_deref(), Some(long));
        let old = s.insert(3, 2, "x").unwrap();
        assert_eq!(old.width, long.len() + 1);
        assert!(!old.is_formula);
        s.insert(3, 2, long);
        let very_long = "x".repeat(1000);
        s.insert(4, 2, &very_long);
        assert_eq!(s.get(4, 2).as_deref(), Some(very_long.as_str()));
        assert_eq!(s.get(3, 2).as_deref(), Some(long));
    }

    #[test]
    fn replace_returns_the_old_value() {
        let mut s = MainStore::new();
        assert_eq!(s.insert(0, 0, "one"), None);
        let old = s.insert(0, 0, "two").unwrap();
        assert_eq!(old.width, 4);
        assert!(!old.is_formula);
        assert_eq!(s.get(0, 0).as_deref(), Some("two"));
        assert_eq!(s.len(), 1);
        let old = s.insert(0, 0, "=A1").unwrap();
        assert_eq!(old.width, 4);
        let old = s.insert(0, 0, "x").unwrap();
        assert_eq!(old.width, 4);
        assert!(old.is_formula);
    }

    #[test]
    fn remove_shrinks_and_frees_chunks() {
        let mut s = MainStore::new();
        for r in 0..300 {
            s.insert(r, 0, "x");
        }
        assert_eq!(s.len(), 300);
        for r in 0..300 {
            assert_eq!(s.remove(r, 0), Some("x".into()));
        }
        assert!(s.is_empty());
        assert!(s.bands.iter().next().is_none(), "empty chunks must be freed");
        assert_eq!(s.remove(0, 0), None);
    }

    #[test]
    fn dense_promotion_keeps_values() {
        let mut s = MainStore::new();
        for r in 0..CHUNK_ROWS {
            for c in 0..CHUNK_COLS {
                s.insert(r, c, if c == 0 { "v" } else { "w" });
            }
        }
        assert_eq!(s.len() as u32, CHUNK_ROWS * CHUNK_COLS);
        for r in 0..CHUNK_ROWS {
            for c in 0..CHUNK_COLS {
                assert_eq!(
                    s.get(r, c).as_deref(),
                    Some(if c == 0 { "v" } else { "w" })
                );
            }
        }
        for r in 0..CHUNK_ROWS {
            for c in 1..CHUNK_COLS {
                s.remove(r, c);
            }
        }
        assert_eq!(s.len() as u32, CHUNK_ROWS);
        for r in 0..CHUNK_ROWS {
            assert_eq!(s.get(r, 0).as_deref(), Some("v"));
        }
        // Now delete the rest: the dense block must be freed and reusable.
        for r in 0..CHUNK_ROWS {
            s.remove(r, 0);
        }
        assert!(s.is_empty());
        for r in 0..CHUNK_ROWS {
            for c in 0..CHUNK_COLS {
                s.insert(r + CHUNK_ROWS, c, "z");
            }
        }
        assert_eq!(s.get(CHUNK_ROWS, 0).as_deref(), Some("z"));
    }

    #[test]
    fn iteration_is_row_major_across_column_chunks() {
        let mut s = MainStore::new();
        s.insert(0, 0, "a");
        s.insert(0, 100, "b");
        s.insert(1, 0, "c");
        s.insert(300, 5, "d");
        let mut seen = Vec::new();
        s.for_each(&mut |r, c, v| seen.push((r, c, v.to_string())));
        assert_eq!(
            seen,
            vec![
                (0, 0, "a".to_string()),
                (0, 100, "b".to_string()),
                (1, 0, "c".to_string()),
                (300, 5, "d".to_string()),
            ]
        );
    }

    #[test]
    fn retain_and_drain() {
        let mut s = MainStore::new();
        for r in 0..10 {
            s.insert(r, r % 3, "x");
        }
        s.retain(|r, _| r < 5);
        assert_eq!(s.len(), 5);
        let cells = s.drain();
        assert_eq!(cells.len(), 5);
        assert!(s.is_empty());
        let mut t = MainStore::new();
        for (r, c, v) in cells {
            t.insert(r, c, &v);
        }
        assert_eq!(t.len(), 5);
        assert_eq!(t.get(0, 0).as_deref(), Some("x"));
    }

    #[test]
    fn length_matches_the_cells_walked() {
        let mut s = MainStore::new();
        for r in 0..600 {
            for c in 0..CHUNK_COLS {
                s.insert(r, c, "x");
            }
        }
        let mut counted = 0usize;
        s.for_each(&mut |_, _, _| counted += 1);
        assert_eq!(s.len(), counted);
        assert_eq!(s.len() as u32, 600 * CHUNK_COLS);
        // Replacements do not change the length; removals do.
        s.insert(0, 0, "y");
        assert_eq!(s.len(), counted);
        s.remove(0, 0);
        assert_eq!(s.len(), counted - 1);
    }

    #[test]
    fn retain_removes_empty_chunks() {
        let mut s = MainStore::new();
        for r in 0..2000 {
            s.insert(r, 1, "x");
        }
        s.retain(|r, _| r < 10);
        assert_eq!(s.len(), 10);
        let mut n = 0;
        s.for_each(&mut |_, _, _| n += 1);
        assert_eq!(n, 10);
    }

    #[test]
    fn cellstr_holds_short_and_long_text() {
        let a = CellStr::from("12345678");
        assert_eq!(a.as_str(), "12345678");
        let long = "x".repeat(100);
        let b = CellStr::from(long.as_str());
        assert_eq!(b.len(), 100);
        assert_eq!(a, "12345678");
        assert!(a != "1234567");
    }

    #[test]
    fn cellstr_inline_constructors_and_clone_cover_all_sizes() {
        assert_eq!(CellStr::default().as_str(), "");
        for len in 0..=CELLSTR_INLINE {
            let s: String = (0..len)
                .map(|i| (b'a' + (i % 26) as u8) as char)
                .collect();
            let cell = CellStr::from(s.as_str());
            assert_eq!(cell.as_str(), s);
            let cloned = cell.clone();
            assert_eq!(cloned, cell);
            assert_eq!(cloned.as_str(), s);
        }
        for len in 1..=8usize {
            let raw = [b'a', b'b', b'c', b'd', b'e', b'f', b'g', b'h'];
            let mut bytes = [0u8; 8];
            bytes[..len].copy_from_slice(&raw[..len]);
            let cell = CellStr::from_inline(u64::from_ne_bytes(bytes), len as u8);
            assert_eq!(cell.as_str().as_bytes(), &raw[..len]);
            assert_eq!(cell.clone(), cell);
        }
        let long = "x".repeat(100);
        let cell = CellStr::from(long.as_str());
        assert_eq!(cell.clone().as_str(), long);
    }

    #[test]
    fn under_eight_byte_values_roundtrip() {
        let cases = [
            "a", "ab", "abc", "abcd", "abcde", "abcdef", "abcdefg", "abcdefgh", "é", "€",
            "😀", "=1+2",
        ];
        let mut s = MainStore::new();
        for (i, value) in cases.iter().enumerate() {
            let row = (i / 4) as u32;
            let col = (i % 4) as u32;
            assert_eq!(s.insert(row, col, value), None);
            assert_eq!(s.get(row, col).as_deref(), Some(*value));
        }
        for (i, value) in cases.iter().enumerate() {
            let row = (i / 4) as u32;
            let col = (i % 4) as u32;
            let old = s.insert(row, col, "Z").unwrap();
            assert_eq!(old, CellFacts::from_str(value));
            assert_eq!(s.get(row, col).as_deref(), Some("Z"));
            assert_eq!(s.remove(row, col), Some("Z".into()));
        }
        assert!(s.is_empty());
    }

    #[test]
    fn short_arena_values_roundtrip_and_replace() {
        let values: Vec<String> = (9..=32)
            .map(|n| (0..n).map(|i| (b'a' + (i % 26) as u8) as char).collect())
            .collect();
        let mut s = MainStore::new();
        for (i, value) in values.iter().enumerate() {
            s.insert(0, i as u32, value);
        }
        for (i, value) in values.iter().enumerate() {
            assert_eq!(s.get(0, i as u32).as_deref(), Some(value.as_str()));
        }
        for (i, value) in values.iter().enumerate() {
            let old = s.insert(0, i as u32, "q").unwrap();
            assert_eq!(old, CellFacts::from_str(value));
            assert_eq!(s.get(0, i as u32).as_deref(), Some("q"));
        }
        for i in 0..values.len() {
            assert_eq!(s.remove(0, i as u32), Some("q".into()));
        }
        assert!(s.is_empty());
    }

    #[test]
    fn copy_out_inline_is_exact_and_bounded() {
        let data = "0123456789abcdefghijklmnopqrstuvwxyzABCD";
        let mut arena = TextArena::default();
        let (base, _) = arena.push(data).unwrap();
        let base = base as usize;
        let cases = [(0usize, 0usize), (0, 9), (1, 15), (3, 29), (8, 32), (17, 23)];
        for (start, count) in cases {
            let mut buf = [MaybeUninit::new(0xA5u8); CELLSTR_INLINE];
            assert!(arena.copy_out_inline(base + start, count, &mut buf).is_some());
            // Every byte is initialized: sentinel bytes plus copied bytes.
            let bytes = unsafe {
                std::slice::from_raw_parts(buf.as_ptr() as *const u8, CELLSTR_INLINE)
            };
            assert_eq!(&bytes[..count], &data.as_bytes()[start..start + count]);
            assert!(bytes[count..].iter().all(|&byte| byte == 0xA5));
        }
        let mut buf = [MaybeUninit::new(0xA5u8); CELLSTR_INLINE];
        assert!(arena.copy_out_inline(base, CELLSTR_INLINE + 1, &mut buf).is_none());
        assert!(arena.copy_out_inline(base + data.len() - 2, 4, &mut buf).is_none());
        assert!(arena.copy_out_inline(base + data.len(), 1, &mut buf).is_none());
        let bytes = unsafe {
            std::slice::from_raw_parts(buf.as_ptr() as *const u8, CELLSTR_INLINE)
        };
        assert!(bytes.iter().all(|&byte| byte == 0xA5));
    }
}
