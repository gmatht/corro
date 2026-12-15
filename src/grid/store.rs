//! A store of 8-byte slots addressed by a `u32` index.
//!
//! This is the safe Rust form of `gridstore.c` from the x32on64 work. The
//! problem it solves: in a P32L64 build a pointer is 4 bytes, so no Rust
//! reference and no `*mut T` can name an address at or above 4 GiB. A store of
//! slots that lives above 4 GiB is therefore reached by an index, not by a
//! pointer: the byte offset of element `i` is `i * 8`, and the base is held as
//! a `u64`, never as a pointer.
//!
//! # Limits
//!
//! * The largest index is `u32::MAX`, so the largest total is `(2^32 - 1) * 8`
//!   bytes — just under 32 GiB ([`MAX_TOTAL_BYTES`]).
//! * A slot type is `Copy`, has no destructor, and must not contain a pointer.
//!   The [`Slot`] trait is sealed and implemented only for a word and a byte
//!   array, so a pointer cannot be stored by accident.
//!
//! # Addresses
//!
//! The store never creates a Rust reference or pointer to its memory. Reads and
//! writes copy one 8-byte slot by index. On LP64 that copy is a normal pointer
//! access inside this module. On P32L64 the access is one `mov` with the full
//! 64-bit address in a register (the x32 ABI keeps 64-bit registers), so no
//! call crosses the 32/64-bit boundary.
//!
//! The store grows by whole regions (8 MiB). A region is never moved, so an
//! index stays valid for the life of the store. A region that is never written
//! costs no physical memory.

use std::fmt;
use std::marker::PhantomData;

/// Bytes in one mapping region. Small enough that a sparse store does not hold
/// large ranges of address space, large enough that a full store needs few
/// mappings (32 GiB is 4096 regions).
const REGION_BYTES: usize = 8 * 1024 * 1024;

/// The largest total the `u32` index can address: `(2^32 - 1) * 8` bytes.
pub const MAX_TOTAL_BYTES: u64 = (u32::MAX as u64) * 8;

/// One slot is one 8-byte word, so a store never spans a slot.
const SLOT_BYTES: usize = 8;

mod sealed {
    pub trait Sealed {}
    impl Sealed for u64 {}
    impl Sealed for [u8; 8] {}
}

/// A type that can live in a [`Store`].
///
/// Sealed on purpose: a slot must be plain data, must not hold a pointer, and
/// must not need a destructor, because the store copies it by word and never
/// runs drop glue on the mapped memory.
pub trait Slot: sealed::Sealed + Copy + 'static {
    /// Build a value from its one word (native byte order).
    fn from_word(word: u64) -> Self;
    /// Turn the value into its one word.
    fn to_word(self) -> u64;
}

impl Slot for u64 {
    fn from_word(word: u64) -> Self {
        word
    }
    fn to_word(self) -> u64 {
        self
    }
}

impl Slot for [u8; 8] {
    fn from_word(word: u64) -> Self {
        word.to_ne_bytes()
    }
    fn to_word(self) -> u64 {
        u64::from_ne_bytes(self)
    }
}

#[derive(Clone, Copy, Debug)]
struct Region {
    base: u64,
}

/// A growable, index-addressed store of 8-byte slots.
pub struct Store<T: Slot> {
    regions: Vec<Region>,
    /// Elements per region. A power of two, so index -> region is a shift.
    region_elems: usize,
    shift: u32,
    /// Elements in use. `get` and `set` reject an index at or above this.
    len: usize,
    /// P32L64 only: the address of this store's own slab of the launcher
    /// window, or 0 when it uses the shared per-region path. `slab_done`
    /// means this store has given up its slab and keeps per-region bases, so
    /// its regions are never a mix of both layouts.
    #[cfg(p32l64)]
    slab: u64,
    #[cfg(p32l64)]
    slab_done: bool,
    _slot: PhantomData<T>,
}

impl<T: Slot> Store<T> {
    /// An empty store. It maps nothing until the first write.
    pub fn new() -> Self {
        let region_elems = REGION_BYTES / SLOT_BYTES;
        Self {
            regions: Vec::new(),
            region_elems,
            shift: region_elems.trailing_zeros(),
            len: 0,
            #[cfg(p32l64)]
            slab: 0,
            #[cfg(p32l64)]
            slab_done: false,
            _slot: PhantomData,
        }
    }

    /// The largest number of slots this store can address.
    ///
    /// The division is in `u64`: `MAX_TOTAL_BYTES as usize` truncates on a
    /// 32-bit build (it is 2^35 - 8), which made the limit 536M slots instead
    /// of the `u32::MAX` the index can address.
    pub const fn max_elems() -> usize {
        (MAX_TOTAL_BYTES / SLOT_BYTES as u64) as usize
    }

    /// The 64-bit base address of the first mapped region, or 0.
    ///
    /// On P32L64 with a store window this is the address the launcher reserved
    /// (above 4 GiB); the store never turns it into a pointer.
    pub fn base(&self) -> u64 {
        self.regions.first().map(|r| r.base).unwrap_or(0)
    }

    /// Bytes mapped so far.
    ///
    /// `u64`, for the same reason as `capacity()`: 4096 regions are 32 GiB,
    /// which a 32-bit `usize` cannot hold (it wrapped to 0).
    pub fn mapped_bytes(&self) -> u64 {
        self.regions.len() as u64 * REGION_BYTES as u64
    }

    /// Slots in use.
    #[inline]
    pub fn len(&self) -> usize {
        self.len
    }

    /// Slots mapped so far (the region capacity, not the used length).
    ///
    /// `u64`: 4096 regions hold 2^32 slots, which does not fit a 32-bit
    /// `usize`. As a `usize` this wrapped to 0, and `ensure` then mapped
    /// regions without end.
    fn capacity(&self) -> u64 {
        self.regions.len() as u64 * self.region_elems as u64
    }

    /// Map regions until `n` slots are available. False if `n` is above
    /// [`Self::max_elems`] or the mapping failed.
    fn ensure(&mut self, n: usize) -> bool {
        if n > Self::max_elems() {
            return false;
        }
        while self.capacity() < n as u64 {
            // On P32L64 a store maps its own slab in order, so region `r`
            // sits at `slab + r * REGION_BYTES`. A store that cannot take a
            // slab uses the shared per-region path, which records every base.
            #[cfg(p32l64)]
            let Some(base) = self.map_next_region() else {
                return false;
            };
            #[cfg(not(p32l64))]
            let Some(base) = map_region(REGION_BYTES) else {
                return false;
            };
            self.regions.push(Region { base });
        }
        true
    }

    /// Make `n` slots exist, zeroing the new ones. False on failure.
    pub fn grow_to(&mut self, n: usize) -> bool {
        if n <= self.len {
            return true;
        }
        if n > Self::max_elems() || !self.ensure(n) {
            return false;
        }
        let old = self.len;
        self.len = n;
        for i in old..n {
            self.write_slot(i, T::from_word(0));
        }
        true
    }

    /// Read one slot. `None` if `index >= self.len()`.
    #[inline]
    pub fn get(&self, index: u32) -> Option<T> {
        let i = index as usize;
        (i < self.len).then(|| self.read_slot(i))
    }

    /// Write one slot. False if `index >= self.len()`.
    #[inline]
    pub fn set(&mut self, index: u32, value: T) -> bool {
        let i = index as usize;
        if i >= self.len {
            return false;
        }
        self.write_slot(i, value);
        true
    }

    /// Update one slot in place. False if `index >= self.len()`.
    #[inline]
    pub fn update(&mut self, index: u32, f: impl FnOnce(T) -> T) -> bool {
        let i = index as usize;
        if i >= self.len {
            return false;
        }
        #[cfg(p32l64)]
        {
            let addr = self.slot_addr(i);
            far_store(addr, f(T::from_word(far_load(addr))).to_word());
        }
        #[cfg(not(p32l64))]
        {
            let (region, off) = self.slot_loc(i);
            let old = T::from_word(self.region_word(region, off));
            self.region_set_word(region, off, f(old).to_word());
        }
        true
    }

    /// The `(region, byte offset)` of slot `i`.
    #[inline]
    fn slot_loc(&self, i: usize) -> (usize, usize) {
        (i >> self.shift, (i & (self.region_elems - 1)) * SLOT_BYTES)
    }

    #[inline]
    fn read_slot(&self, i: usize) -> T {
        #[cfg(p32l64)]
        {
            T::from_word(far_load(self.slot_addr(i)))
        }
        #[cfg(not(p32l64))]
        {
            let (region, off) = self.slot_loc(i);
            T::from_word(self.region_word(region, off))
        }
    }

    #[inline]
    fn write_slot(&self, i: usize, value: T) {
        #[cfg(p32l64)]
        {
            far_store(self.slot_addr(i), value.to_word());
        }
        #[cfg(not(p32l64))]
        {
            let (region, off) = self.slot_loc(i);
            self.region_set_word(region, off, value.to_word());
        }
    }

    /// P32L64: a slot in a slab is at `slab + i * 8`. A store without a slab
    /// uses the region table; keep that path out of line so the slab path
    /// stays short.
    #[cfg(p32l64)]
    #[inline(always)]
    fn slot_addr(&self, i: usize) -> u64 {
        let slab = self.slab;
        if slab != 0 {
            slab + (i as u64) * SLOT_BYTES as u64
        } else {
            self.slot_addr_fallback(i)
        }
    }

    #[cfg(p32l64)]
    #[cold]
    #[inline(never)]
    fn slot_addr_fallback(&self, i: usize) -> u64 {
        let (region, off) = self.slot_loc(i);
        self.regions[region].base + off as u64
    }

    /// Map this store's next region.
    ///
    /// The choice is made once and kept: a store either lives in one slab or
    /// uses per-region bases. Mixing the two would let `region_base` compute
    /// a slab address for a region that is not in the slab.
    #[cfg(p32l64)]
    fn map_next_region(&mut self) -> Option<u64> {
        if self.slab == 0 && !self.slab_done {
            match reserve_slab() {
                Some(slab) => self.slab = slab,
                None => self.slab_done = true,
            }
        }
        if self.slab != 0 {
            let at = self.slab + (self.regions.len() as u64) * REGION_BYTES as u64;
            if let Some(got) = map_at_exact(at, REGION_BYTES) {
                return Some(got);
            }
            // This slab will not map: keep the regions already in it and let
            // the shared per-region path place the rest, for good.
            self.slab = 0;
            self.slab_done = true;
        }
        map_region(REGION_BYTES)
    }

    /// Read a word from a mapped region.
    #[cfg(not(p32l64))]
    #[inline]
    fn region_word(&self, region: usize, off: usize) -> u64 {
        unsafe { ((self.regions[region].base as usize + off) as *const u64).read() }
    }

    #[cfg(not(p32l64))]
    #[inline]
    fn region_set_word(&self, region: usize, off: usize, value: u64) {
        unsafe { ((self.regions[region].base as usize + off) as *mut u64).write(value) }
    }
}

impl<T: Slot> Default for Store<T> {
    fn default() -> Self {
        Self::new()
    }
}

impl<T: Slot> Clone for Store<T> {
    fn clone(&self) -> Self {
        let mut copy = Store::new();
        if !copy.ensure(self.len) {
            return copy;
        }
        for i in 0..self.len {
            copy.write_slot(i, self.read_slot(i));
        }
        copy.len = self.len;
        copy
    }
}

impl<T: Slot> fmt::Debug for Store<T> {
    fn fmt(&self, f: &mut fmt::Formatter<'_>) -> fmt::Result {
        f.debug_struct("Store")
            .field("len", &self.len)
            .field("capacity", &self.capacity())
            .finish()
    }
}

impl<T: Slot> Drop for Store<T> {
    fn drop(&mut self) {
        for r in &self.regions {
            unmap_region(r.base, REGION_BYTES);
        }
    }
}

// ---------------------------------------------------------------------------
// The mapping and the slot access, split by pointer width.
// ---------------------------------------------------------------------------

/// P32L64: one slab of the launcher window per store. A store's regions are
/// contiguous inside its slab, so region `r` is at `slab + r * REGION_BYTES`
/// and a slot access needs no region-table load.
///
/// The slab is as large as a store can grow ([`MAX_TOTAL_BYTES`]), so this
/// adds no per-store limit. It is address space only: the launcher reserved
/// the window PROT_NONE, and a region is mapped when the store first uses it.
#[cfg(p32l64)]
const SLAB_BYTES: u64 = 32 * 1024 * 1024 * 1024;

/// A window must hold this many slabs before any store takes one, so the
/// stores that follow still get their share. A smaller window (the launcher's
/// old 32 GiB one) keeps every store on the per-region path, exactly as
/// before: no store is ever capped by the slab layout.
#[cfg(p32l64)]
const SLABS_MIN_WINDOW: u64 = 4 * SLAB_BYTES;

/// Space kept above the slabs for stores that cannot take one.
#[cfg(p32l64)]
const FALLBACK_BYTES: u64 = 1 << 30;

/// Slabs grow up from the bottom of the window, single regions down from the
/// top, so the two never meet.
#[cfg(p32l64)]
struct Window {
    lo: u64,
    hi: u64,
    size: u64,
    seen: bool,
}

#[cfg(p32l64)]
static WINDOW: std::sync::Mutex<Window> = std::sync::Mutex::new(Window {
    lo: 0,
    hi: 0,
    size: 0,
    seen: false,
});

/// The window with its cursors filled in on first use. `None` when
/// `CORRO_STORE_HIMEM` names no window.
#[cfg(p32l64)]
fn window() -> Option<std::sync::MutexGuard<'static, Window>> {
    let mut w = WINDOW.lock().ok()?;
    if !w.seen {
        w.seen = true;
        if let Some((base, size)) = himem_window() {
            w.lo = base;
            w.hi = base.saturating_add(size);
            w.size = size;
        }
    }
    (w.hi != 0).then_some(w)
}

/// Take one slab of window address space for a store. Nothing is mapped yet.
#[cfg(p32l64)]
fn reserve_slab() -> Option<u64> {
    let mut w = window()?;
    if w.size < SLABS_MIN_WINDOW {
        return None;
    }
    let start = w.lo;
    let end = start.checked_add(SLAB_BYTES)?;
    if end > w.hi.saturating_sub(FALLBACK_BYTES) {
        return None;
    }
    w.lo = end;
    Some(start)
}

/// Map one region at an exact address inside the launcher window.
#[cfg(p32l64)]
fn map_at_exact(base: u64, bytes: usize) -> Option<u64> {
    extern "C" {
        fn corro_store_map_at(base: u64, len: u64) -> u64;
    }
    let got = unsafe { corro_store_map_at(base, bytes as u64) };
    (got != 0 && got == base).then_some(got)
}

/// Map one region from the shared part of the window, or anywhere when there
/// is no window. Only a store that could not take a slab uses this.
#[cfg(p32l64)]
fn map_region(bytes: usize) -> Option<u64> {
    extern "C" {
        /// LP64 half of the x32on64 link: a mapping whose address is returned
        /// in 8 bytes, because a 4-byte pointer cannot hold it.
        fn corro_store_map(len: u64) -> u64;
    }
    if let Some(mut w) = window() {
        let start = w.hi.checked_sub(bytes as u64)?;
        if start < w.lo {
            return None;
        }
        let got = map_at_exact(start, bytes)?;
        w.hi = start;
        return Some(got);
    }
    let base = unsafe { corro_store_map(bytes as u64) };
    (base != 0).then_some(base)
}

/// Read `base:size` from `CORRO_STORE_HIMEM`. Decimal or `0x` hex, with a
/// `:` between the two numbers. Empty or malformed means no window.
#[cfg(p32l64)]
fn himem_window() -> Option<(u64, u64)> {
    let raw = std::env::var("CORRO_STORE_HIMEM").ok()?;
    let (base, size) = raw.split_once(':')?;
    let num = |s: &str| -> Option<u64> {
        let s = s.trim();
        match s.strip_prefix("0x").or_else(|| s.strip_prefix("0X")) {
            Some(hex) => u64::from_str_radix(hex, 16).ok(),
            None => s.parse::<u64>().ok(),
        }
    };
    let (base, size) = (num(base)?, num(size)?);
    (base != 0 && size != 0).then_some((base, size))
}

#[cfg(not(p32l64))]
fn map_region(bytes: usize) -> Option<u64> {
    #[cfg(unix)]
    {
        let p = unsafe {
            libc::mmap(
                std::ptr::null_mut(),
                bytes,
                libc::PROT_READ | libc::PROT_WRITE,
                libc::MAP_PRIVATE | libc::MAP_ANONYMOUS,
                -1,
                0,
            )
        };
        (p != libc::MAP_FAILED).then_some(p as usize as u64)
    }
    #[cfg(not(unix))]
    {
        let layout = std::alloc::Layout::from_size_align(bytes, 8).ok()?;
        let p = unsafe { std::alloc::alloc(layout) };
        (!p.is_null()).then_some(p as usize as u64)
    }
}

#[cfg(p32l64)]
fn unmap_region(base: u64, bytes: usize) {
    extern "C" {
        fn corro_store_unmap(base: u64, len: u64);
    }
    unsafe { corro_store_unmap(base, bytes as u64) }
}

#[cfg(not(p32l64))]
fn unmap_region(base: u64, bytes: usize) {
    #[cfg(unix)]
    unsafe {
        libc::munmap(base as usize as *mut libc::c_void, bytes);
    }
    #[cfg(not(unix))]
    unsafe {
        if let Ok(layout) = std::alloc::Layout::from_size_align(bytes, 8) {
            std::alloc::dealloc(base as usize as *mut u8, layout);
        }
    }
}

/// Read one word from a 64-bit address. The p32 half cannot hold the address
/// in a pointer, but its registers are 64-bit, so the load is one instruction.
#[cfg(p32l64)]
#[inline(always)]
fn far_load(addr: u64) -> u64 {
    let value: u64;
    unsafe {
        std::arch::asm!(
            "mov {value}, [{addr}]",
            value = out(reg) value,
            addr = in(reg) addr,
            options(nostack, readonly, preserves_flags)
        );
    }
    value
}

/// Write one word to a 64-bit address, as one instruction.
#[cfg(p32l64)]
#[inline(always)]
fn far_store(addr: u64, value: u64) {
    unsafe {
        std::arch::asm!(
            "mov [{addr}], {value}",
            addr = in(reg) addr,
            value = in(reg) value,
            options(nostack, preserves_flags)
        );
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn write_and_read_every_slot() {
        let mut s = Store::<u64>::new();
        assert!(s.grow_to(10_000));
        for i in 0..10_000u64 {
            assert!(s.set(i as u32, i * 3));
        }
        assert_eq!(s.len(), 10_000);
        for i in 0..10_000u64 {
            assert_eq!(s.get(i as u32), Some(i * 3));
        }
        assert_eq!(s.get(10_000), None);
        assert!(s.set(4, 99));
        assert_eq!(s.get(4), Some(99));
        assert!(!s.set(10_000, 1));
    }

    #[test]
    fn crosses_region_boundaries() {
        let region = REGION_BYTES / SLOT_BYTES;
        let mut s = Store::<u64>::new();
        let total = region + 4;
        assert!(s.grow_to(total));
        for i in 0..total {
            assert!(s.set(i as u32, i as u64));
        }
        assert_eq!(s.mapped_bytes(), 2 * REGION_BYTES as u64);
        for i in (region - 2)..total {
            assert_eq!(s.get(i as u32), Some(i as u64));
        }
        assert_eq!(s.get((region - 1) as u32), Some((region - 1) as u64));
    }

    #[test]
    fn byte_slots_keep_their_bytes() {
        let mut s = Store::<[u8; 8]>::new();
        let v = *b"abcdefgh";
        assert!(s.grow_to(1));
        assert!(s.set(0, v));
        assert_eq!(s.get(0), Some(v));
        assert!(s.set(0, [0u8; 8]));
        assert_eq!(s.get(0), Some([0u8; 8]));
    }

    #[test]
    fn the_bound_is_just_under_32_gib() {
        assert_eq!(MAX_TOTAL_BYTES, 34_359_738_360);
        assert_eq!(Store::<u64>::max_elems(), u32::MAX as usize);
        let mut s = Store::<u64>::new();
        assert!(!s.grow_to(Store::<u64>::max_elems() + 1));
        assert_eq!(s.len(), 0);
        assert_eq!(s.mapped_bytes(), 0);
    }

    #[test]
    fn capacity_at_4096_regions_does_not_wrap() {
        let mut s = Store::<u64>::new();
        // Pretend every region the u32 index can reach is already mapped: the
        // 4096th region is where the old `usize` capacity wrapped to 0.
        s.regions = vec![Region { base: 0 }; 4096];
        // 4096 regions are 2^32 slots and 32 GiB: neither fits a 32-bit usize.
        assert_eq!(s.capacity(), 1u64 << 32);
        assert_eq!(s.mapped_bytes(), 32 * 1024 * 1024 * 1024);
        // The top of the u32 range is covered, so `ensure` maps nothing and
        // returns. With the wrapped capacity of 0 it looped without end.
        assert!(s.ensure(Store::<u64>::max_elems()));
        assert_eq!(s.regions.len(), 4096);
        // The placeholder regions are not real mappings: skip the unmaps.
        std::mem::forget(s);
    }

    #[test]
    fn clone_copies_the_used_slots() {
        let mut s = Store::<u64>::new();
        assert!(s.grow_to(5000));
        for i in 0..5000 {
            s.set(i as u32, i as u64);
        }
        let mut c = s.clone();
        assert_eq!(c.len(), 5000);
        assert_eq!(c.get(4999), Some(4999));
        c.set(0, 7);
        assert_eq!(s.get(0), Some(0));
    }

    #[test]
    fn growing_twice_keeps_the_mapping() {
        let mut s = Store::<u64>::new();
        assert!(s.grow_to(100));
        let mapped = s.mapped_bytes();
        assert!(s.grow_to(100));
        assert_eq!(s.mapped_bytes(), mapped);
        assert_eq!(s.len(), 100);
        for i in 0..100u64 {
            assert_eq!(s.get(i as u32), Some(0));
        }
    }
}
