//! How hard the PDF is compressed: page content, object and xref streams,
//! fonts and pictures. The default writes Word-sized files; `Fast` trades size
//! for time, for a PDF that never leaves its host (a preview rendered and shown
//! on the same machine).
//!
//! A conversion sets its compression for its own duration ([`scoped`]) and
//! every stream asks for it ([`zlib`]), like the font registry: per thread,
//! so concurrent conversions on other threads keep their own.
use std::cell::Cell;

/// How hard the PDF's streams are compressed.
#[derive(Clone, Copy, Debug, Default, PartialEq, Eq)]
#[non_exhaustive]
pub enum Compression {
    /// The smallest file (the default): zlib level 6 for every stream. Level 9
    /// on page content and object streams took 6% more time over the fixture
    /// suite for 0.05% fewer bytes.
    #[default]
    Smallest,
    /// As little work as possible, for a larger file: every stream at zlib
    /// level 1, JPEGs embedded as stored, pictures resampled only above 384
    /// ppi, no JPEG trial encode for other pictures. Pictures can differ from
    /// Word's export.
    Fast,
}

thread_local! {
    static CURRENT: Cell<Compression> = const { Cell::new(Compression::Smallest) };
}

/// Restores the compression in effect before [`scoped`].
pub(crate) struct Scope(Compression);

impl Drop for Scope {
    fn drop(&mut self) {
        CURRENT.with(|current| current.set(self.0));
    }
}

/// Use `compression` on this thread until the returned guard drops.
pub(crate) fn scoped(compression: Compression) -> Scope {
    Scope(CURRENT.with(|current| current.replace(compression)))
}

fn level(smallest_level: u8) -> u8 {
    match CURRENT.with(Cell::get) {
        Compression::Smallest => smallest_level,
        Compression::Fast => 1,
    }
}

/// Compress as in `zlib`, stopping if the output prefix already rules out
/// using this stream. The predicate must stay true for all larger sizes.
/// Matches `zlib` byte for byte at level 6 (the unit test), not at level 1:
/// streaming output there changes the fast compressor's blocks.
pub(crate) fn zlib_until(
    data: &[u8],
    smallest_level: u8,
    discard: impl Fn(usize) -> bool,
) -> Option<Vec<u8>> {
    use miniz_oxide::deflate::core::{
        CompressorOxide, TDEFLFlush, TDEFLStatus, compress_to_output,
        create_comp_flags_from_zip_params,
    };

    let flags = create_comp_flags_from_zip_params(level(smallest_level).into(), 1, 0);
    let mut encoder = CompressorOxide::new(flags);
    // compress_to_vec_zlib's reservation.
    let mut output = Vec::with_capacity(data.len() / 2);
    let (status, consumed) = compress_to_output(&mut encoder, data, TDEFLFlush::Finish, |block| {
        if discard(output.len() + block.len()) {
            return false;
        }
        output.extend_from_slice(block);
        true
    });
    // The callback refusing a block is the only way an in-memory Finish stops early.
    if status == TDEFLStatus::PutBufFailed {
        return None;
    }
    debug_assert!(status == TDEFLStatus::Done && consumed == data.len());
    Some(output)
}

/// `data` zlib-compressed at `smallest_level` (the level this stream uses for
/// the smallest file), or at level 1 under [`Compression::Fast`].
pub(crate) fn zlib(data: &[u8], smallest_level: u8) -> Vec<u8> {
    miniz_oxide::deflate::compress_to_vec_zlib(data, level(smallest_level))
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn the_scope_restores_the_previous_compression() {
        {
            let _scope = scoped(Compression::Fast);
            assert_eq!(CURRENT.with(Cell::get), Compression::Fast);
        }
        assert_eq!(CURRENT.with(Cell::get), Compression::Smallest);
    }
}
