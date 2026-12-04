//! Portable comparison for the Simplified Chinese Excel reference.
//!
//! The generated BMP table holds composable NLS weights for Latin, Greek,
//! Cyrillic, Han and common symbols. Context-dependent characters outside that
//! profile are rejected so callers can use the next calculation engine.

use anyhow::{Context, Result};
use std::cmp::Ordering;
use unicode_normalization::UnicodeNormalization;

// The generator writes a little-endian offset per BMP scalar, then records
// containing four one-byte lengths followed by the corresponding weights.
const DATA: &[u8] = include_bytes!("zh_cn_collation.bin");
const INDEX_LEN: usize = 4 * 65_536;

#[derive(Default, Eq, Ord, PartialEq, PartialOrd)]
struct SortKey {
    primary: Vec<u8>,
    accents: Vec<u8>,
    width: Vec<u8>,
    word_marks: Vec<u8>,
}

impl SortKey {
    fn from_units(units: &[u16]) -> Result<Self> {
        let text = String::from_utf16(units).context("ill-formed UTF-16 in text comparison")?;
        let mut key = Self::default();
        for scalar in text.nfc() {
            let weights = weights(scalar)?;
            if !weights.word_mark.is_empty() {
                // NLS compares hyphen/apostrophe positions after the other
                // levels. Reverse positions give the word-sort order.
                let position = u16::MAX
                    - u16::try_from(key.primary.len() / 2).context("text sort key too long")?;
                key.word_marks.extend_from_slice(&position.to_be_bytes());
                key.word_marks.extend_from_slice(weights.word_mark);
            }
            key.primary.extend_from_slice(weights.primary);
            key.accents.extend_from_slice(weights.accents);
            key.width.extend_from_slice(weights.width);
        }
        trim_neutral_weights(&mut key.accents);
        trim_neutral_weights(&mut key.width);
        Ok(key)
    }
}

struct Weights {
    primary: &'static [u8],
    accents: &'static [u8],
    width: &'static [u8],
    word_mark: &'static [u8],
}

fn weights(scalar: char) -> Result<Weights> {
    let index = scalar as usize * 4;
    let offset = DATA[..INDEX_LEN]
        .get(index..index + 4)
        .map(|bytes| u32::from_le_bytes(bytes.try_into().unwrap()) as usize)
        .filter(|offset| *offset != 0)
        .with_context(|| {
            format!(
                "zh-CN text comparison has no qualified weight for U+{:04X}",
                scalar as u32
            )
        })?;
    let record = &DATA[INDEX_LEN + offset..];
    let (primary, rest) = record[4..].split_at(usize::from(record[0]));
    let (accents, rest) = rest.split_at(usize::from(record[1]));
    let (width, rest) = rest.split_at(usize::from(record[2]));
    Ok(Weights {
        primary,
        accents,
        width,
        word_mark: &rest[..usize::from(record[3])],
    })
}

fn trim_neutral_weights(weights: &mut Vec<u8>) {
    while weights.last() == Some(&2) {
        weights.pop();
    }
}

pub(super) fn compare(left: &[u16], right: &[u16]) -> Result<Ordering> {
    if left == right {
        return Ok(Ordering::Equal);
    }
    Ok(SortKey::from_units(left)?.cmp(&SortKey::from_units(right)?))
}
