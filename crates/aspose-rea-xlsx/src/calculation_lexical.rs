//! Invariant .NET Framework decimal spelling for calculation settings and caches.
use anyhow::{ensure, Context, Result};
use std::cmp::Ordering;

#[derive(Clone, Debug, Eq, PartialEq)]
struct Natural(Vec<u32>);

impl Ord for Natural {
    fn cmp(&self, rhs: &Self) -> Ordering {
        self.0
            .len()
            .cmp(&rhs.0.len())
            .then_with(|| self.0.iter().rev().cmp(rhs.0.iter().rev()))
    }
}
impl PartialOrd for Natural {
    fn partial_cmp(&self, rhs: &Self) -> Option<Ordering> {
        Some(self.cmp(rhs))
    }
}

impl Natural {
    fn from_u64(value: u64) -> Self {
        let mut digits = vec![value as u32, (value >> 32) as u32];
        while digits.last() == Some(&0) {
            digits.pop();
        }
        Self(digits)
    }
    fn multiply_five(&mut self) {
        let mut carry = 0u64;
        for digit in &mut self.0 {
            let value = u64::from(*digit) * 5 + carry;
            *digit = value as u32;
            carry = value >> 32;
        }
        if carry != 0 {
            self.0.push(carry as u32);
        }
    }
    fn shift(&mut self, bits: usize) {
        if self.0.is_empty() {
            return;
        }
        let mut digits = vec![0; bits / 32];
        let shift = bits % 32;
        let mut carry = 0u64;
        for &digit in &self.0 {
            let value = (u64::from(digit) << shift) | carry;
            digits.push(value as u32);
            carry = value >> 32;
        }
        if carry != 0 {
            digits.push(carry as u32);
        }
        self.0 = digits;
    }
    fn bits(&self) -> usize {
        self.0.last().map_or(0, |digit| {
            (self.0.len() - 1) * 32 + (32 - digit.leading_zeros() as usize)
        })
    }
    fn subtract(&mut self, rhs: &Self) {
        debug_assert!(&*self >= rhs);
        let mut borrow = false;
        for (i, digit) in self.0.iter_mut().enumerate() {
            let (value, first) = digit.overflowing_sub(rhs.0.get(i).copied().unwrap_or(0));
            let (value, second) = value.overflowing_sub(u32::from(borrow));
            *digit = value;
            borrow = first || second;
        }
        debug_assert!(!borrow);
        while self.0.last() == Some(&0) {
            self.0.pop();
        }
    }
    fn divide(mut self, divisor: &Self) -> Result<(u64, Self)> {
        ensure!(!divisor.0.is_empty(), "zero metadata formatting divisor");
        if &self < divisor {
            return Ok((0, self));
        }
        let shift = self.bits() - divisor.bits();
        ensure!(shift < 64, "metadata formatting quotient overflow");
        let mut quotient = 0u64;
        for bit in (0..=shift).rev() {
            let mut shifted = divisor.clone();
            shifted.shift(bit);
            if self >= shifted {
                self.subtract(&shifted);
                quotient |= 1u64 << bit;
            }
        }
        Ok((quotient, self))
    }
}

pub(crate) fn delta(value: f64) -> Result<String> {
    ensure!(
        value.is_finite() && value >= 0.0,
        "invalid iteration threshold"
    );
    if value == 0.0 {
        return Ok("0".to_owned());
    }
    let scientific = format!("{value:e}");
    let (_, exponent) = scientific
        .rsplit_once('e')
        .context("missing metadata decimal exponent")?;
    let mut exponent: i32 = exponent
        .parse()
        .context("invalid metadata decimal exponent")?;
    let scale = 14 - exponent;
    let (mantissa, binary_exponent) = binary_parts(value);
    let mut numerator = Natural::from_u64(mantissa);
    let mut denominator = Natural::from_u64(1);
    if scale >= 0 {
        for _ in 0..scale {
            numerator.multiply_five();
        }
    } else {
        for _ in 0..-scale {
            denominator.multiply_five();
        }
    }
    let power = binary_exponent + scale;
    if power >= 0 {
        numerator.shift(power as usize);
    } else {
        denominator.shift((-power) as usize);
    }
    let (mut significant, mut remainder) = numerator.divide(&denominator)?;
    remainder.shift(1);
    if remainder >= denominator {
        significant += 1;
    }
    if significant == 1_000_000_000_000_000 {
        significant /= 10;
        exponent += 1;
    }
    ensure!(
        (100_000_000_000_000..1_000_000_000_000_000).contains(&significant),
        "metadata significant-digit range mismatch"
    );
    Ok(general_spelling(&significant.to_string(), exponent, 15, ""))
}

/// Formats a finite numeric formula result using the framework's G17 spelling.
pub(crate) fn formula_cache(value: f64) -> String {
    debug_assert!(value.is_finite());
    let magnitude = value.abs();
    if magnitude < 1e17 && value.fract() == 0.0 {
        return (value as i64).to_string();
    }

    let scientific = format!("{magnitude:.16e}");
    let (mantissa, exponent) = scientific.split_once('e').expect("scientific decimal");
    let exponent = exponent.parse::<i32>().expect("decimal exponent");
    let mut digits = mantissa.replace('.', "");
    if midpoint_rounded_down(magnitude, 16 - exponent) {
        let coefficient = digits.parse::<u64>().expect("decimal coefficient");
        digits = (coefficient + 1).to_string();
    }
    let sign = if value.is_sign_negative() { "-" } else { "" };
    general_spelling(&digits, exponent, 17, sign)
}

fn binary_parts(value: f64) -> (u64, i32) {
    let bits = value.to_bits();
    let stored_exponent = ((bits >> 52) & 0x7ff) as i32;
    let fraction = bits & ((1_u64 << 52) - 1);
    if stored_exponent == 0 {
        (fraction, -1074)
    } else {
        (fraction | (1_u64 << 52), stored_exponent - 1075)
    }
}

fn midpoint_rounded_down(magnitude: f64, scale: i32) -> bool {
    let (mut significand, exponent) = binary_parts(magnitude);
    let factors_of_two = significand.trailing_zeros();
    if exponent + factors_of_two as i32 + scale != -1 {
        return false;
    }

    // After scaling by 10^scale, the reduced denominator must be exactly two.
    // A negative scale also requires each factor of five to cancel.
    significand >>= factors_of_two;
    for _ in 0..-scale {
        if significand % 5 != 0 {
            return false;
        }
        significand /= 5;
    }
    // Five is 1 modulo four. A numerator of 1 modulo four is halfway above
    // an even integer, so Rust rounds down where the framework rounds up.
    significand % 4 == 1
}

fn general_spelling(digits: &str, exponent: i32, precision: i32, sign: &str) -> String {
    let digits = digits.trim_end_matches('0');
    if !(-4..precision).contains(&exponent) {
        let mantissa = if digits.len() == 1 {
            digits.to_owned()
        } else {
            format!("{}.{}", &digits[..1], &digits[1..])
        };
        return format!("{sign}{mantissa}E{exponent:+03}");
    }
    let point = exponent + 1;
    if point <= 0 {
        format!("{sign}0.{}{digits}", "0".repeat((-point) as usize))
    } else if point as usize >= digits.len() {
        format!(
            "{sign}{digits}{}",
            "0".repeat(point as usize - digits.len())
        )
    } else {
        format!(
            "{sign}{}.{}",
            &digits[..point as usize],
            &digits[point as usize..]
        )
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    #[test]
    fn public_net48_controls_cover_midpoints_subnormals_and_exponent_carries() {
        let mut count = 0;
        for line in include_str!("../fixtures/g15-controls-001/values.tsv")
            .lines()
            .skip(1)
        {
            let (bits, expected) = line.split_once('\t').unwrap();
            let value = f64::from_bits(u64::from_str_radix(bits, 16).unwrap());
            assert_eq!(delta(value).unwrap(), expected, "public G15 control {bits}");
            count += 1;
        }
        assert_eq!(count, 1044);
    }
    #[test]
    fn nonfinite_and_negative_thresholds_fail_instead_of_formatting() {
        for value in [f64::NAN, f64::INFINITY, -1.0] {
            assert!(delta(value).is_err());
        }
    }

    #[test]
    fn formula_cache_uses_framework_midpoints_and_exponent_limits() {
        let cases = [
            (-0.0, "0"),
            (0.1, "0.10000000000000001"),
            (204.0000000001828, "204.00000000018281"),
            (
                f64::from_bits(0x3e60_0000_0000_0000),
                "2.9802322387695313E-08",
            ),
            (
                f64::from_bits(0xbe60_0000_0000_0000),
                "-2.9802322387695313E-08",
            ),
            (f64::from_bits(1), "4.9406564584124654E-324"),
            (0.0001, "0.0001"),
            (99_999_999_999_999_984.0, "99999999999999984"),
            (1e17, "1E+17"),
        ];
        for (value, expected) in cases {
            assert_eq!(formula_cache(value), expected);
        }
    }
}
