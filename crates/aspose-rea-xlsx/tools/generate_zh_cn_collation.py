#!/usr/bin/env python3
"""Generate the portable zh-CN comparison data using the Windows NLS API.

Run on Windows. The Linux engine reads the resulting data without calling
Windows, Excel, ICU, or the system locale. Requalify changes against Excel COM
before updating the checked-in data.
"""

from collections import Counter
from ctypes import WinDLL, c_int, c_uint32, c_void_p, c_wchar_p, create_string_buffer
from pathlib import Path
import random
import struct
import unicodedata


RANGES = (
    (0x0020, 0x024F),  # ASCII and extended Latin
    (0x0370, 0x052F),  # Greek and Cyrillic
    (0x1E00, 0x1EFF),  # Latin Extended Additional
    (0x2000, 0x207F),  # General punctuation and superscripts
    (0x2100, 0x218F),  # Letterlike symbols and number forms
    (0x2460, 0x24FF),  # Enclosed alphanumerics
    (0x3000, 0x303F),  # CJK symbols and punctuation
    (0x3400, 0x4DBF),  # CJK Extension A
    (0x4E00, 0x9FFF),  # Common and traditional Han
    (0xF900, 0xFAFF),  # CJK compatibility ideographs
    (0xFF01, 0xFF5E),  # Fullwidth forms
)


_nls = WinDLL("kernel32", use_last_error=True).LCMapStringEx
_nls.argtypes = [
    c_wchar_p, c_uint32, c_wchar_p, c_int, c_void_p, c_int,
    c_void_p, c_void_p, c_void_p,
]


def key(text):
    buffer = create_string_buffer(512)
    length = len(text.encode("utf-16-le")) // 2 if text else -1
    written = _nls("zh-CN", 0x401, text, length, buffer, len(buffer), None, None, None)
    if written == 0:
        raise OSError(f"NLS could not key {text!r}")
    return tuple(buffer.raw[:written - 1].split(b"\x01"))


def entry(character):
    primary, _, _, kana, word = key(character)
    if kana or primary == b"\xff\xff" or (not primary and not word and character != "\xad"):
        return None
    if word and (len(word) != 4 or word[:2] != b"\xff\xff"):
        return None

    # Appending a character with a non-default weight exposes trailing
    # default weights that NLS omits at the end of an isolated sort key.
    with_accent = key(character + "é")
    with_width = key(character + "Ａ")
    with_word = key(character + "-")
    if (
        with_accent[0] != primary + key("é")[0]
        or with_width[0] != primary + key("Ａ")[0]
        or with_word[0] != primary
        or not with_accent[1].endswith(key("é")[1])
        or not with_width[2].endswith(key("Ａ")[2])
        or with_word[4][:-4] != word
        or with_word[4][-2:] != key("-")[4][-2:]
        or int.from_bytes(with_word[4][-4:-2], "big") != 0xFFFF - len(primary) // 2
    ):
        return None
    accent = with_accent[1][:-len(key("é")[1])]
    width = with_width[2][:-len(key("Ａ")[2])]
    return primary, accent, width, word[2:]


def composed_key(text, entries):
    primary, accent, width, word = bytearray(), bytearray(), bytearray(), bytearray()
    for character in unicodedata.normalize("NFC", text):
        p, a, w, mark = entries[ord(character)]
        if mark:
            word.extend((0xFFFF - len(primary) // 2).to_bytes(2, "big"))
            word.extend(mark)
        primary.extend(p)
        accent.extend(a)
        width.extend(w)
    return bytes(primary), bytes(accent).rstrip(b"\x02"), bytes(width).rstrip(b"\x02"), b"", bytes(word)


def build():
    entries = {}
    rejected = Counter()
    for first, last in RANGES:
        for scalar in range(first, last + 1):
            character = chr(scalar)
            if unicodedata.category(character) in ("Cn", "Cc"):
                continue
            if unicodedata.normalize("NFC", character) != character:
                # Linux normalizes before looking up the scalar.
                continue
            try:
                weights = entry(character)
            except (OSError, ValueError):
                weights = None
            if weights is None:
                rejected[unicodedata.category(character)] += 1
            else:
                entries[scalar] = weights
    return entries, rejected


def verify(entries):
    rng = random.Random(6024)
    codes = list(entries)
    samples = [
        "A", "æ-B", "中国", "中华", "存量单位贷款", "éé", "e\u0301e\u0301", "中，Ａ８",
        "a--b", "中a'-b", "—Aã", "®Äé", "人民币余额", "人民币余額",
    ]
    samples.extend("".join(chr(rng.choice(codes)) for _ in range(rng.randrange(2, 20))) for _ in range(8000))
    mixed = [chr(code) for code in codes if code < 0x3400]
    samples.extend("".join(rng.choice(mixed) for _ in range(rng.randrange(2, 24))) for _ in range(10000))
    mismatches = []
    checked = 0
    for sample in samples:
        try:
            actual = composed_key(sample, entries)
        except KeyError:
            continue
        checked += 1
        expected = key(sample)
        if actual != expected:
            mismatches.append((sample, actual, expected))
    for sample, actual, expected in mismatches[:15]:
        print(repr(sample), actual, expected)
    if mismatches:
        raise ValueError(f"{len(mismatches)} sort keys differ from Windows NLS")
    print(f"Checked {checked} composed sort keys")


def main():
    entries, rejected = build()
    print(f"Mapped {len(entries)} characters; excluded categories: {rejected}")
    verify(entries)
    index = bytearray(4 * 65536)
    records = bytearray(b"\0")
    for scalar, (primary, accent, width, word) in entries.items():
        struct.pack_into("<I", index, scalar * 4, len(records))
        records.extend((len(primary), len(accent), len(width), len(word)))
        records.extend(primary + accent + width + word)
    target = Path(__file__).resolve().parents[1] / "src/independent_calc/zh_cn_collation.bin"
    target.write_bytes(index + records)
    print(f"Wrote {target} ({target.stat().st_size} bytes)")


if __name__ == "__main__":
    main()
