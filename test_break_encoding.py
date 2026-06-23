#!/usr/bin/env python3
"""
Comprehensive tests for break_encoding.py.

Tests the break_string transformation directly, then verifies the output XLS
against known expected values - including the key Cuellar -> CuA(c)llar case.
"""

import os
import sys
import xlrd
from break_encoding import break_string, process_file

SESSIONS_XLS = "sessions.xls"
BROKEN_XLS = "sessions_broken.xls"
REFERENCE_XLS = "sessions with presenters 03.12.xls"

PASS = "[PASS]"
FAIL = "[FAIL]"

# cp1252 mojibake sequences used in spot-checks
# en-dash U+2013 -> UTF-8 E2 80 93 -> cp1252: a-circ + euro + left-dquote
BROKEN_ENDASH = "\xe2€“"
# right single curly quote U+2019 -> UTF-8 E2 80 99 -> cp1252: a-circ + euro + trade-mark
BROKEN_RSQ    = "\xe2€™"
# proper originals (should be absent from broken file)
PROPER_ENDASH = "–"
PROPER_RSQ    = "’"

failures = 0


def check(label, got, expected):
    global failures
    if got == expected:
        print(f"  {PASS}  {label}")
    else:
        print(f"  {FAIL}  {label}")
        print(f"         expected: {repr(expected)}")
        print(f"         got:      {repr(got)}")
        failures += 1


# ---------------------------------------------------------------------------
# 1. Unit tests for break_string()
# ---------------------------------------------------------------------------
print("\n=== 1. break_string() unit tests ===")

check("ASCII passthrough",
      break_string("Hello world"), "Hello world")

# Straight apostrophe U+0027 is ASCII - must pass through unchanged
check("straight apostrophe (U+0027) unchanged",
      break_string("it's"), "it's")

# e-acute U+00E9: UTF-8 bytes C3 A9 -> cp1252: A-tilde (U+00C3) + c-cedilla (U+00A9=c)
# Both cp1252 and Latin-1 agree for bytes outside 0x80-0x9F
check("e-acute (U+00E9): Cuellar -> CuA(c)llar  [KEY TEST]",
      break_string("Cu\xe9llar"), "Cu\xc3\xa9llar")

# Full key test the user requested
check("Renato Huarte Cuellar full name",
      break_string("Renato Huarte Cu\xe9llar"),
      "Renato Huarte Cu\xc3\xa9llar")

# i-acute U+00ED: UTF-8 bytes C3 AD -> U+00C3 + U+00AD (soft hyphen)
check("i-acute (U+00ED): Loteria",
      break_string("Loter\xeda"), "Loter\xc3\xada")

# o-acute U+00F3: UTF-8 bytes C3 B3 -> U+00C3 + U+00B3
check("o-acute (U+00F3)",
      break_string("\xf3"), "\xc3\xb3")

# L-stroke U+0141: UTF-8 bytes C5 81 -> U+00C5 (A-ring) + U+0081
# 0x81 is undefined in cp1252, so falls back to Latin-1 -> U+0081
check("L-stroke (U+0141) with cp1252 fallback for 0x81",
      break_string("Ł"), "\xc5\x81")

# z-acute U+017A: UTF-8 bytes C5 BA -> U+00C5 + U+00BA (masc. ordinal)
check("z-acute (U+017A) in Lodz",
      break_string("ź"), "\xc5\xba")

# Lodz combined
check("Lodz combined",
      break_string("Ł\xf3dź"),
      "\xc5\x81\xc3\xb3d\xc5\xba")

# en-dash U+2013: UTF-8 bytes E2 80 93
# cp1252: 0xE2->U+00E2, 0x80->U+20AC (euro), 0x93->U+201C (left double quote)
# Classic mojibake: a-circ + euro-sign + left-double-quote
check("en-dash (U+2013) -> cp1252 mojibake",
      break_string("–"), "\xe2€“")

# right single curly quote U+2019: UTF-8 bytes E2 80 99
# cp1252: 0xE2->U+00E2, 0x80->U+20AC, 0x99->U+2122 (trade mark sign)
check("right single quote (U+2019)",
      break_string("’"), "\xe2€™")

# left double curly quote U+201C: UTF-8 bytes E2 80 9C
# cp1252: 0xE2->U+00E2, 0x80->U+20AC, 0x9C->U+0153 (oe ligature)
check("left double quote (U+201C)",
      break_string("“"), "\xe2€œ")

# pound sign U+00A3: UTF-8 bytes C2 A3 -> U+00C2 + U+00A3 (same in cp1252 and Latin-1)
# Note: broken form Â£ still contains £ as second char (this is expected)
check("pound sign (U+00A3)",
      break_string("\xa3"), "\xc2\xa3")

# non-breaking space U+00A0: UTF-8 bytes C2 A0 -> U+00C2 + U+00A0
check("non-breaking space (U+00A0)",
      break_string("\xa0"), "\xc2\xa0")

# ellipsis U+2026: UTF-8 bytes E2 80 A6
# cp1252: 0xE2->U+00E2, 0x80->U+20AC, 0xA6->U+00A6 (same in both)
check("ellipsis (U+2026)",
      break_string("…"), "\xe2€\xa6")

# Hebrew shin U+05E9: UTF-8 bytes D7 A9 -> U+00D7 + U+00A9
check("Hebrew shin (U+05E9)",
      break_string("ש"), "\xd7\xa9")

# i-diaeresis U+00EF: UTF-8 bytes C3 AF -> U+00C3 + U+00AF
check("i-diaeresis (U+00EF) in naive",
      break_string("na\xefve"), "na\xc3\xafve")

print()

# ---------------------------------------------------------------------------
# 2. Generate the broken XLS
# ---------------------------------------------------------------------------
print("=== 2. Generating sessions_broken.xls ===")
if os.path.exists(BROKEN_XLS):
    os.remove(BROKEN_XLS)
out = process_file(SESSIONS_XLS)
print(f"  Generated: {out}")
assert os.path.exists(BROKEN_XLS), "Output file not created"
print()

# ---------------------------------------------------------------------------
# 3. Spot-checks in sessions_broken.xls
# ---------------------------------------------------------------------------
print("=== 3. Spot-checks in sessions_broken.xls ===")

wb = xlrd.open_workbook(BROKEN_XLS)
ws = wb.sheets()[0]

# 3a. Huarte / Cuéllar -> CuÃ©llar
huarte_rows = [(r, ws.cell_value(r, 2))
               for r in range(1, ws.nrows)
               if "uarte" in str(ws.cell_value(r, 2))]

print(f"  Rows with Huarte presenter: {len(huarte_rows)}")
for row_num, val in huarte_rows[:5]:
    print(f"    row {row_num}: {repr(val)}")

BROKEN_E = "Cu\xc3\xa9llar"   # CuÃ©llar
UNBROKEN_E = "Cu\xe9llar"     # Cuéllar

check("Huarte rows found", len(huarte_rows) > 0, True)
check("All Huarte rows have CuA(c)llar (broken e-acute)",
      all(BROKEN_E in val for _, val in huarte_rows), True)
check("No Huarte rows retain unbroken Cuellar",
      any(UNBROKEN_E in val for _, val in huarte_rows), False)

# 3b. Lotería title
loteria_rows = [(r, ws.cell_value(r, 1))
                for r in range(1, ws.nrows)
                if "Loter" in str(ws.cell_value(r, 1))]
print(f"\n  Rows with Loteria title: {len(loteria_rows)}")
for row_num, val in loteria_rows[:3]:
    print(f"    row {row_num}: {repr(val[:60])}")
check("Loteria rows found", len(loteria_rows) > 0, True)
if loteria_rows:
    check("Loteria i-acute broken to Ã + soft-hyphen",
          any("Loter\xc3\xada" in val for _, val in loteria_rows), True)

# 3c. En-dashes: all proper en-dashes (U+2013) replaced with cp1252 mojibake
proper_endash = [r for r in range(1, ws.nrows)
                 if PROPER_ENDASH in str(ws.cell_value(r, 1))]
broken_endash = [r for r in range(1, ws.nrows)
                 if BROKEN_ENDASH in str(ws.cell_value(r, 1))]
print(f"\n  Titles with proper en-dash remaining: {len(proper_endash)}")
print(f"  Titles with broken en-dash sequence:  {len(broken_endash)}")
check("No proper en-dashes remain", len(proper_endash), 0)
check("Broken en-dashes present", len(broken_endash) > 0, True)

# 3d. Curly right-single-quotes (U+2019): all replaced; straight apostrophes untouched
proper_rsq = [r for r in range(1, ws.nrows)
              if PROPER_RSQ in str(ws.cell_value(r, 1))]
broken_rsq = [r for r in range(1, ws.nrows)
              if BROKEN_RSQ in str(ws.cell_value(r, 1))]
straight_apos = [r for r in range(1, ws.nrows)
                 if "'" in str(ws.cell_value(r, 1))
                 and PROPER_RSQ not in str(ws.cell_value(r, 1))]
print(f"\n  Titles with curly right-quote remaining: {len(proper_rsq)}")
print(f"  Titles with broken curly-quote sequence: {len(broken_rsq)}")
print(f"  Titles with straight apostrophe (ok):    {len(straight_apos)}")
check("No curly right-single-quotes remain", len(proper_rsq), 0)
check("Broken curly-right-quote sequences present", len(broken_rsq) > 0, True)
if broken_rsq:
    print(f"    e.g. row {broken_rsq[0]}: {repr(ws.cell_value(broken_rsq[0], 1)[:60])}")

# 3e. Pound sign: check broken form (Â£) is present; no standalone £ outside Â£
proper_pound_standalone = [r for r in range(1, ws.nrows)
                           if "\xa3" in str(ws.cell_value(r, 1))
                           and "\xc2\xa3" not in str(ws.cell_value(r, 1))]
broken_pound = [r for r in range(1, ws.nrows)
                if "\xc2\xa3" in str(ws.cell_value(r, 1))]
print(f"\n  Titles with standalone pound (not part of broken form): {len(proper_pound_standalone)}")
print(f"  Titles with broken pound (Â£):                          {len(broken_pound)}")
check("No standalone pound signs remain", len(proper_pound_standalone), 0)
check("Broken Â£ present", len(broken_pound) > 0, True)

# 3f. ASCII-only content is untouched
ascii_row = next((r for r in range(1, ws.nrows)
                  if ws.cell_value(r, 1) == "ADHD peer support group"), None)
check("Pure-ASCII title unchanged",
      ws.cell_value(ascii_row, 1) if ascii_row else None,
      "ADHD peer support group")

print()

# ---------------------------------------------------------------------------
# 4. Cross-check against the reference "sessions with presenters" file
#    Matched by session title (IDs differ between the two files).
# ---------------------------------------------------------------------------
print("=== 4. Cross-check against reference file (matched by title) ===")

ref_wb = xlrd.open_workbook(REFERENCE_XLS)
ref_ws = ref_wb.sheets()[0]

ref_by_title = {}
for row in range(1, ref_ws.nrows):
    title = ref_ws.cell_value(row, 1)
    presenter = ref_ws.cell_value(row, 2)
    if title:
        ref_by_title[title] = presenter

broken_by_title = {}
for row in range(1, ws.nrows):
    title = ws.cell_value(row, 1)
    presenter = ws.cell_value(row, 2)
    if title:
        broken_by_title[title] = presenter

common_titles = set(ref_by_title) & set(broken_by_title)
print(f"  Titles in both files: {len(common_titles)}")

exact_matches = 0
separator_only = 0
other_diff = 0

for title in sorted(common_titles):
    ref_p = ref_by_title[title]
    brk_p = broken_by_title[title]
    if ref_p == brk_p:
        exact_matches += 1
    elif ref_p.replace(";", ", ") == brk_p or brk_p.replace(",", ";") == ref_p:
        separator_only += 1
    else:
        other_diff += 1

print(f"  Exact presenter matches:              {exact_matches} / {len(common_titles)}")
print(f"  Differ only by , vs ; separator:      {separator_only}")
print(f"  Other data mismatches (ordering etc): {other_diff}")

check("Sessions cross-match found", len(common_titles) > 0, True)

# Huarte-specific cross-check
print("\n  Huarte entries cross-check by title:")
huarte_ref = {t: p for t, p in ref_by_title.items() if "uarte" in str(p)}
for title, ref_p in huarte_ref.items():
    if title in broken_by_title:
        brk_p = broken_by_title[title]
        ref_norm = ref_p.replace(";", ", ")
        match_exact = (ref_p == brk_p)
        match_sep   = (ref_norm == brk_p)
        if match_exact:
            status = "OK (exact)"
        elif match_sep:
            status = "OK (sep diff)"
        else:
            status = "MISMATCH"
        print(f"    [{status}] {repr(title[:50])}")
        if not (match_exact or match_sep):
            print(f"      reference: {repr(ref_p)}")
            print(f"      script:    {repr(brk_p)}")
    else:
        print(f"    [MISSING] {repr(title[:50])}")

# ---------------------------------------------------------------------------
print(f"\n{'='*60}")
if failures == 0:
    print("  All tests passed.")
else:
    print(f"  {failures} test(s) FAILED.")
print('='*60)
sys.exit(0 if failures == 0 else 1)
