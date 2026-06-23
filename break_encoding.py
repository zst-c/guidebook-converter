#!/usr/bin/env python3
"""
break_encoding.py

Converts an XLS file to use the same "broken" encoding as the reference
"sessions with presenters" file: every text string is UTF-8-encoded and then
each resulting byte is re-interpreted as a Latin-1 code point, so non-ASCII
characters appear as multi-character mojibake sequences.

Usage:
    python break_encoding.py <input.xls>

Output:
    <input>_broken.xls  (written alongside the input file)
"""

import sys
import os
import xlrd
import xlwt


def break_string(val: str) -> str:
    """
    Encode val as UTF-8, then read each byte back as a Windows-1252 character.
    e.g. 'é' (U+00E9) → UTF-8 bytes C3 A9 → 'Ã©'
         '–' (U+2013) → UTF-8 bytes E2 80 93 → 'â€"'

    cp1252 and Latin-1 are identical for bytes 0x00-0x7F and 0xA0-0xFF, but
    in 0x80-0x9F cp1252 maps bytes to printable characters (€, ", ", etc.)
    while Latin-1 maps them to invisible C1 control characters. Five bytes
    (0x81, 0x8D, 0x8F, 0x90, 0x9D) are undefined in cp1252; those fall back
    to their Latin-1 value (the raw code point).
    """
    result = []
    for byte in val.encode("utf-8"):
        try:
            result.append(bytes([byte]).decode("cp1252"))
        except UnicodeDecodeError:
            result.append(chr(byte))  # Latin-1 fallback for undefined cp1252 bytes
    return "".join(result)


def process_file(input_path: str) -> str:
    base, ext = os.path.splitext(input_path)
    output_path = base + "_broken" + ext

    rb = xlrd.open_workbook(input_path, formatting_info=False)
    wb = xlwt.Workbook(encoding="latin-1")

    for sheet_idx in range(rb.nsheets):
        rs = rb.sheets()[sheet_idx]
        ws = wb.add_sheet(rs.name)
        for row in range(rs.nrows):
            for col in range(rs.ncols):
                cell = rs.cell(row, col)
                ctype = cell.ctype
                val = cell.value
                if ctype == xlrd.XL_CELL_TEXT:
                    ws.write(row, col, break_string(val))
                elif ctype in (xlrd.XL_CELL_NUMBER, xlrd.XL_CELL_DATE,
                               xlrd.XL_CELL_BOOLEAN):
                    ws.write(row, col, val)
                elif ctype == xlrd.XL_CELL_EMPTY:
                    pass
                else:
                    ws.write(row, col, val)

    wb.save(output_path)
    return output_path


if __name__ == "__main__":
    if len(sys.argv) != 2:
        print(f"Usage: {sys.argv[0]} <input.xls>")
        sys.exit(1)

    input_path = sys.argv[1]
    if not os.path.exists(input_path):
        print(f"Error: file not found: {input_path}")
        sys.exit(1)

    output_path = process_file(input_path)
    print(f"Written: {output_path}")
