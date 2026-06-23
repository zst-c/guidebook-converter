import io
import os
import tempfile
import streamlit as st
import xlrd
import xlwt
from break_encoding import break_string

st.set_page_config(page_title="XLS Encoding Converter", page_icon="📄")

st.title("XLS Encoding Converter")
st.write(
    "Upload an `.xls` file. All text strings will be re-encoded using the "
    "Windows-1252 mojibake format expected by the database uploader."
)

uploaded = st.file_uploader("Drop your .xls file here", type=["xls"])

if uploaded is not None:
    with st.spinner("Converting..."):
        # Write upload to a temp file (xlrd needs a real file path)
        with tempfile.NamedTemporaryFile(suffix=".xls", delete=False) as tmp_in:
            tmp_in.write(uploaded.read())
            tmp_in_path = tmp_in.name

        tmp_out_path = tmp_in_path.replace(".xls", "_broken.xls")

        try:
            rb = xlrd.open_workbook(tmp_in_path, formatting_info=False)
            wb = xlwt.Workbook(encoding="latin-1")

            for sheet_idx in range(rb.nsheets):
                rs = rb.sheets()[sheet_idx]
                ws = wb.add_sheet(rs.name)
                for row in range(rs.nrows):
                    for col in range(rs.ncols):
                        cell = rs.cell(row, col)
                        val = cell.value
                        if cell.ctype == xlrd.XL_CELL_TEXT:
                            ws.write(row, col, break_string(val))
                        elif cell.ctype in (xlrd.XL_CELL_NUMBER,
                                            xlrd.XL_CELL_DATE,
                                            xlrd.XL_CELL_BOOLEAN):
                            ws.write(row, col, val)
                        elif cell.ctype == xlrd.XL_CELL_EMPTY:
                            pass
                        else:
                            ws.write(row, col, val)

            wb.save(tmp_out_path)

            with open(tmp_out_path, "rb") as f:
                output_bytes = f.read()

            base = os.path.splitext(uploaded.name)[0]
            download_name = base + "_broken.xls"

            st.success(f"Done — {rb.nsheets} sheet(s) converted.")
            st.download_button(
                label="Download converted file",
                data=output_bytes,
                file_name=download_name,
                mime="application/vnd.ms-excel",
            )

        except Exception as e:
            st.error(f"Error processing file: {e}")

        finally:
            for path in (tmp_in_path, tmp_out_path):
                try:
                    os.unlink(path)
                except OSError:
                    pass
