import io
import re

import openpyxl
import pandas as pd
import pdfplumber
import streamlit as st

CLAUSE_RE = re.compile(r"^[A-Z]{1,2}\d+(\.\d+)*$")


def norm(s):
    return re.sub(r"\s+", "", str(s or "")).rstrip(".-").upper()


def parse_pdf(file, c1, c2):
    """Return {clause: {"desc": str, "spec": str}} using column positions."""
    out, cur = {}, None
    with pdfplumber.open(file) as pdf:
        for page in pdf.pages:
            W = page.width
            lines = []
            for w in sorted(page.extract_words(), key=lambda w: (w["top"], w["x0"])):
                for line in lines:
                    if abs(line["top"] - w["top"]) < 4:
                        line["w"].append(w)
                        break
                else:
                    lines.append({"top": w["top"], "w": [w]})
            for line in sorted(lines, key=lambda l: l["top"]):
                ws = sorted(line["w"], key=lambda w: w["x0"])
                left = "".join(w["text"] for w in ws if w["x0"] / W < c1)
                desc = " ".join(w["text"] for w in ws if c1 <= w["x0"] / W < c2)
                spec = " ".join(w["text"] for w in ws if w["x0"] / W >= c2)
                if left and CLAUSE_RE.match(norm(left)):
                    cur = norm(left)
                    out.setdefault(cur, {"desc": "", "spec": ""})
                if cur is None:
                    continue
                if desc:
                    out[cur]["desc"] = (out[cur]["desc"] + " " + desc).strip()
                if spec:
                    out[cur]["spec"] = (out[cur]["spec"] + "\n" + spec).strip()
    return out


def find_columns(ws):
    """Return (header_row, clause_col, spec_col, desc_col or None)."""
    for row in ws.iter_rows():
        clause_col = spec_col = None
        for c in row:
            t = str(c.value or "").strip().lower()
            if re.match(r"^(clause\s*no|cl\.?\s*no)", t):
                clause_col = c.column
            if t.startswith("spec"):
                spec_col = c.column
        if clause_col and spec_col:
            desc_col = None
            for c in row:  # Description column AFTER Specification
                if c.column > spec_col and str(c.value or "").strip().lower().startswith("desc"):
                    desc_col = c.column
                    break
            return row[0].row, clause_col, spec_col, desc_col
    return None


def set_cell(ws, r, c, value):
    cell = ws.cell(r, c)
    try:
        cell.value = value
        cell.alignment = openpyxl.styles.Alignment(wrap_text=True, vertical="top")
    except AttributeError:
        pass  # merged cell


st.set_page_config(page_title="PDF to Excel Template Filler", layout="wide")
st.title("PDF to Excel Template Filler")
st.caption("Clause numbers in the template are matched to the PDF. "
           "Specification and Description are copied from the PDF into the Excel.")

col1, col2 = st.columns(2)
pdf_file = col1.file_uploader("1. Choose PDF", type="pdf")
xls_file = col2.file_uploader("2. Choose Excel template", type="xlsx")

a, b = st.columns(2)
c1 = a.number_input("Clause column ends at (% of page width)", 3, 40, 14) / 100
c2 = b.number_input("Specification column starts at (% of page width)", 30, 90, 62) / 100

if st.button("Fill template", type="primary"):
    if not pdf_file or not xls_file:
        st.warning("Please choose both files.")
    else:
        with st.spinner("Reading PDF..."):
            clauses = parse_pdf(pdf_file, c1, c2)
        xls_bytes = xls_file.getvalue()
        ws = openpyxl.load_workbook(io.BytesIO(xls_bytes)).worksheets[0]
        cols = find_columns(ws)
        if not cols:
            st.error('Could not find "Clause no" and "Specification" headers in the template.')
        else:
            hr, cc, sc, dc = cols
            rows = []
            for r in range(hr + 1, ws.max_row + 1):
                key = norm(ws.cell(r, cc).value)
                if not key:
                    continue
                hit = clauses.get(key)
                spec = hit["spec"] if hit else ""
                desc = hit["desc"] if hit else ""
                status = "Filled" if (spec or desc) else "Not found in PDF"
                rows.append({"Row": r, "Clause no": ws.cell(r, cc).value,
                             "Description (editable)": desc,
                             "Specification (editable)": spec,
                             "Status": status})
            st.session_state.update(rows=pd.DataFrame(rows), clauses=clauses,
                                    xls=xls_bytes, sc=sc, dc=dc)
            if not dc:
                st.warning('No "Description" column found after Specification; only Specification will be filled.')

if "rows" in st.session_state:
    df = st.session_state["rows"]
    filled = int((df["Status"] == "Filled").sum())
    st.write(f"{len(st.session_state['clauses'])} clauses read from the PDF. "
             f"{filled} of {len(df)} template rows filled. Check the values before you download.")
    edited = st.data_editor(df, use_container_width=True, hide_index=True,
                            disabled=["Row", "Clause no", "Status"])

    wb = openpyxl.load_workbook(io.BytesIO(st.session_state["xls"]))
    ws = wb.worksheets[0]
    for _, r in edited.iterrows():
        set_cell(ws, int(r["Row"]), st.session_state["sc"], r["Specification (editable)"])
        if st.session_state["dc"]:
            set_cell(ws, int(r["Row"]), st.session_state["dc"], r["Description (editable)"])
    buf = io.BytesIO()
    wb.save(buf)
    st.download_button("Download filled Excel", buf.getvalue(), "filled_template.xlsx",
                       "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")

    all_df = pd.DataFrame([{"Clause": k, "Description": v["desc"], "Specification": v["spec"]}
                           for k, v in st.session_state["clauses"].items()])
    st.download_button("Download all PDF clauses (CSV)", all_df.to_csv(index=False),
                       "pdf_clauses.csv", "text/csv")