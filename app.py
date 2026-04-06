"""
LIAISON Results Converter — Streamlit Web App
TXT → Excel  |  pivot ανά SampleID  |  δυναμική αναγνώριση assays
"""

import streamlit as st
import pandas as pd
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
import io

# ── παλέτα χρωμάτων ────────────────────────────────────────────────────────────
ASSAY_PALETTES = [
    {"base": "D6E4F7", "alt": "EAF2FB"},
    {"base": "E2EFDA", "alt": "EFF7EA"},
    {"base": "FCE4D6", "alt": "FDF0E8"},
    {"base": "EDE7F6", "alt": "F5F0FC"},
    {"base": "FFF9C4", "alt": "FFFDE7"},
    {"base": "E0F7FA", "alt": "EEF9FC"},
]
HIGHLIGHT_LABELS = {
    "REACTIVE": "FFE0E0",
    "POS":      "FFF2CC",
}


def parse_txt(content: str) -> pd.DataFrame:
    SKIP_STARTS = ("daily list", "sampleid")
    UNITS = {"index", "iu/ml", "iu/l", "s/co"}
    FLAGS = {"<", ">"}
    rows = []
    for line in content.splitlines():
        line = line.strip()
        if not line:
            continue
        if line.lower().startswith(SKIP_STARTS):
            continue
        parts = line.split()
        if len(parts) < 5:
            continue
        sample_id = parts[0]
        assay     = parts[1]
        conc      = parts[4]
        qlabel    = ""
        for token in reversed(parts[5:]):
            if token.lower() in UNITS or token in FLAGS:
                continue
            qlabel = token
            break
        rows.append({"SampleID": sample_id, "Assay": assay,
                     "Concentration": conc, "QLabel": qlabel})
    return pd.DataFrame(rows)


def build_excel(result: pd.DataFrame, assays: list) -> bytes:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Αποτελέσματα"

    thin        = Side(border_style="thin", color="BFBFBF")
    border      = Border(left=thin, right=thin, top=thin, bottom=thin)
    hfont       = Font(name="Arial", bold=True, color="FFFFFF", size=10)
    cfont       = Font(name="Arial", size=10)
    ca          = Alignment(horizontal="center", vertical="center", wrap_text=True)
    header_fill = PatternFill("solid", fgColor="2F5496")
    id_fills    = [PatternFill("solid", fgColor="FFFFFF"),
                   PatternFill("solid", fgColor="F5F5F5")]
    palette_map = {a: ASSAY_PALETTES[i % len(ASSAY_PALETTES)]
                   for i, a in enumerate(assays)}

    columns    = ["SampleID"] + [c for a in assays for c in (a, f"{a} Label")]
    col_widths = [14] + [12, 16] * len(assays)

    for ci, (col, width) in enumerate(zip(columns, col_widths), 1):
        cell = ws.cell(row=1, column=ci, value=col)
        cell.font = hfont; cell.fill = header_fill
        cell.alignment = ca; cell.border = border
        ws.column_dimensions[get_column_letter(ci)].width = width
    ws.row_dimensions[1].height = 30

    for ri, (_, row) in enumerate(result.iterrows(), 2):
        alt = (ri % 2 == 0)
        for ci, col in enumerate(columns, 1):
            value = row[col] if col in row else ""
            cell  = ws.cell(row=ri, column=ci, value=value)
            cell.font = cfont; cell.alignment = ca; cell.border = border
            if col == "SampleID":
                cell.fill = id_fills[1 if alt else 0]
            elif col.endswith(" Label"):
                p  = palette_map.get(col[:-6], ASSAY_PALETTES[0])
                hl = HIGHLIGHT_LABELS.get(value)
                cell.fill = PatternFill("solid", fgColor=hl) if hl else \
                            PatternFill("solid", fgColor=p["alt" if alt else "base"])
            else:
                p = palette_map.get(col, ASSAY_PALETTES[0])
                cell.fill = PatternFill("solid", fgColor=p["alt" if alt else "base"])
        ws.row_dimensions[ri].height = 18

    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:{get_column_letter(len(columns))}1"

    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


# ── Streamlit UI ───────────────────────────────────────────────────────────────
st.set_page_config(
    page_title="LIAISON Results Converter",
    page_icon="🧬",
    layout="centered"
)

st.title("🧬 LIAISON Results Converter")
st.caption("Μετατροπή αποτελεσμάτων LIAISON XL σε Excel · pivot ανά SampleID")

st.divider()

uploaded = st.file_uploader("Επίλεξε αρχείο TXT από LIAISON XL", type=["txt"])

if uploaded:
    content = uploaded.read().decode("utf-8", errors="replace")
    df = parse_txt(content)

    if df.empty:
        st.error("Δεν βρέθηκαν δεδομένα στο αρχείο. Έλεγξε τη μορφή του.")
        st.stop()

    assays  = list(dict.fromkeys(df["Assay"].tolist()))
    all_ids = list(dict.fromkeys(df["SampleID"].tolist()))
    result  = pd.DataFrame({"SampleID": all_ids})

    for assay in assays:
        sub = df[df["Assay"] == assay][["SampleID","Concentration","QLabel"]].copy()
        sub = sub.drop_duplicates(subset="SampleID", keep="first")
        sub.columns = ["SampleID", assay, f"{assay} Label"]
        result = result.merge(sub, on="SampleID", how="left")

    result = result.fillna("")

    # ── στατιστικά ──
    col1, col2, col3 = st.columns(3)
    col1.metric("Δείγματα", len(result))
    col2.metric("Assays", len(assays))
    col3.metric("Γραμμές TXT", len(df))

    st.info(f"**Assays που βρέθηκαν:** {', '.join(assays)}")

    # ── preview ──
    with st.expander("👁️ Προεπισκόπηση αποτελεσμάτων", expanded=True):
        st.dataframe(result, use_container_width=True, hide_index=True)

    # ── download ──
    output_name = uploaded.name.replace(".txt", "_results.xlsx")
    excel_bytes = build_excel(result, assays)

    st.download_button(
        label="⬇️ Κατέβασε Excel",
        data=excel_bytes,
        file_name=output_name,
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        use_container_width=True,
        type="primary"
    )
else:
    st.info("⬆️ Ανέβασε ένα αρχείο TXT από το LIAISON XL για να ξεκινήσεις.")
    with st.expander("ℹ️ Πληροφορίες"):
        st.markdown("""
        **Τι κάνει η εφαρμογή:**
        - Διαβάζει την native εξαγωγή του LIAISON XL (`.txt`)
        - Ομαδοποιεί τα αποτελέσματα ανά **SampleID**
        - Αναγνωρίζει αυτόματα **όλα τα assays** του αρχείου
        - Αγνοεί Dil., RLU, Unit, Flag και κενές γραμμές
        - Βγάζει **Excel** με χρωματισμένο πίνακα (REACTIVE 🔴, POS 🟡)
        """)
