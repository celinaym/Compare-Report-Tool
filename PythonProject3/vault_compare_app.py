"""
vault_compare_app.py
--------------------
Streamlit UI for Vault Comparison highlighting.
Run:  streamlit run vault_compare_app.py
"""

import io
import re
import shutil
import tempfile
import xml.etree.ElementTree as ET

import streamlit as st
from openpyxl import load_workbook
from openpyxl.cell.text import InlineFont
from openpyxl.cell.rich_text import TextBlock, CellRichText
from openpyxl.styles import PatternFill, Font, Alignment
from openpyxl.utils import get_column_letter

# ── Page config ───────────────────────────────────────────────────────────────
st.set_page_config(
    page_title="Vault Comparison Highlighter",
    page_icon="🔍",
    layout="centered",
)

# ── Custom CSS ────────────────────────────────────────────────────────────────
st.markdown("""
<style>
@import url('https://fonts.googleapis.com/css2?family=IBM+Plex+Mono:wght@400;600&family=IBM+Plex+Sans:wght@300;400;600&display=swap');

html, body, [class*="css"] {
    font-family: 'IBM Plex Sans', sans-serif;
}

.stApp {
    background: #0f0f0f;
    color: #e8e8e8;
}

h1, h2, h3 {
    font-family: 'IBM Plex Mono', monospace !important;
}

/* Title */
.title-block {
    border-left: 3px solid #00ff88;
    padding: 12px 20px;
    margin-bottom: 32px;
    background: #161616;
}
.title-block h1 {
    font-size: 1.4rem;
    font-weight: 600;
    color: #00ff88;
    margin: 0;
    letter-spacing: -0.02em;
}
.title-block p {
    color: #666;
    font-size: 0.8rem;
    margin: 4px 0 0 0;
    font-family: 'IBM Plex Mono', monospace;
}

/* Upload area */
[data-testid="stFileUploader"] {
    background: #161616 !important;
    border: 1px dashed #333 !important;
    border-radius: 4px !important;
    padding: 8px !important;
}
[data-testid="stFileUploader"]:hover {
    border-color: #00ff88 !important;
}

/* Button */
.stButton > button {
    background: #00ff88 !important;
    color: #000 !important;
    font-family: 'IBM Plex Mono', monospace !important;
    font-weight: 600 !important;
    font-size: 0.85rem !important;
    border: none !important;
    border-radius: 2px !important;
    padding: 10px 28px !important;
    width: 100% !important;
    letter-spacing: 0.05em !important;
    transition: opacity 0.15s !important;
}
.stButton > button:hover {
    opacity: 0.85 !important;
}
.stButton > button:disabled {
    background: #2a2a2a !important;
    color: #555 !important;
}

/* Download button */
[data-testid="stDownloadButton"] > button {
    background: #161616 !important;
    color: #00ff88 !important;
    border: 1px solid #00ff88 !important;
    font-family: 'IBM Plex Mono', monospace !important;
    font-weight: 600 !important;
    font-size: 0.85rem !important;
    border-radius: 2px !important;
    padding: 10px 28px !important;
    width: 100% !important;
    letter-spacing: 0.05em !important;
}

/* Stats card */
.stat-grid {
    display: grid;
    grid-template-columns: repeat(4, 1fr);
    gap: 1px;
    background: #222;
    border: 1px solid #222;
    border-radius: 4px;
    overflow: hidden;
    margin: 16px 0;
}
.stat-item {
    background: #161616;
    padding: 14px 16px;
    text-align: center;
}
.stat-num {
    font-family: 'IBM Plex Mono', monospace;
    font-size: 1.6rem;
    font-weight: 600;
    line-height: 1;
    margin-bottom: 4px;
}
.stat-label {
    font-size: 0.68rem;
    color: #666;
    text-transform: uppercase;
    letter-spacing: 0.08em;
}

/* Sheet section */
.sheet-header {
    font-family: 'IBM Plex Mono', monospace;
    font-size: 0.75rem;
    color: #555;
    border-bottom: 1px solid #222;
    padding-bottom: 6px;
    margin: 24px 0 12px 0;
    letter-spacing: 0.1em;
    text-transform: uppercase;
}

/* Progress */
.stProgress > div > div {
    background: #00ff88 !important;
}

/* Expander */
[data-testid="stExpander"] {
    background: #161616 !important;
    border: 1px solid #222 !important;
    border-radius: 4px !important;
}
</style>
""", unsafe_allow_html=True)

# ── Core logic (same as vault_compare.py) ────────────────────────────────────

FONT_ADDED     = InlineFont(color="007A33", b=True)
FONT_REMOVED   = InlineFont(color="CC0000", b=True)
FONT_UNCHANGED = InlineFont(color="000000")
FONT_NOTE      = InlineFont(color="888888", i=True)

FILL_IDENTICAL = PatternFill("solid", fgColor="EAF4FB")
FILL_ORDER     = PatternFill("solid", fgColor="FFF2CC")
FILL_DIFF      = PatternFill("solid", fgColor="FFE0E0")
FILL_HDR_SRC   = PatternFill("solid", fgColor="B6D7A8")
FILL_HDR_TGT   = PatternFill("solid", fgColor="F9CB9C")
FILL_DIFF_SRC  = PatternFill("solid", fgColor="D9EAD3")
FILL_DIFF_TGT  = PatternFill("solid", fgColor="FCE5CD")

SRC_HEADER = "Source Vault Value"
TGT_HEADER = "Target Vault Value"


def _tag_label(el) -> str:
    tag = el.tag.split('}', 1)[1] if '}' in el.tag else el.tag
    name = el.attrib.get('name') or el.attrib.get('value') or el.attrib.get('type') or ''
    return f'{tag}[{name}]' if name else tag


def _flatten_to_leaf_paths(el, parent_path: str = '') -> list[str]:
    label = _tag_label(el)
    cur_path = f'{parent_path}/{label}' if parent_path else label
    children = list(el)
    if not children:
        attrs = ','.join(f'{k}={el.attrib[k]}' for k in sorted(el.attrib))
        leaf = f'{cur_path}({attrs})' if attrs else cur_path
        return [leaf]
    results = []
    for child in children:
        results.extend(_flatten_to_leaf_paths(child, cur_path))
    return results


def parse_xml_items(value: str) -> list[str]:
    v = value.replace('""', '"')
    clean = re.sub(r'<\?xml[^>]+\?>', '', v).strip()
    if not clean:
        return [value]
    try:
        root = ET.fromstring(clean)
    except ET.ParseError:
        return [value]
    results = []
    for child in root:
        results.extend(_flatten_to_leaf_paths(child, ''))
    return results if results else [value]


def detect_delimiter(value: str) -> str:
    v = value.strip()
    if v.startswith("<?xml") or (v.startswith("<") and "</" in v):
        return "xml"
    if ";\n" in v or "; \n" in v:
        return "semicolon"
    if "," in v:
        return "comma"
    return "single"


def parse_items(value) -> list[str]:
    if value is None or str(value).strip() == "":
        return []
    v = str(value).strip()
    delim = detect_delimiter(v)
    if delim == "xml":
        return parse_xml_items(v)
    if delim == "single":
        return [v]
    if delim == "semicolon":
        return [x.strip() for x in v.split(";") if x.strip()]
    return [x.strip() for x in v.split(",") if x.strip()]


def compute_diff(src_value, tgt_value) -> dict:
    src_items = parse_items(src_value)
    tgt_items = parse_items(tgt_value)
    src_set = set(src_items)
    tgt_set = set(tgt_items)
    only_in_src = sorted(src_set - tgt_set)
    only_in_tgt = sorted(tgt_set - src_set)
    if src_items == tgt_items:
        diff_type = "identical"
    elif src_set == tgt_set:
        diff_type = "order_only"
    elif not src_items or not tgt_items:
        diff_type = "one_empty"
    else:
        diff_type = "different"
    return {
        "diff_type": diff_type,
        "src_items": src_items,
        "tgt_items": tgt_items,
        "only_in_src": only_in_src,
        "only_in_tgt": only_in_tgt,
    }


def build_rich_value_cell(own_items, unique_set) -> CellRichText:
    blocks = []
    for i, item in enumerate(own_items):
        sep = "\n" if i < len(own_items) - 1 else ""
        font = FONT_ADDED if item in unique_set else FONT_UNCHANGED
        blocks.append(TextBlock(font, f"{item}{sep}"))
    return CellRichText(*blocks) if blocks else CellRichText(TextBlock(FONT_NOTE, "(empty)"))


def write_plain_header(ws, row, col, label, fill):
    cell = ws.cell(row=row, column=col)
    cell.value = label
    cell.font = Font(bold=True, size=10)
    cell.fill = fill
    cell.alignment = Alignment(wrap_text=True, vertical="center", horizontal="center")


def write_diff_summary(ws, row, col, added, removed, diff_type, fill):
    cell = ws.cell(row=row, column=col)
    if diff_type == "identical":
        cell.value = "✅ Identical"
    elif diff_type == "order_only":
        cell.value = "⚠️ Order difference only\n(same items, different sequence)"
    else:
        parts = []
        if added:
            parts.append("➕ Added:\n" + "\n".join(f"  • {x}" for x in added))
        if removed:
            parts.append("➖ Removed:\n" + "\n".join(f"  • {x}" for x in removed))
        cell.value = "\n\n".join(parts) if parts else ""
    if fill and cell.value:
        cell.fill = fill
    cell.alignment = Alignment(wrap_text=True, vertical="top")
    cell.font = Font(size=9)


def process_sheet(ws) -> dict | None:
    stats = {"total": 0, "identical": 0, "order_only": 0,
             "different": 0, "one_empty": 0, "skipped": 0}
    header_row = src_col = tgt_col = None
    for row in ws.iter_rows():
        for cell in row:
            if cell.value == SRC_HEADER:
                header_row = cell.row
                src_col = cell.column
            if cell.value == TGT_HEADER:
                tgt_col = cell.column
        if header_row:
            break
    if not header_row or not src_col or not tgt_col:
        return None

    col_src_diff = tgt_col + 1
    col_tgt_diff = tgt_col + 2
    write_plain_header(ws, header_row, col_src_diff,
                       "Source Vault Diff\n(➕ Added in Src | ➖ Removed from Src)", FILL_HDR_SRC)
    write_plain_header(ws, header_row, col_tgt_diff,
                       "Target Vault Diff\n(➕ Added in Tgt | ➖ Removed from Tgt)", FILL_HDR_TGT)
    for col in [src_col, tgt_col]:
        ws.column_dimensions[get_column_letter(col)].width = 60
    for col in [col_src_diff, col_tgt_diff]:
        ws.column_dimensions[get_column_letter(col)].width = 50
    ws.row_dimensions[header_row].height = 36

    for row_idx in range(header_row + 1, ws.max_row + 1):
        src_cell = ws.cell(row=row_idx, column=src_col)
        tgt_cell = ws.cell(row=row_idx, column=tgt_col)
        src_val = src_cell.value
        tgt_val = tgt_cell.value
        both_empty = (src_val is None or str(src_val).strip() == "") and \
                     (tgt_val is None or str(tgt_val).strip() == "")
        if both_empty:
            stats["skipped"] += 1
            continue
        stats["total"] += 1
        diff = compute_diff(src_val, tgt_val)
        diff_type = diff["diff_type"]
        only_in_src = diff["only_in_src"]
        only_in_tgt = diff["only_in_tgt"]
        stats[diff_type] += 1

        if diff_type in ("different", "one_empty"):
            src_cell.value = build_rich_value_cell(diff["src_items"], set(only_in_src))
            src_cell.fill = FILL_DIFF
            tgt_cell.value = build_rich_value_cell(diff["tgt_items"], set(only_in_tgt))
            tgt_cell.fill = FILL_DIFF
        elif diff_type == "order_only":
            src_cell.fill = FILL_ORDER
            tgt_cell.fill = FILL_ORDER
        else:
            src_cell.fill = FILL_IDENTICAL
            tgt_cell.fill = FILL_IDENTICAL

        src_cell.alignment = Alignment(wrap_text=True, vertical="top")
        tgt_cell.alignment = Alignment(wrap_text=True, vertical="top")
        write_diff_summary(ws, row_idx, col_src_diff,
                           added=only_in_src, removed=only_in_tgt,
                           diff_type=diff_type,
                           fill=FILL_DIFF_SRC if (only_in_src or only_in_tgt) else None)
        write_diff_summary(ws, row_idx, col_tgt_diff,
                           added=only_in_tgt, removed=only_in_src,
                           diff_type=diff_type,
                           fill=FILL_DIFF_TGT if (only_in_src or only_in_tgt) else None)
        max_lines = max(len(diff["src_items"]), len(diff["tgt_items"]), 1)
        ws.row_dimensions[row_idx].height = min(max_lines * 14, 200)

    return stats


def run_comparison(file_bytes: bytes) -> tuple[bytes, dict]:
    """Run comparison on uploaded file bytes, return output bytes + all stats."""
    with tempfile.NamedTemporaryFile(suffix=".xlsx", delete=False) as tmp:
        tmp.write(file_bytes)
        tmp_path = tmp.name

    wb = load_workbook(tmp_path)
    all_stats = {}

    for sheet_name in wb.sheetnames:
        ws = wb[sheet_name]
        result = process_sheet(ws)
        if result is not None:
            all_stats[sheet_name] = result

    out_buf = io.BytesIO()
    wb.save(out_buf)
    out_buf.seek(0)
    return out_buf.read(), all_stats


# ── UI ────────────────────────────────────────────────────────────────────────

st.markdown("""
<div class="title-block">
  <h1>⬡ VAULT COMPARISON HIGHLIGHTER</h1>
  <p>source vault value · target vault value · diff analysis</p>
</div>
""", unsafe_allow_html=True)

uploaded = st.file_uploader(
    "Drop your Vault Comparison xlsx here",
    type=["xlsx"],
    label_visibility="collapsed",
)

if uploaded:
    st.markdown(f"""
    <div style="font-family:'IBM Plex Mono',monospace; font-size:0.75rem;
                color:#555; margin:8px 0 20px 0;">
        📄 {uploaded.name} &nbsp;·&nbsp;
        {uploaded.size / 1024:.1f} KB
    </div>
    """, unsafe_allow_html=True)

run_btn = st.button("▶ RUN COMPARISON", disabled=not uploaded)

if run_btn and uploaded:
    with st.spinner(""):
        progress = st.progress(0, text="Reading workbook…")
        file_bytes = uploaded.read()
        progress.progress(30, text="Processing sheets…")
        output_bytes, all_stats = run_comparison(file_bytes)
        progress.progress(100, text="Done.")
        progress.empty()

    # ── Results ──────────────────────────────────────────────────────────────
    if not all_stats:
        st.warning("No sheets with 'Source Vault Value' / 'Target Vault Value' columns found.")
    else:
        # Aggregate totals
        totals = {"total": 0, "identical": 0, "order_only": 0,
                  "different": 0, "one_empty": 0}
        for s in all_stats.values():
            for k in totals:
                totals[k] += s[k]

        st.markdown(f"""
        <div class="stat-grid">
          <div class="stat-item">
            <div class="stat-num" style="color:#e8e8e8">{totals['total']}</div>
            <div class="stat-label">Total rows</div>
          </div>
          <div class="stat-item">
            <div class="stat-num" style="color:#ff4444">{totals['different']}</div>
            <div class="stat-label">🔴 Different</div>
          </div>
          <div class="stat-item">
            <div class="stat-num" style="color:#ffaa00">{totals['order_only']}</div>
            <div class="stat-label">⚠️ Order only</div>
          </div>
          <div class="stat-item">
            <div class="stat-num" style="color:#00ff88">{totals['identical']}</div>
            <div class="stat-label">✅ Identical</div>
          </div>
        </div>
        """, unsafe_allow_html=True)

        # Per-sheet breakdown
        st.markdown('<div class="sheet-header">per-sheet breakdown</div>', unsafe_allow_html=True)
        for sheet_name, s in all_stats.items():
            with st.expander(f"📋  {sheet_name}  —  {s['different']} diffs / {s['total']} rows"):
                c1, c2, c3, c4 = st.columns(4)
                c1.metric("Total", s['total'])
                c2.metric("🔴 Different", s['different'])
                c3.metric("⚠️ Order", s['order_only'])
                c4.metric("✅ Identical", s['identical'])

        # Download
        st.markdown("<div style='height:24px'></div>", unsafe_allow_html=True)
        out_name = uploaded.name.replace(".xlsx", "_highlighted.xlsx")
        st.download_button(
            label="⬇ DOWNLOAD HIGHLIGHTED XLSX",
            data=output_bytes,
            file_name=out_name,
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )