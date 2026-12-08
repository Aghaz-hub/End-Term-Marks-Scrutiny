"""
Faculty Marks Auto-Capture (vision-model version)
Upload photos of answer-sheet cover pages -> Claude reads name, roll no and the
handwritten marks table -> review/correct -> Excel with 2 tabs:
  Tab 1 "Question Totals": Name, Roll, Q1..Q10 totals, Grand Total (live formulas)
  Tab 2 "Flat Marks"     : Name, Roll, 1(a) ... 10(j) in one single line per student
"""
import base64, io, json, re, time
from concurrent.futures import ThreadPoolExecutor
from datetime import datetime

import pandas as pd
import streamlit as st
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from PIL import Image, ImageOps

try:
    import pillow_heif  # iPhone HEIC support (optional)
    pillow_heif.register_heif_opener()
except Exception:
    pass

try:
    from pdf2image import convert_from_bytes
    PDF_OK = True
except Exception:
    PDF_OK = False

QS = range(1, 11)
PARTS = "abcdefghij"
CELLS = [f"{q}{p}" for q in QS for p in PARTS]          # 1a, 1b, ... 10j
MAX_PAGES = 70
MAX_SIDE = 1800        # px, long side sent to the model (keeps mobile photos light)

PROMPT = """This is the cover page of a university end-semester answer booklet.
Read it and return ONLY a JSON object (no markdown, no commentary):
{
 "name": "<Name of Candidate, as written>",
 "roll": "<Roll No, as written, uppercase, no spaces>",
 "marks": {"1a": 5, "1c": 2, "2a": 5, ...},
 "uncertain": ["1a", "2c"],
 "written_total": <number written in 'Total Marks Obtained' or null>,
 "page_ok": true
}
Rules:
- The 'Marks Distribution' table has rows Q.No 1-10 and columns a-j (then Total). The examiner writes
  marks by hand (usually red ink). Put in "marks" ONLY the cells that contain a mark, keyed like "3a".
  Empty cells must be omitted. Marks are whole numbers or halves (e.g. 2.5).
- Ignore the printed 'Total' column per row; ignore the watermark.
- List in "uncertain" every cell, or the name/roll (use "name"/"roll"), you are not sure about
  (overwritten digits, 1 vs 7, 2 vs 5, smudges).
- Name and Roll are on the right-hand stub (Name of Candidate / Roll No); the left half only has subject details.
- If the page is not a cover page or is unreadable set "page_ok": false."""

# ---------------------------------------------------------------- image helpers
def prepare_image(data: bytes) -> bytes:
    """Fix mobile-camera rotation (EXIF), downscale, re-encode as JPEG."""
    img = Image.open(io.BytesIO(data))
    img = ImageOps.exif_transpose(img).convert("RGB")
    img.thumbnail((MAX_SIDE, MAX_SIDE), Image.LANCZOS)
    buf = io.BytesIO()
    img.save(buf, "JPEG", quality=88)
    return buf.getvalue()

def rotate_jpeg(jpg: bytes, deg: int) -> bytes:
    img = Image.open(io.BytesIO(jpg)).rotate(deg, expand=True)
    buf = io.BytesIO(); img.save(buf, "JPEG", quality=88)
    return buf.getvalue()

def expand_uploads(files):
    pages = []   # (name, jpeg_bytes)
    for f in files:
        data = f.getvalue()
        if f.name.lower().endswith(".pdf"):
            if not PDF_OK:
                st.error(f"PDF support missing, skipped {f.name}"); continue
            for i, pg in enumerate(convert_from_bytes(data, dpi=150), 1):
                b = io.BytesIO(); pg.convert("RGB").save(b, "JPEG", quality=88)
                pages.append((f"{f.name} p{i}", prepare_image(b.getvalue())))
        else:
            try:
                pages.append((f.name, prepare_image(data)))
            except Exception as e:
                st.error(f"Cannot open {f.name}: {e}")
    return pages

# ---------------------------------------------------------------- extraction
def get_client():
    import anthropic
    return anthropic.Anthropic(api_key=st.secrets["ANTHROPIC_API_KEY"], max_retries=3, timeout=90)

def ask_model(client, model, jpg: bytes) -> dict:
    msg = client.messages.create(
        model=model, max_tokens=1200,
        messages=[{"role": "user", "content": [
            {"type": "image", "source": {"type": "base64", "media_type": "image/jpeg",
                                         "data": base64.b64encode(jpg).decode()}},
            {"type": "text", "text": PROMPT}]}],
    )
    txt = "".join(b.text for b in msg.content if b.type == "text")
    m = re.search(r"\{.*\}", txt, re.S)
    return json.loads(m.group(0))

def read_page(client, model, name, jpg):
    row = {"File": name, "Name": "", "Roll": "", "Status": "ok", "Note": ""}
    row.update({c: None for c in CELLS})
    try:
        try:
            d = ask_model(client, model, jpg)
        except json.JSONDecodeError:
            d = ask_model(client, model, jpg)           # one more try
        if not d.get("page_ok", True):
            # maybe sideways/upside down: try the 3 other orientations
            for deg in (90, 180, 270):
                d2 = ask_model(client, model, rotate_jpeg(jpg, deg))
                if d2.get("page_ok", True):
                    d = d2; break
        row["Name"] = str(d.get("name") or "").strip().title()
        row["Roll"] = re.sub(r"\s+", "", str(d.get("roll") or "")).upper()
        for k, v in (d.get("marks") or {}).items():
            k = k.lower().replace("(", "").replace(")", "")
            if k in CELLS and v not in (None, ""):
                row[k] = float(v)
        unc = d.get("uncertain") or []
        wt = d.get("written_total")
        total = sum(v for c, v in row.items() if c in CELLS and v is not None)
        notes = []
        if unc: notes.append("check: " + ", ".join(map(str, unc)))
        if wt is not None and abs(float(wt) - total) > 0.01:
            notes.append(f"written total {wt} ≠ sum {total:g}")
        if not d.get("page_ok", True) or not row["Roll"]:
            notes.append("page unreadable / roll missing")
        if notes:
            row["Status"] = "review"; row["Note"] = " | ".join(notes)
    except Exception as e:
        row["Status"] = "error"; row["Note"] = f"{type(e).__name__}: {e}"[:200]
    return row

# ---------------------------------------------------------------- Excel
def create_excel(df: pd.DataFrame) -> bytes:
    wb = Workbook()
    hf = Font(bold=True, color="FFFFFF"); hfill = PatternFill("solid", fgColor="1F4E79")
    gfill = PatternFill("solid", fgColor="F5B7B1"); qfill = PatternFill("solid", fgColor="D5F5E3")
    thin = Side(style="thin"); box = Border(left=thin, right=thin, top=thin, bottom=thin)
    ctr = Alignment(horizontal="center", vertical="center")

    def head(ws, headers):
        for c, h in enumerate(headers, 1):
            x = ws.cell(row=1, column=c, value=h)
            x.font, x.fill, x.alignment, x.border = hf, hfill, ctr, box

    # ---- Tab 1: question totals (formulas read from Tab 2)
    ws1 = wb.active; ws1.title = "Question Totals"
    head(ws1, ["S.No", "Student Name", "Roll No"] + [f"Q{q}" for q in QS] + ["Grand Total"])
    # ---- Tab 2: flat marks
    ws2 = wb.create_sheet("Flat Marks")
    head(ws2, ["S.No", "Student Name", "Roll No"] + [f"{q}({p})" for q in QS for p in PARTS])

    for i, (_, s) in enumerate(df.iterrows(), 1):
        r = i + 1
        for ws in (ws1, ws2):
            ws.cell(row=r, column=1, value=i).alignment = ctr
            ws.cell(row=r, column=2, value=s["Name"])
            ws.cell(row=r, column=3, value=s["Roll"])
        for n, c in enumerate(CELLS):
            v = s[c]
            ws2.cell(row=r, column=4 + n, value=None if pd.isna(v) else float(v) if v % 1 else int(v)).alignment = ctr
        for q in QS:
            a = get_column_letter(4 + (q - 1) * 10); b = get_column_letter(4 + q * 10 - 1)
            x = ws1.cell(row=r, column=3 + q, value=f"=SUM('Flat Marks'!{a}{r}:{b}{r})")
            x.fill, x.alignment = qfill, ctr
        g = ws1.cell(row=r, column=14, value=f"=SUM(D{r}:M{r})")
        g.fill, g.font, g.alignment = gfill, Font(bold=True), ctr

    for ws, w in ((ws1, 7), (ws2, 6)):
        ws.column_dimensions["A"].width = 6; ws.column_dimensions["B"].width = 22
        ws.column_dimensions["C"].width = 18
        for c in range(4, ws.max_column + 1):
            ws.column_dimensions[get_column_letter(c)].width = w
        ws.freeze_panes = "D2"
    ws1.column_dimensions["N"].width = 12
    buf = io.BytesIO(); wb.save(buf)
    return buf.getvalue()

# ---------------------------------------------------------------- UI
def main():
    st.set_page_config(page_title="Auto Marks Capture", page_icon="📷", layout="wide")
    st.title("📷 Faculty Auto Marks Capture")
    st.caption("Photo of the cover page of each answer copy → Excel (Question Totals + Flat Marks)")
    st.session_state.setdefault("df", None)

    if "ANTHROPIC_API_KEY" not in st.secrets:
        st.error("Add ANTHROPIC_API_KEY in the app's Secrets (Streamlit Cloud → Settings → Secrets).")
        st.stop()
    model = st.secrets.get("ANTHROPIC_MODEL", "claude-sonnet-4-6")

    files = st.file_uploader("Upload cover-page photos / PDFs (max 70)", accept_multiple_files=True,
                             type=["jpg", "jpeg", "png", "webp", "heic", "pdf"])
    if files and st.button("🚀 Process All", type="primary", use_container_width=True):
        with st.spinner("Preparing images…"):
            pages = expand_uploads(files)
        if not pages: st.error("No usable pages."); st.stop()
        if len(pages) > MAX_PAGES: st.error(f"{len(pages)} pages; max is {MAX_PAGES}."); st.stop()
        client = get_client(); bar = st.progress(0.0, text="Reading…")
        rows = [None] * len(pages)
        with ThreadPoolExecutor(max_workers=4) as ex:
            futs = [ex.submit(read_page, client, model, n, j) for n, j in pages]
            for k, f in enumerate(futs):
                rows[k] = f.result(); bar.progress((k + 1) / len(futs), text=f"{k+1}/{len(futs)} done")
        st.session_state.df = pd.DataFrame(rows)
        st.rerun()

    df = st.session_state.df
    if df is None:
        st.info("Upload photos, then press Process All."); return

    c = st.columns(3)
    c[0].metric("Pages", len(df)); c[1].metric("Need review", int((df.Status == "review").sum()))
    c[2].metric("Errors", int((df.Status == "error").sum()))
    st.markdown("**Review / correct** (rows with ‘review’ or ‘error’ come first; edit any cell, add blanks as empty)")
    order = df.assign(_k=df.Status.map({"error": 0, "review": 1, "ok": 2})).sort_values("_k", kind="stable").drop(columns="_k")
    cfg = {"File": st.column_config.TextColumn(disabled=True), "Status": st.column_config.TextColumn(disabled=True),
           "Note": st.column_config.TextColumn(disabled=True, width="large")}
    for cl in CELLS: cfg[cl] = st.column_config.NumberColumn(cl, min_value=0, step=0.5, width="small")
    edited = st.data_editor(order, column_config=cfg, use_container_width=True, hide_index=True,
                            num_rows="fixed", key="editor")
    st.download_button("📥 Download Excel", create_excel(edited),
                       f"Class_Marks_{datetime.now():%Y%m%d_%H%M}.xlsx",
                       "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                       type="primary", use_container_width=True)
    if st.button("🔄 Start over"):
        st.session_state.df = None; st.rerun()

if __name__ == "__main__":
    main()
