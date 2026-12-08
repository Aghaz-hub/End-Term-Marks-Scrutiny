"""Faculty Auto Marks Capture - OFFLINE version (no API, no paid service).
Photo of cover page -> marks table found & straightened -> red-ink digits recognised on the server
-> you review -> Excel with 2 tabs (Question Totals / Flat Marks)."""
import io, re
from datetime import datetime

import numpy as np
import pandas as pd
import streamlit as st
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

import engine
from engine import CELLS, PARTS, QS

try:
    from pdf2image import convert_from_bytes
    PDF_OK = True
except Exception:
    PDF_OK = False

MAX_PAGES = 70

# ---------------------------------------------------------------- helpers
def read_class_list(f):
    """CSV/XLSX with roll + name columns -> [(roll, name)]"""
    try:
        df = pd.read_excel(f) if f.name.lower().endswith(("xlsx", "xls")) else pd.read_csv(f)
    except Exception as e:
        st.sidebar.error(f"Cannot read class list: {e}"); return []
    cols = {c: str(c).lower() for c in df.columns}
    roll = next((c for c, l in cols.items() if any(k in l for k in ("roll", "enrol", "regist", "univ"))), df.columns[0])
    name = next((c for c, l in cols.items() if "name" in l), df.columns[1] if len(df.columns) > 1 else df.columns[0])
    out = [(str(r).strip(), str(n).strip()) for r, n in zip(df[roll], df[name]) if str(r).strip() and str(r) != "nan"]
    return out

def expand_uploads(files):
    pages = []
    for f in files:
        data = f.getvalue()
        if f.name.lower().endswith(".pdf"):
            if not PDF_OK: st.error(f"PDF support missing – skipped {f.name}"); continue
            for i, pg in enumerate(convert_from_bytes(data, dpi=170), 1):
                b = io.BytesIO(); pg.convert("RGB").save(b, "JPEG", quality=90)
                pages.append((f"{f.name} p{i}", b.getvalue()))
        else:
            pages.append((f.name, data))
    return pages

def create_excel(students):
    wb = Workbook()
    hf = Font(bold=True, color="FFFFFF"); hfill = PatternFill("solid", fgColor="1F4E79")
    gfill = PatternFill("solid", fgColor="F5B7B1"); qfill = PatternFill("solid", fgColor="D5F5E3")
    thin = Side(style="thin"); box = Border(left=thin, right=thin, top=thin, bottom=thin)
    ctr = Alignment(horizontal="center", vertical="center")

    def head(ws, headers):
        for c, h in enumerate(headers, 1):
            x = ws.cell(row=1, column=c, value=h); x.font, x.fill, x.alignment, x.border = hf, hfill, ctr, box

    ws1 = wb.active; ws1.title = "Question Totals"
    head(ws1, ["S.No", "Student Name", "Roll No"] + [f"Q{q}" for q in QS] + ["Grand Total"])
    ws2 = wb.create_sheet("Flat Marks")
    head(ws2, ["S.No", "Student Name", "Roll No"] + [f"{q}({p})" for q in QS for p in PARTS])
    for i, s in enumerate(students, 1):
        r = i + 1
        for ws in (ws1, ws2):
            ws.cell(row=r, column=1, value=i).alignment = ctr
            ws.cell(row=r, column=2, value=s["name"]); ws.cell(row=r, column=3, value=s["roll"])
        for n, c in enumerate(CELLS):
            v = s["marks"].get(c)
            ws2.cell(row=r, column=4 + n, value=v).alignment = ctr
        for q in QS:
            a, b = get_column_letter(4 + (q - 1) * 10), get_column_letter(4 + q * 10 - 1)
            x = ws1.cell(row=r, column=3 + q, value=f"=SUM('Flat Marks'!{a}{r}:{b}{r})")
            x.fill, x.alignment = qfill, ctr
        g = ws1.cell(row=r, column=14, value=f"=SUM(D{r}:M{r})")
        g.fill, g.font, g.alignment = gfill, Font(bold=True), ctr
    for ws, w in ((ws1, 7), (ws2, 6)):
        ws.column_dimensions["A"].width = 6; ws.column_dimensions["B"].width = 24; ws.column_dimensions["C"].width = 18
        for c in range(4, ws.max_column + 1): ws.column_dimensions[get_column_letter(c)].width = w
        ws.freeze_panes = "D2"
    ws1.column_dimensions["N"].width = 12
    buf = io.BytesIO(); wb.save(buf); return buf.getvalue()

def total(s):
    return sum(v for v in s["marks"].values() if v is not None)

# ---------------------------------------------------------------- app
def main():
    st.set_page_config(page_title="Auto Marks Capture (offline)", page_icon="📷", layout="wide")
    ss = st.session_state
    ss.setdefault("res", None); ss.setdefault("class_list", []); ss.setdefault("checked", {})
    if "weights" in ss: engine.set_model(ss["weights"])          # model taught in this session

    with st.sidebar:
        st.title("📷 Auto Marks Capture")
        st.caption("Offline version – no API, no cloud AI")
        cl = st.file_uploader("Class list (optional, CSV/XLSX with Roll & Name)", type=["csv", "xlsx", "xls"])
        if cl is not None and not ss["class_list"]:
            ss["class_list"] = read_class_list(cl)
        if ss["class_list"]:
            st.success(f"{len(ss['class_list'])} students loaded – roll/name get matched automatically")
        by_order = st.checkbox("Photos are in the same order as the class list", value=False,
                               help="Photograph the copies in class-list order and upload them sorted by name/time: roll & name are then assigned by position.")
        ss["by_order"] = by_order
        st.markdown("**Photo tips**  \n• whole marks table in the frame  \n• phone flat above the sheet, good light, no shadow  \n• red pen digits, one mark per cell")

    st.title("Faculty Auto Marks Capture")
    files = st.file_uploader("Upload cover-page photos / PDFs (max 70)", accept_multiple_files=True,
                             type=["jpg", "jpeg", "png", "webp", "pdf"])
    if files and st.button("🚀 Process All", type="primary", use_container_width=True):
        pages = expand_uploads(files)
        if not pages: st.error("No usable pages."); st.stop()
        if len(pages) > MAX_PAGES: st.error(f"{len(pages)} pages – max is {MAX_PAGES}."); st.stop()
        bar = st.progress(0.0); res = []
        for k, (name, data) in enumerate(pages):
            bar.progress(k / len(pages), text=f"Reading {k+1}/{len(pages)}: {name}")
            o = engine.process_page(data, ss["class_list"]); o["file"] = name
            o["pred"] = dict(o["marks"]); res.append(o)
        if ss.get("by_order") and ss["class_list"]:
            for k, o in enumerate(res):
                if k < len(ss["class_list"]):
                    o["roll"], o["name"] = ss["class_list"][k]
                    o["notes"] = [n for n in o["notes"] if "roll/name" not in n]
                    o["status"] = "review" if o["notes"] else ("ok" if o["status"] != "error" else "error")
        bar.progress(1.0, text="Done"); ss["res"] = res; ss["checked"] = {}
        st.rerun()

    res = ss["res"]
    if not res:
        st.info("Upload photos and press **Process All**. The first run after a restart can take ~20 s to warm up."); return

    c = st.columns(4)
    c[0].metric("Pages", len(res)); c[1].metric("Need review", sum(r["status"] == "review" for r in res))
    c[2].metric("Failed", sum(r["status"] == "error" for r in res)); c[3].metric("Checked by you", sum(ss["checked"].values()))

    labels = [f"{'✅' if ss['checked'].get(i) else '⚠️' if r['status'] != 'ok' else '•'} {i+1}. {r['name'] or r['file']} ({r['roll'] or '—'})"
              for i, r in enumerate(res)]
    i = st.selectbox("Student / page", range(len(res)), format_func=lambda k: labels[k])
    r = res[i]
    left, right = st.columns([1, 1.15])
    with left:
        if r.get("preview"):
            st.image(r["preview"], caption="What the app read (orange = please check)", use_container_width=True)
        else:
            st.error("; ".join(r["notes"]))
    with right:
        cl = ss["class_list"]
        if cl:
            rolls = [x[0] for x in cl]; opts = [""] + rolls
            cur = r["roll"] if r["roll"] in rolls else ""
            sel = st.selectbox("Roll No", opts, index=opts.index(cur), key=f"roll{i}")
            if sel: r["roll"], r["name"] = sel, dict(cl)[sel]
        else:
            r["roll"] = st.text_input("Roll No", r["roll"], key=f"roll{i}").strip().upper()
        r["name"] = st.text_input("Name", r["name"], key=f"name{i}")
        if r["notes"]: st.warning(" · ".join(r["notes"]))
        grid = pd.DataFrame({p: [r["marks"].get(f"{q}{p}") for q in QS] for p in PARTS}, index=list(QS))
        grid.index.name = "Q"
        ed = st.data_editor(grid, key=f"grid{i}", use_container_width=True,
                            column_config={p: st.column_config.NumberColumn(p, min_value=0, step=0.5, width="small") for p in PARTS})
        for q in QS:
            for p in PARTS:
                v = ed.loc[q, p]
                r["marks"][f"{q}{p}"] = None if pd.isna(v) else (int(v) if float(v).is_integer() else float(v))
        st.metric("Grand total", f"{total(r):g}")
        ss["checked"][i] = st.checkbox("I have checked this student ✅", value=ss["checked"].get(i, False), key=f"chk{i}")

    st.markdown("---")
    a, b = st.columns(2)
    with a:
        st.download_button("📥 Download Excel (2 tabs)", create_excel(res),
                           f"Class_Marks_{datetime.now():%Y%m%d_%H%M}.xlsx",
                           "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                           type="primary", use_container_width=True)
    with b:
        if st.button("🧠 Teach the model from my checked students", use_container_width=True):
            X, y = [], []
            for k, s in enumerate(res):
                if not ss["checked"].get(k): continue
                for cell, vec in s.get("vecs", {}).items():
                    v = s["marks"].get(cell)
                    if v is not None and float(v).is_integer() and 0 <= v <= 9:
                        X.append(np.asarray(vec, np.float32)); y.append(int(v))
            if len(X) < 5: st.warning("Tick ‘I have checked this student’ on a few students first.")
            else:
                with st.spinner(f"Learning from {len(X)} digits…"):
                    ss["weights"] = engine.finetune(np.array(X), y)
                engine.set_model(ss["weights"])
                st.success("Done – the next batch you process uses the improved model.")
    if "weights" in ss:
        buf = io.BytesIO(); np.savez_compressed(buf, **ss["weights"])
        st.download_button("⬇️ Download improved digit_model.npz (put it in your repo to keep it)", buf.getvalue(), "digit_model.npz")
    if st.button("🔄 Clear & start over"):
        ss["res"] = None; ss["checked"] = {}; st.rerun()

if __name__ == "__main__":
    main()
