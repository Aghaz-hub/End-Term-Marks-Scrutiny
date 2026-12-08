"""
Faculty Marks Capture – Mobile Photo Friendly
==============================================
Upload answer-sheet cover photos (phone camera OK).
App tries OCR (with red-ink enhancement). Faculty reviews
the photo side-by-side and corrects marks in one click.
Exports Excel with auto-sum formulas.
"""

import streamlit as st
import pandas as pd
from PIL import Image, ImageEnhance, ImageFilter, ImageOps, ImageDraw
import numpy as np
import pytesseract
import re
import io
import hashlib
from datetime import datetime
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, Border, Side, PatternFill
from openpyxl.utils import get_column_letter

st.set_page_config(
    page_title="Faculty Marks Capture",
    page_icon="📷",
    layout="wide",
    initial_sidebar_state="expanded",
)

if "results" not in st.session_state:
    st.session_state.results = []
if "processed" not in st.session_state:
    st.session_state.processed = False


# ------------------------------------------------------------------
# Image helpers – red-ink enhancement for handwritten marks
# ------------------------------------------------------------------
def enhance_red_ink(img: Image.Image) -> Image.Image:
    """Isolate reddish pen strokes and boost contrast for OCR."""
    rgb = img.convert("RGB")
    arr = np.array(rgb).astype(np.int16)
    r, g, b = arr[:, :, 0], arr[:, :, 1], arr[:, :, 2]
    # Red ink: R much higher than G and B
    red_score = (r - g) + (r - b)
    mask = (red_score > 40) & (r > 60)
    out = np.ones_like(arr) * 255
    out[mask] = 0  # black strokes on white
    result = Image.fromarray(out.astype(np.uint8))
    result = result.convert("L")
    result = ImageOps.autocontrast(result, cutoff=1)
    result = result.filter(ImageFilter.MedianFilter(size=3))
    result = ImageEnhance.Contrast(result).enhance(2.0)
    return result


def preprocess_general(img: Image.Image) -> Image.Image:
    img = img.convert("L")
    img = ImageOps.autocontrast(img, cutoff=2)
    img = ImageEnhance.Contrast(img).enhance(1.8)
    img = img.filter(ImageFilter.SHARPEN)
    return img


def ocr_text(img: Image.Image, config: str = "--psm 6") -> str:
    try:
        return pytesseract.image_to_string(img, config=config)
    except Exception:
        return ""


def extract_name_roll(text: str):
    name, roll = "", ""
    text_clean = text.replace("|", " ").replace("_", " ")
    name_pats = [
        r"(?:Name of Candidate|Name of Student|Candidate|Student Name)[:\s\.]*([A-Za-z][A-Za-z\s]{1,28})",
        r"Name[:\s\.]+([A-Za-z][A-Za-z\s]{2,28})",
    ]
    for pat in name_pats:
        m = re.search(pat, text_clean, re.I)
        if m:
            candidate = re.sub(r"[^A-Za-z\s]", "", m.group(1)).strip()
            if 2 < len(candidate) < 30:
                name = candidate.title()
                break
    roll_pats = [
        r"(?:Roll\s*No|Roll\s*Number|Roll)[:\s\.]*([0-9A-Za-z]{6,18})",
        r"(2[Kk]\d{2}[A-Za-z]{2,8}\d{3,6})",
        r"(\d{2}[A-Za-z]{2,8}\d{3,6})",
    ]
    for pat in roll_pats:
        m = re.search(pat, text_clean, re.I)
        if m:
            roll = re.sub(r"\s+", "", m.group(1)).upper()
            break
    return name, roll


def empty_student(filename=""):
    d = {
        "filename": filename,
        "name": "",
        "roll": "",
        "status": "manual",
        "source": "photo",
        "grand_total": 0,
    }
    for q in range(1, 11):
        for p in "abcdefghij":
            d[f"q{q}{p}"] = None
        d[f"q{q}_total"] = 0
    return d


def calc_totals(s: dict) -> dict:
    grand = 0
    for q in range(1, 11):
        total = 0
        for p in "abcdefghij":
            v = s.get(f"q{q}{p}")
            if v is not None:
                try:
                    total += int(v)
                except Exception:
                    pass
        s[f"q{q}_total"] = total
        grand += total
    s["grand_total"] = grand
    return s


def process_image(file_bytes: bytes, filename: str) -> dict:
    """Best-effort OCR + always return editable structure."""
    student = empty_student(filename)
    try:
        img = Image.open(io.BytesIO(file_bytes)).convert("RGB")
        # OCR on full page + red-enhanced version
        full_p = preprocess_general(img)
        red_p = enhance_red_ink(img)
        text = (
            ocr_text(full_p, "--psm 4")
            + "\n"
            + ocr_text(full_p, "--psm 6")
            + "\n"
            + ocr_text(red_p, "--psm 6")
        )
        name, roll = extract_name_roll(text)
        student["name"] = name
        student["roll"] = roll
        student["raw_text"] = text[:2000]

        # Try to find "Total Marks Obtained" number
        m = re.search(
            r"(?:Total Marks Obtained|Marks Obtained)[:\s]*(\d{1,3})",
            text,
            re.I,
        )
        if m:
            student["ocr_grand_hint"] = int(m.group(1))

        if name or roll:
            student["status"] = "partial_ocr"
        else:
            student["status"] = "manual"
    except Exception as e:
        student["status"] = "error"
        student["raw_text"] = str(e)
    return calc_totals(student)


# ------------------------------------------------------------------
# Excel export
# ------------------------------------------------------------------
def create_excel(students: list) -> bytes:
    wb = Workbook()
    header_font = Font(name="Arial", bold=True, color="FFFFFF", size=11)
    header_fill = PatternFill("solid", fgColor="1F4E79")
    green_fill = PatternFill("solid", fgColor="D5F5E3")
    grand_fill = PatternFill("solid", fgColor="F5B7B1")
    yellow_fill = PatternFill("solid", fgColor="FCF3CF")
    thin = Border(
        left=Side(style="thin"),
        right=Side(style="thin"),
        top=Side(style="thin"),
        bottom=Side(style="thin"),
    )
    center = Alignment(horizontal="center", vertical="center")

    # Summary
    ws = wb.active
    ws.title = "Summary"
    for col, h in enumerate(
        ["S.No", "Student Name", "Roll Number", "Grand Total", "Status", "Filename"], 1
    ):
        cell = ws.cell(row=1, column=col, value=h)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = center
        cell.border = thin
    for i, s in enumerate(students, 1):
        r = i + 1
        ws.cell(row=r, column=1, value=i).border = thin
        ws.cell(row=r, column=2, value=s.get("name", "")).border = thin
        ws.cell(row=r, column=3, value=s.get("roll", "")).border = thin
        cell = ws.cell(row=r, column=4, value=s.get("grand_total", 0))
        cell.fill = grand_fill
        cell.border = thin
        cell.alignment = center
        cell.font = Font(bold=True)
        ws.cell(row=r, column=5, value=s.get("status", "")).border = thin
        ws.cell(row=r, column=6, value=s.get("filename", "")).border = thin
    ws.column_dimensions["A"].width = 6
    ws.column_dimensions["B"].width = 20
    ws.column_dimensions["C"].width = 18
    ws.column_dimensions["D"].width = 12
    ws.column_dimensions["E"].width = 14
    ws.column_dimensions["F"].width = 28

    # Flat sheet
    ws2 = wb.create_sheet("Student Marks (Flat)")
    flat_headers = ["S.No", "Student Name", "Roll Number"]
    for q in range(1, 11):
        for p in "abcdefghij":
            flat_headers.append(f"{q}({p})")
        flat_headers.append(f"Q{q} Total")
    flat_headers.append("Grand Total")
    for col, h in enumerate(flat_headers, 1):
        cell = ws2.cell(row=1, column=col, value=h)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = center
        cell.border = thin

    for i, s in enumerate(students, 1):
        r = i + 1
        col = 1
        ws2.cell(row=r, column=col, value=i).border = thin
        col += 1
        ws2.cell(row=r, column=col, value=s.get("name", "")).border = thin
        col += 1
        ws2.cell(row=r, column=col, value=s.get("roll", "")).border = thin
        col += 1
        for q in range(1, 11):
            part_start = col
            for p in "abcdefghij":
                val = s.get(f"q{q}{p}")
                cell = ws2.cell(row=r, column=col, value=val if val is not None else "")
                cell.border = thin
                cell.alignment = center
                if val is not None:
                    cell.fill = yellow_fill
                col += 1
            cell = ws2.cell(
                row=r,
                column=col,
                value=f"=SUM({get_column_letter(part_start)}{r}:{get_column_letter(col-1)}{r})",
            )
            cell.fill = green_fill
            cell.border = thin
            cell.alignment = center
            col += 1
        total_cols = []
        c = 4
        for q in range(1, 11):
            total_cols.append(get_column_letter(c + 10))
            c += 11
        cell = ws2.cell(
            row=r, column=col, value="=" + "+".join(f"{tc}{r}" for tc in total_cols)
        )
        cell.fill = grand_fill
        cell.border = thin
        cell.alignment = center
        cell.font = Font(bold=True)

    ws2.column_dimensions["A"].width = 6
    ws2.column_dimensions["B"].width = 18
    ws2.column_dimensions["C"].width = 16
    for col in range(4, len(flat_headers) + 1):
        ws2.column_dimensions[get_column_letter(col)].width = 7
    ws2.freeze_panes = "A2"

    # Q-wise detail sheets (one block per student)
    ws3 = wb.create_sheet("Detailed Marks (Q-wise)")
    ws3["A1"] = "One row per question – matches answer-sheet layout"
    ws3["A1"].font = Font(bold=True, size=12, color="1F4E79")
    row = 3
    part_headers = ["Q.No", "a", "b", "c", "d", "e", "f", "g", "h", "i", "j", "Total"]
    for s in students:
        ws3.merge_cells(start_row=row, start_column=1, end_row=row, end_column=12)
        cell = ws3.cell(
            row=row,
            column=1,
            value=f"Student: {s.get('name','')}  |  Roll: {s.get('roll','')}  |  File: {s.get('filename','')}",
        )
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="2E86AB")
        row += 1
        for col, h in enumerate(part_headers, 1):
            cell = ws3.cell(row=row, column=col, value=h)
            cell.font = header_font
            cell.fill = header_fill
            cell.alignment = center
            cell.border = thin
        row += 1
        first_q = row
        for q in range(1, 11):
            ws3.cell(row=row, column=1, value=q).border = thin
            ws3.cell(row=row, column=1).alignment = center
            ws3.cell(row=row, column=1).font = Font(bold=True)
            for p_idx, p in enumerate("abcdefghij", 2):
                val = s.get(f"q{q}{p}")
                cell = ws3.cell(row=row, column=p_idx, value=val if val is not None else "")
                cell.border = thin
                cell.alignment = center
                if val is not None:
                    cell.fill = yellow_fill
            cell = ws3.cell(row=row, column=12, value=f"=SUM(B{row}:K{row})")
            cell.fill = green_fill
            cell.border = thin
            cell.alignment = center
            row += 1
        ws3.merge_cells(start_row=row, start_column=1, end_row=row, end_column=11)
        cell = ws3.cell(row=row, column=1, value="GRAND TOTAL")
        cell.font = Font(bold=True)
        cell.alignment = Alignment(horizontal="right")
        cell.fill = grand_fill
        cell.border = thin
        cell = ws3.cell(row=row, column=12, value=f"=SUM(L{first_q}:L{row-1})")
        cell.font = Font(bold=True, size=12)
        cell.fill = grand_fill
        cell.border = thin
        cell.alignment = center
        row += 2

    ws3.column_dimensions["A"].width = 10
    for col in range(2, 12):
        ws3.column_dimensions[get_column_letter(col)].width = 6
    ws3.column_dimensions["L"].width = 10

    ws4 = wb.create_sheet("Info")
    ws4["A1"] = "Faculty Marks Capture – Mobile Photo Friendly"
    ws4["A2"] = f"Generated: {datetime.now().strftime('%Y-%m-%d %H:%M')}"
    ws4["A3"] = f"Students: {len(students)}"
    ws4["A5"] = "Yellow = marks | Green = Q total (formula) | Red = Grand Total (formula)"
    ws4["A6"] = "OCR is best-effort on phone photos of red handwriting – always review."

    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return buf.getvalue()


# ------------------------------------------------------------------
# Sidebar
# ------------------------------------------------------------------
with st.sidebar:
    st.title("📷 Faculty Marks Capture")
    st.markdown("---")
    st.markdown(
        """
**How to use (phone photos OK)**

1. Upload cover-page photos (or PDF)
2. App tries to read **Name & Roll**
3. **Look at the photo** on the left
4. Enter / correct marks on the right  
   (yellow cells – totals calculate automatically)
5. Click **Save this student**
6. Next photo… then **Download Excel**

**Tips for better photos**
- Fill the frame with the marks table
- Avoid heavy shadow
- Keep sheet flat
- Red pen is OK – app enhances red ink
        """
    )
    st.markdown("---")
    st.warning(
        "Handwritten marks on phone photos are hard for OCR. "
        "The app helps with Name/Roll and shows the photo so you can enter marks quickly."
    )


# ------------------------------------------------------------------
# Main
# ------------------------------------------------------------------
st.title("Faculty Marks Capture – Mobile Photo Friendly")
st.caption(
    "Upload answer-sheet cover photos from your phone. "
    "Review the image and enter marks side-by-side. Excel auto-sums everything."
)

uploaded = st.file_uploader(
    "Upload cover-page photos (JPG/PNG) or PDF – multiple files OK",
    type=["jpg", "jpeg", "png", "webp", "pdf"],
    accept_multiple_files=True,
)

# PDF support
def expand_files(files):
    pages = []
    for f in files:
        data = f.read()
        name = f.name
        if name.lower().endswith(".pdf"):
            try:
                from pdf2image import convert_from_bytes
                pil_pages = convert_from_bytes(data, dpi=200)
                for i, page in enumerate(pil_pages, 1):
                    buf = io.BytesIO()
                    page.convert("RGB").save(buf, format="JPEG", quality=90)
                    pages.append((buf.getvalue(), f"{name} – page {i}"))
            except Exception as e:
                st.error(f"PDF error ({name}): {e}")
        else:
            pages.append((data, name))
    return pages


if uploaded:
    st.success(f"{len(uploaded)} file(s) selected")
    if st.button("🚀 Process photos – extract Name/Roll & open entry form", type="primary", use_container_width=True):
        pages = expand_files(uploaded)
        if len(pages) > 70:
            st.error("Maximum 70 pages.")
        else:
            results = []
            progress = st.progress(0, text="Starting…")
            for idx, (data, name) in enumerate(pages):
                progress.progress(idx / len(pages), text=f"{idx+1}/{len(pages)}: {name}")
                results.append(process_image(data, name))
                # Keep image bytes for display
                results[-1]["_image_bytes"] = data
            progress.progress(1.0, text="Done")
            st.session_state.results = results
            st.session_state.processed = True
            st.session_state.current_idx = 0
            st.rerun()


# ------------------------------------------------------------------
# Review & enter marks (side-by-side)
# ------------------------------------------------------------------
if st.session_state.processed and st.session_state.results:
    results = st.session_state.results
    n = len(results)
    idx = st.session_state.get("current_idx", 0)
    idx = max(0, min(idx, n - 1))
    st.session_state.current_idx = idx

    st.markdown("---")
    st.subheader(f"Student {idx + 1} of {n}")

    # Navigation
    nav1, nav2, nav3 = st.columns([1, 2, 1])
    with nav1:
        if st.button("← Previous", disabled=(idx == 0), use_container_width=True):
            st.session_state.current_idx = idx - 1
            st.rerun()
    with nav3:
        if st.button("Next →", disabled=(idx >= n - 1), use_container_width=True):
            st.session_state.current_idx = idx + 1
            st.rerun()
    with nav2:
        st.markdown(f"**File:** `{results[idx].get('filename', '')}`")

    s = results[idx]
    left, right = st.columns([1.1, 1])

    with left:
        st.markdown("**Photo (check marks here)**")
        img_bytes = s.get("_image_bytes")
        if img_bytes:
            try:
                img = Image.open(io.BytesIO(img_bytes))
                st.image(img, use_container_width=True)
            except Exception:
                st.warning("Could not display image")
        else:
            st.info("No image preview")

    with right:
        st.markdown("**Enter / correct marks**")
        name = st.text_input("Student Name", value=s.get("name") or "", key=f"name_{idx}")
        roll = st.text_input("Roll Number", value=s.get("roll") or "", key=f"roll_{idx}")

        st.markdown("**Question marks** (leave blank if not attempted)")
        # Compact grid: Q1–Q10, parts a b c mainly + more if needed
        new_marks = {}
        for q in range(1, 11):
            cols = st.columns([0.6] + [1] * 5)
            cols[0].markdown(f"**Q{q}**")
            for i, p in enumerate("abcde"):
                default = s.get(f"q{q}{p}")
                val = cols[i + 1].number_input(
                    f"{p}",
                    min_value=0,
                    max_value=20,
                    value=int(default) if default is not None else 0,
                    key=f"m_{idx}_{q}{p}",
                    label_visibility="collapsed",
                )
                # Store 0 as None if user left at 0 and original was None? 
                # Better: treat 0 as valid mark
                new_marks[f"q{q}{p}"] = val if val > 0 or default is not None else None
                if val == 0 and default is None:
                    new_marks[f"q{q}{p}"] = None
                elif val >= 0:
                    new_marks[f"q{q}{p}"] = val

        # Live total
        live_total = 0
        for q in range(1, 11):
            for p in "abcde":
                v = new_marks.get(f"q{q}{p}")
                if v is not None:
                    live_total += int(v)
        st.metric("Grand Total (auto)", live_total)

        if st.button("💾 Save this student", type="primary", use_container_width=True, key=f"save_{idx}"):
            s["name"] = name.strip()
            s["roll"] = roll.strip().upper()
            for k, v in new_marks.items():
                s[k] = v
            # clear other parts
            for q in range(1, 11):
                for p in "fghij":
                    if f"q{q}{p}" not in new_marks:
                        s[f"q{q}{p}"] = s.get(f"q{q}{p}")
            s = calc_totals(s)
            s["status"] = "saved"
            results[idx] = s
            st.session_state.results = results
            st.success(f"Saved **{s['name'] or 'student'}** — Total **{s['grand_total']}**")
            if idx < n - 1:
                st.session_state.current_idx = idx + 1
            st.rerun()

    # Overview table
    st.markdown("---")
    st.subheader("All students (overview)")
    rows = []
    for i, r in enumerate(results):
        rows.append(
            {
                "#": i + 1,
                "Name": r.get("name", ""),
                "Roll": r.get("roll", ""),
                "Total": r.get("grand_total", 0),
                "Status": r.get("status", ""),
                "File": r.get("filename", ""),
            }
        )
    st.dataframe(pd.DataFrame(rows), use_container_width=True, hide_index=True)

    # Download – use current session results (without image bytes)
    export_list = []
    for r in results:
        e = {k: v for k, v in r.items() if k != "_image_bytes" and k != "raw_text"}
        export_list.append(calc_totals(e))

    excel_bytes = create_excel(export_list)
    st.download_button(
        "📥 Download Excel (Summary + Flat + Q-wise)",
        data=excel_bytes,
        file_name=f"Marks_{datetime.now().strftime('%Y%m%d_%H%M')}.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        type="primary",
        use_container_width=True,
    )

    if st.button("🔄 Clear all & start over"):
        st.session_state.results = []
        st.session_state.processed = False
        st.session_state.current_idx = 0
        st.rerun()

else:
    st.info(
        "Upload phone photos of the **cover page** (marks table + name/roll), "
        "then click **Process photos**."
    )

st.markdown("---")
st.caption(
    "Mobile-photo friendly · Red-ink enhancement · Side-by-side entry · "
    "Excel formulas for all totals · OCR is best-effort — always check the photo"
)
