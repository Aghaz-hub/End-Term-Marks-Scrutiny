# Faculty Marks Capture – Mobile Photo Friendly

Upload phone photos of answer-sheet covers → side-by-side entry → Excel with auto-sum.

## Handles these cases

| Case | How |
|------|-----|
| Part marks (Q1 a=5, b=2) | Enter in a, b, c… |
| **Question total only** (Suraj style) | Leave parts blank, fill **Q Total** |
| **Half marks** (0.5 / ½) | Type **0.5** in the box (step 0.5) |
| Total Marks Obtained on sheet | Optional field – stored in Excel |
| Red handwritten marks | Red-ink enhancement + photo on screen |

## Why pure OCR fails on mobile pics

Handwritten red marks + phone angle/shadow/table lines → Tesseract often cannot read digits.  
This app shows the **photo next to the form** so faculty enter marks quickly and accurately.

## Deploy

Upload folder to GitHub → [share.streamlit.io](https://share.streamlit.io) → `app.py`

```bash
# Local
sudo apt install tesseract-ocr tesseract-ocr-eng poppler-utils
pip install -r requirements.txt
streamlit run app.py
```
