# Faculty Marks Capture – Mobile Photo Friendly

Upload **phone photos** of answer-sheet cover pages → review photo + enter marks side-by-side → download Excel with auto-sum.

## Why the old version failed on mobile pics

| Problem | Cause |
|---------|--------|
| Handwritten marks in **red** | Standard OCR expects dark print on white |
| Phone angle / shadow / table lines | Confuses Tesseract |
| Small digit cells | Low resolution for each number |

## What this version does differently

1. **Red-ink enhancement** – isolates reddish pen strokes before OCR  
2. **Side-by-side UI** – photo on the left, marks entry on the right  
3. **Best-effort Name/Roll OCR** – you correct in one click  
4. **You enter marks while looking at the photo** – no more guessing  
5. **Excel export** – Summary + Flat (one row/student) + Q-wise (one row/question) with formulas  

## How faculty uses it

1. Take a clear photo of the **cover page** (marks table + name/roll)  
2. Upload (multiple photos or multi-page PDF OK)  
3. Click **Process photos**  
4. For each student:  
   - Look at the photo  
   - Type/correct Name, Roll, marks  
   - **Save this student**  
5. **Download Excel**

## Deploy on Streamlit Cloud

1. Create a GitHub repo  
2. Upload all files from this folder  
3. [share.streamlit.io](https://share.streamlit.io) → New app → `app.py` → Deploy  

`packages.txt` installs Tesseract + Poppler automatically.

## Local run

```bash
sudo apt install tesseract-ocr tesseract-ocr-eng poppler-utils
pip install -r requirements.txt
streamlit run app.py
```

## Tip for best results

- Fill the frame with the marks table  
- Good light, sheet flat  
- Even if OCR fails, the photo is shown large so entry is still fast  
