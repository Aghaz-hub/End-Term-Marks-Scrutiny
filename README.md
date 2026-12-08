# Offline Marks Capture (no API)

Photo of each answer-copy cover page -> Excel with 2 tabs:
1. **Question Totals** - Name, Roll, Q1..Q10 totals, Grand Total (live formulas)
2. **Flat Marks** - Name, Roll, 1(a) ... 10(j) in one line per student

## How it works (all on your own server, no API key)
OpenCV finds the marks table and straightens the photo -> red-pen ink is isolated ->
a small digit-recognition network (digit_model.npz, trained on MNIST + font/handwriting-style augmentation)
reads each mark -> you review (orange = uncertain) -> download.

## Deploy (Streamlit Community Cloud)
Upload these files to the GitHub repo root: app.py, engine.py, digit_model.npz, replay.npz,
requirements.txt, packages.txt (delete the old app.py first). Reboot the app.

## Roll / Name
Upload the class list (CSV/XLSX with Roll and Name columns) in the sidebar. The app tries the last 3 digits of the
roll; if it is not sure it asks you to pick from a dropdown. Or tick "Photos are in the same order as the class list".

## Improve accuracy with your own examiners' handwriting
Review a few students, tick "I have checked this student", press **Teach the model**, then download the new
digit_model.npz and replace it in the repo. Re-training (optional, ~4 min): `python train_digits.py`
(needs the 4 MNIST .gz files in the folder).

## Honest limits
Handwritten digits are read with roughly 70-90% accuracy depending on the pen/handwriting; overwritten or struck-out
marks and half-marks can be wrong. Always glance at the preview (orange = check).
