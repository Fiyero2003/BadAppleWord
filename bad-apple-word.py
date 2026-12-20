import os
import time
import subprocess
import cv2
import win32com.client as win32

path = os.path.join(os.path.expanduser("~"), "Downloads", "bad-apple.mp4")
W, H = 120, 34
ramp = "@%#*+=-:. "

word = win32.Dispatch("Word.Application")
word.Visible = True
doc = word.Documents.Add()
doc.PageSetup.Orientation = 1
doc.PageSetup.LeftMargin = 10
doc.PageSetup.RightMargin = 10
doc.PageSetup.TopMargin = 10
doc.PageSetup.BottomMargin = 10

content = doc.Content
content.Font.Name = "Consolas"
content.Font.Size = 6
content.ParagraphFormat.SpaceAfter = 0
content.ParagraphFormat.SpaceBefore = 0
content.ParagraphFormat.LineSpacingRule = 4
content.ParagraphFormat.LineSpacing = 6

def to_text(gray):
    small = cv2.resize(gray, (W, H))
    rows = []
    for row in small:
        rows.append("".join(ramp[int(v) * (len(ramp) - 1) // 255] for v in row))
    return "\r".join(rows)

subprocess.Popen(["ffplay", "-nodisp", "-autoexit", "-loglevel", "quiet", path])

cap = cv2.VideoCapture(path)
fps = cap.get(cv2.CAP_PROP_FPS) or 30
start = time.time() + 0.65
frame_no = 0
while True:
    ok, frame = cap.read()
    if not ok:
        break
    frame_no += 1
    due = start + frame_no / fps
    now = time.time()
    if now > due:
        continue
    time.sleep(due - now)
    gray = cv2.cvtColor(frame, cv2.COLOR_BGR2GRAY)
    doc.Content.Text = to_text(gray)
cap.release()