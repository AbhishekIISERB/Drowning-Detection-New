"""
generate_pptx.py  –  Drowning Detection project presentation
Run with:  source env/bin/activate && python3 generate_pptx.py
Output:    Drowning_Detection_Presentation.pptx
"""

from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN

# ── colour palette ─────────────────────────────────────────────────────────────
NAVY       = RGBColor(0x0D, 0x2B, 0x55)
ACCENT     = RGBColor(0x1A, 0x8C, 0xFF)
WHITE      = RGBColor(0xFF, 0xFF, 0xFF)
LIGHT_GREY = RGBColor(0xF0, 0xF4, 0xFF)
MID_GREY   = RGBColor(0xCC, 0xD6, 0xE8)
ORANGE     = RGBColor(0xFF, 0x8C, 0x00)
GREEN      = RGBColor(0x00, 0xB0, 0x5A)
RED        = RGBColor(0xCC, 0x00, 0x00)

SLIDE_W = Inches(13.33)
SLIDE_H = Inches(7.5)

prs = Presentation()
prs.slide_width  = SLIDE_W
prs.slide_height = SLIDE_H

blank_layout = prs.slide_layouts[6]   # completely blank


# ── helpers ────────────────────────────────────────────────────────────────────

def add_rect(slide, left, top, width, height,
             fill_rgb=None, line_rgb=None, line_pt=0):
    shape = slide.shapes.add_shape(1, left, top, width, height)
    if fill_rgb:
        shape.fill.solid()
        shape.fill.fore_color.rgb = fill_rgb
    else:
        shape.fill.background()
    if line_rgb:
        shape.line.color.rgb = line_rgb
        shape.line.width = Pt(line_pt)
    else:
        shape.line.fill.background()
    shape.shadow.inherit = False
    return shape


def add_text(slide, text, left, top, width, height,
             size=16, bold=False, color=WHITE,
             align=PP_ALIGN.LEFT, italic=False):
    tx = slide.shapes.add_textbox(left, top, width, height)
    tf = tx.text_frame
    tf.word_wrap = True
    p  = tf.paragraphs[0]
    p.alignment = align
    r  = p.add_run()
    r.text        = text
    r.font.size   = Pt(size)
    r.font.bold   = bold
    r.font.italic = italic
    r.font.color.rgb = color
    return tx


def bullets(slide, items, left, top, width, height,
            size=16, color=NAVY, sym="▸ "):
    tx = slide.shapes.add_textbox(left, top, width, height)
    tf = tx.text_frame
    tf.word_wrap = True
    for i, item in enumerate(items):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.space_before = Pt(4)
        r = p.add_run()
        r.text = sym + item
        r.font.size = Pt(size)
        r.font.color.rgb = color


def card(slide, left, top, width, height,
         heading, body_lines,
         hc=ACCENT, bc=NAVY, hsize=14, bsize=13):
    add_rect(slide, left, top, width, height,
             fill_rgb=WHITE, line_rgb=MID_GREY, line_pt=1)
    add_rect(slide, left, top, width, Inches(0.4), fill_rgb=hc)
    add_text(slide, heading,
             left+Inches(0.08), top+Inches(0.04),
             width-Inches(0.16), Inches(0.34),
             size=hsize, bold=True, color=WHITE)
    tx = slide.shapes.add_textbox(
        left+Inches(0.1), top+Inches(0.45),
        width-Inches(0.2), height-Inches(0.5))
    tf = tx.text_frame
    tf.word_wrap = True
    for i, line in enumerate(body_lines):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.space_before = Pt(3)
        r = p.add_run()
        r.text = line
        r.font.size = Pt(bsize)
        r.font.color.rgb = bc


def std_header(slide, title, tag="Drowning Detection"):
    add_rect(slide, 0, 0, SLIDE_W, SLIDE_H, fill_rgb=LIGHT_GREY)
    add_rect(slide, 0, 0, SLIDE_W, Inches(1.1), fill_rgb=NAVY)
    add_rect(slide, 0, Inches(1.1), SLIDE_W, Inches(0.04), fill_rgb=ACCENT)
    add_text(slide, title,
             Inches(0.4), Inches(0.15), Inches(12.0), Inches(0.72),
             size=28, bold=True, color=WHITE)
    add_text(slide, tag,
             Inches(10.0), Inches(0.72), Inches(3.0), Inches(0.32),
             size=11, italic=True, color=MID_GREY, align=PP_ALIGN.RIGHT)
    return slide


# ══════════════════════════════════════════════════════════════════════════════
# SLIDE 1 – Title
# ══════════════════════════════════════════════════════════════════════════════
sl = prs.slides.add_slide(blank_layout)
add_rect(sl, 0, 0, SLIDE_W, SLIDE_H, fill_rgb=NAVY)
add_rect(sl, 0, 0, Inches(0.18), SLIDE_H, fill_rgb=ACCENT)

add_text(sl, "Real-Time Drowning Detection System",
         Inches(0.6), Inches(1.5), Inches(11.5), Inches(1.5),
         size=42, bold=True, color=WHITE)
add_text(sl, "Using Computer Vision  ·  Deep Learning  ·  IoT Alerting",
         Inches(0.6), Inches(3.1), Inches(10.0), Inches(0.6),
         size=21, color=ACCENT)
add_rect(sl, Inches(0.6), Inches(3.85), Inches(6.0), Inches(0.06),
         fill_rgb=ORANGE)
add_text(sl, "Abhishek Singh\nIISER Bhopal",
         Inches(0.6), Inches(4.05), Inches(7.0), Inches(0.85),
         size=18, color=MID_GREY)
add_text(sl, "github.com/AbhishekIISERB/Drowning-Detection",
         Inches(0.6), Inches(5.0), Inches(8.0), Inches(0.38),
         size=13, italic=True, color=MID_GREY)


# ══════════════════════════════════════════════════════════════════════════════
# SLIDE 2 – Agenda
# ══════════════════════════════════════════════════════════════════════════════
sl = prs.slides.add_slide(blank_layout)
std_header(sl, "Agenda")

agenda = [
    "01  Introduction & Motivation",
    "02  System Overview",
    "03  YOLOv8 Object Detection",
    "04  Custom CNN Classifier",
    "05  Multi-Person Heuristic",
    "06  IoT Alerting Subsystem",
    "07  Software Stack",
    "08  Installation & Usage",
    "09  Limitations & Future Work",
    "10  Conclusion",
]

for i, item in enumerate(agenda[:5]):
    add_rect(sl, Inches(0.6), Inches(1.35+i*1.0), Inches(5.8), Inches(0.78),
             fill_rgb=WHITE, line_rgb=ACCENT, line_pt=1.5)
    add_text(sl, item, Inches(0.8), Inches(1.45+i*1.0),
             Inches(5.4), Inches(0.58), size=16, color=NAVY)

for i, item in enumerate(agenda[5:]):
    add_rect(sl, Inches(6.9), Inches(1.35+i*1.0), Inches(5.8), Inches(0.78),
             fill_rgb=WHITE, line_rgb=ACCENT, line_pt=1.5)
    add_text(sl, item, Inches(7.1), Inches(1.45+i*1.0),
             Inches(5.4), Inches(0.58), size=16, color=NAVY)


# ══════════════════════════════════════════════════════════════════════════════
# SLIDE 3 – Introduction & Motivation
# ══════════════════════════════════════════════════════════════════════════════
sl = prs.slides.add_slide(blank_layout)
std_header(sl, "Introduction & Motivation")

# stat box
add_rect(sl, Inches(0.5), Inches(1.3), Inches(3.9), Inches(2.1),
         fill_rgb=NAVY, line_rgb=ACCENT, line_pt=2)
add_text(sl, "236,000",
         Inches(0.6), Inches(1.4), Inches(3.6), Inches(0.9),
         size=40, bold=True, color=ACCENT, align=PP_ALIGN.CENTER)
add_text(sl, "drowning deaths per year\n(WHO, 2023)",
         Inches(0.6), Inches(2.3), Inches(3.6), Inches(0.8),
         size=14, color=WHITE, align=PP_ALIGN.CENTER)

add_rect(sl, Inches(0.5), Inches(3.6), Inches(3.9), Inches(1.5),
         fill_rgb=NAVY, line_rgb=ORANGE, line_pt=2)
add_text(sl, "#3  Cause",
         Inches(0.6), Inches(3.7), Inches(3.6), Inches(0.5),
         size=24, bold=True, color=ORANGE, align=PP_ALIGN.CENTER)
add_text(sl, "of unintentional injury\ndeath globally",
         Inches(0.6), Inches(4.2), Inches(3.6), Inches(0.7),
         size=13, color=MID_GREY, align=PP_ALIGN.CENTER)

bullets(sl,
    items=[
        "Lifeguard supervision is error-prone and fatigue-limited",
        "Manual CCTV monitoring is not scalable to large facilities",
        "Automated detection gives a tireless 24 / 7 monitoring layer",
        "Target: flag a drowning event within a single video frame cycle",
        "Combined hardware + software alert ensures no event is missed",
        "Leverages deep learning trained on thousands of aquatic images",
    ],
    left=Inches(4.8), top=Inches(1.3),
    width=Inches(8.0), height=Inches(4.8),
    size=17, color=NAVY)


# ══════════════════════════════════════════════════════════════════════════════
# SLIDE 4 – System Overview
# ══════════════════════════════════════════════════════════════════════════════
sl = prs.slides.add_slide(blank_layout)
std_header(sl, "System Overview — Three-Layer Pipeline")

layers = [
    ("1. Video Acquisition", ACCENT,
     ["• OpenCV VideoCapture",
      "• Webcam (device index) or",
      "  pre-recorded video file",
      "• CLI:  --source <name>",
      "• Frame-by-frame processing"]),
    ("2. Detection & Classification", GREEN,
     ["• YOLOv8 → bounding boxes",
      "• 1 person  →  CNN classifier",
      "• >1 person →  centroid heuristic",
      "• 0 persons →  pass frame unchanged",
      "• isDrowning flag set each frame"]),
    ("3. Alerting", ORANGE,
     ["• Red bbox + 'ALERT DROWNING'",
      "• Audio alarm (background thread)",
      "• OLED display via Arduino serial",
      "• LED indicator on pin D0",
      "• All alerts fire simultaneously"]),
]

for i, (title, col, blines) in enumerate(layers):
    card(sl, Inches(0.5+i*4.2), Inches(1.7),
         Inches(4.0), Inches(5.4),
         heading=title, body_lines=blines,
         hc=col, bsize=15)


# ══════════════════════════════════════════════════════════════════════════════
# SLIDE 5 – YOLOv8
# ══════════════════════════════════════════════════════════════════════════════
sl = prs.slides.add_slide(blank_layout)
std_header(sl, "YOLOv8 Object Detection")

add_text(sl, "What is YOLOv8?",
         Inches(0.5), Inches(1.2), Inches(5.8), Inches(0.4),
         size=17, bold=True, color=ACCENT)
bullets(sl,
    items=[
        "State-of-the-art real-time object detector by Ultralytics",
        "Anchor-free — predicts box centres directly",
        "Backbone: CSPDarknet with C2f modules",
        "Built-in NMS + multi-scale detection head",
        "Confidence threshold: 0.50",
        "IoU threshold: 0.45",
        "Input resolution: 640 × 640 px",
    ],
    left=Inches(0.5), top=Inches(1.65),
    width=Inches(5.8), height=Inches(4.0), size=16, color=NAVY)

add_rect(sl, Inches(6.8), Inches(1.2), Inches(6.0), Inches(2.35),
         fill_rgb=NAVY, line_rgb=ACCENT, line_pt=1.5)
add_text(sl, "Key Parameters",
         Inches(7.0), Inches(1.28), Inches(5.6), Inches(0.4),
         size=15, bold=True, color=ACCENT)
params = [
    ("Input size",    "640 × 640 px"),
    ("Model variant", "yolov8n  (nano — fastest)"),
    ("Confidence",    "0.50"),
    ("IoU thresh",    "0.45"),
    ("Classes file",  "COCO 80 classes (built-in)"),
    ("Weights file",  "yolov8n.pt  (~6 MB)"),
]
for j, (k, v) in enumerate(params):
    add_text(sl, f"{k:<20}{v}",
             Inches(7.0), Inches(1.68+j*0.3), Inches(5.6), Inches(0.28),
             size=13, color=WHITE)

add_text(sl, "Integration  (ultralytics API)",
         Inches(6.8), Inches(3.7), Inches(6.0), Inches(0.4),
         size=15, bold=True, color=ACCENT)
bullets(sl,
    items=[
        "from ultralytics import YOLO",
        "model = YOLO('yolov8n.pt')  — auto-downloads on first run",
        "results = model(frame)  — single-line inference",
        "results[0].boxes  — bounding boxes, classes, confs",
        "Returns:  bbox, label, confidence  lists",
    ],
    left=Inches(6.8), top=Inches(4.15),
    width=Inches(6.0), height=Inches(2.8), size=15, color=NAVY)


# ══════════════════════════════════════════════════════════════════════════════
# SLIDE 6 – CNN Classifier
# ══════════════════════════════════════════════════════════════════════════════
sl = prs.slides.add_slide(blank_layout)
std_header(sl, "Custom CNN Classifier  (PyTorch)")

add_text(sl, "CustomCNN Architecture",
         Inches(0.5), Inches(1.18), Inches(12.5), Inches(0.38),
         size=16, bold=True, color=ACCENT)

hdrs = ["Layer", "Type", "Out Ch.", "Kernel"]
rows = [
    ["conv1",    "Conv2D + ReLU + MaxPool",   "16",  "5×5"],
    ["conv2",    "Conv2D + ReLU + MaxPool",   "32",  "5×5"],
    ["conv3",    "Conv2D + ReLU + MaxPool",   "64",  "3×3"],
    ["conv4",    "Conv2D + ReLU + MaxPool",   "128", "5×5"],
    ["AvgPool",  "Adaptive Avg Pool (1×1)",   "128", "—"],
    ["fc1",      "Linear + ReLU",             "256", "—"],
    ["fc2",      "Linear (logits)",           "N_cls","—"],
]
col_x = [Inches(0.5), Inches(2.2), Inches(7.6), Inches(10.0)]
col_w = [Inches(1.6), Inches(5.2), Inches(2.2), Inches(2.0)]
rh    = Inches(0.43)
ht    = Inches(1.65)

for ci, (h, cx, cw) in enumerate(zip(hdrs, col_x, col_w)):
    add_rect(sl, cx, ht, cw, rh, fill_rgb=NAVY)
    add_text(sl, h, cx+Inches(0.06), ht+Inches(0.07),
             cw-Inches(0.12), rh-Inches(0.1),
             size=14, bold=True, color=WHITE)

for ri, row in enumerate(rows):
    bg = WHITE if ri % 2 == 0 else LIGHT_GREY
    for ci, (cell, cx, cw) in enumerate(zip(row, col_x, col_w)):
        add_rect(sl, cx, ht+(ri+1)*rh, cw, rh,
                 fill_rgb=bg, line_rgb=MID_GREY, line_pt=0.5)
        add_text(sl, cell,
                 cx+Inches(0.06), ht+(ri+1)*rh+Inches(0.07),
                 cw-Inches(0.12), rh-Inches(0.1),
                 size=13, color=NAVY)

add_text(sl, "Inference Pipeline",
         Inches(0.5), Inches(5.1), Inches(12.5), Inches(0.38),
         size=16, bold=True, color=ACCENT)
bullets(sl,
    items=[
        "Frame → BGR to RGB conversion (PIL)  →  Resize 224×224 (albumentations)",
        "Transpose to CHW float32 tensor  →  unsqueeze(0) for batch dim",
        "torch.no_grad() forward pass  →  torch.max() → predicted index",
        "lb.classes_[pred] → 'drowning' or 'normal'  →  set isDrowning flag",
    ],
    left=Inches(0.5), top=Inches(5.55),
    width=Inches(12.5), height=Inches(1.7),
    size=15, color=NAVY, sym="→ ")


# ══════════════════════════════════════════════════════════════════════════════
# SLIDE 7 – Multi-Person Heuristic
# ══════════════════════════════════════════════════════════════════════════════
sl = prs.slides.add_slide(blank_layout)
std_header(sl, "Multi-Person Heuristic")

add_text(sl, "Why not run the CNN on each bounding box?",
         Inches(0.5), Inches(1.2), Inches(12.5), Inches(0.38),
         size=16, bold=True, italic=True, color=NAVY)
bullets(sl,
    items=[
        "CNN trained on full frames — cropped boxes give degraded accuracy",
        "Multiple overlapping persons cause occlusion artefacts",
        "A proximity rule is faster, simpler, and interpretable",
    ],
    left=Inches(0.5), top=Inches(1.65),
    width=Inches(12.5), height=Inches(1.0), size=15, color=NAVY)

add_rect(sl, Inches(0.5), Inches(2.72), Inches(12.4), Inches(0.04),
         fill_rgb=MID_GREY)
add_text(sl, "The 3-Step Algorithm",
         Inches(0.5), Inches(2.85), Inches(12.5), Inches(0.38),
         size=17, bold=True, color=ACCENT)

steps = [
    ("Step 1 — Compute Centroids", ACCENT,
     ["cx[i] = (x1[i] + x2[i]) / 2",
      "cy[i] = (y1[i] + y2[i]) / 2",
      "",
      "One centroid per detected person"]),
    ("Step 2 — Pairwise Distances", GREEN,
     ["For every pair (i, j):",
      "d[i,j] = √( (cx[i]−cx[j])²",
      "           + (cy[i]−cy[j])² )",
      ""]),
    ("Step 3 — Threshold Decision", ORANGE,
     ["If  min( d[i,j] )  <  50 px:",
      "  → isDrowning = True",
      "Else:",
      "  → isDrowning = False"]),
]

for k, (title, col, blines) in enumerate(steps):
    card(sl, Inches(0.5+k*4.2), Inches(3.3),
         Inches(4.0), Inches(3.8),
         heading=title, body_lines=blines,
         hc=col, bsize=14)

add_text(sl,
         "⚑  The 50 px threshold represents bodies in close contact — "
         "e.g. a lifeguard assisting a distressed swimmer.",
         Inches(0.5), Inches(7.1), Inches(12.5), Inches(0.35),
         size=12, italic=True, color=NAVY)


# ══════════════════════════════════════════════════════════════════════════════
# SLIDE 8 – IoT Alerting Subsystem
# ══════════════════════════════════════════════════════════════════════════════
sl = prs.slides.add_slide(blank_layout)
std_header(sl, "IoT Alerting Subsystem")

# note banner
add_rect(sl, Inches(0.5), Inches(1.2), Inches(12.4), Inches(0.62),
         fill_rgb=RGBColor(0xFF,0xF3,0xCD),
         line_rgb=ORANGE, line_pt=1.5)
add_text(sl,
         "ℹ  Ready to enable: serial code is in DrownDetect.py "
         "but commented out. Uncomment ser = serial.Serial(…) to activate.",
         Inches(0.65), Inches(1.23), Inches(12.0), Inches(0.55),
         size=13, color=RGBColor(0x7B,0x4A,0x00))

# hardware table
hw_hdrs = ["Component", "Specification", "Role"]
hw_rows = [
    ["Microcontroller", "Arduino-compatible (D-series)", "Serial comms + display"],
    ["OLED Display",    "SSD1306 · 0.91 in · 128×32 px · I2C", "Visual drowning alert"],
    ["LED",             "Pin D0", "Binary on/off indicator"],
    ["Audio (host)",    "sound/alarm.mp3  via playsound", "Software alarm on PC/Mac"],
]
hcx = [Inches(0.5), Inches(3.5), Inches(8.0)]
hcw = [Inches(2.8), Inches(4.3), Inches(5.0)]
hrh = Inches(0.47)
hht = Inches(2.0)

for ci, (h, cx, cw) in enumerate(zip(hw_hdrs, hcx, hcw)):
    add_rect(sl, cx, hht, cw, hrh, fill_rgb=NAVY)
    add_text(sl, h, cx+Inches(0.06), hht+Inches(0.07),
             cw-Inches(0.12), hrh-Inches(0.1),
             size=14, bold=True, color=WHITE)
for ri, row in enumerate(hw_rows):
    bg = WHITE if ri % 2 == 0 else LIGHT_GREY
    for ci, (cell, cx, cw) in enumerate(zip(row, hcx, hcw)):
        add_rect(sl, cx, hht+(ri+1)*hrh, cw, hrh,
                 fill_rgb=bg, line_rgb=MID_GREY, line_pt=0.5)
        add_text(sl, cell,
                 cx+Inches(0.06), hht+(ri+1)*hrh+Inches(0.07),
                 cw-Inches(0.12), hrh-Inches(0.1),
                 size=12, color=NAVY)

add_text(sl, "How to Enable the Hardware Alert",
         Inches(0.5), Inches(4.45), Inches(12.5), Inches(0.38),
         size=16, bold=True, color=ACCENT)
bullets(sl,
    items=[
        "Connect the Arduino board via USB",
        "Uncomment serial lines in DrownDetect.py & cvlib/object_detection.py — update COM port",
        "Flash the  .ino  sketch to the board (Arduino IDE)",
        "Run  python DrownDetect.py --source <video>  — OLED + alarm fire together",
    ],
    left=Inches(0.5), top=Inches(4.9),
    width=Inches(12.5), height=Inches(2.2), size=15, color=NAVY)


# ══════════════════════════════════════════════════════════════════════════════
# SLIDE 9 – Software Stack
# ══════════════════════════════════════════════════════════════════════════════
sl = prs.slides.add_slide(blank_layout)
std_header(sl, "Software Stack & Dependencies")

deps = [
    ("torch  2.2.0",          "CNN training / inference",        ACCENT),
    ("opencv-python  4.8.1",  "Frame capture, DNN, rendering",   GREEN),
    ("albumentations  1.3.1", "Image resize / augmentation",     ORANGE),
    ("scikit-learn  1.0.2",   "LabelBinarizer (lb.pkl)",         RGBColor(0x99,0x00,0xCC)),
    ("joblib  1.3.2",         "Load / save .pkl model files",    RGBColor(0xCC,0x44,0x00)),
    ("Pillow  10.2.0",        "BGR → RGB conversion",            RGBColor(0x00,0x88,0xAA)),
    ("numpy  1.22.0",         "Array / tensor operations",       RGBColor(0x33,0x77,0x00)),
    ("playsound  1.3.0",      "Audio alarm playback",            RGBColor(0xAA,0x00,0x55)),
    ("serial  0.0.97",        "UART comms to Arduino",           RGBColor(0x77,0x55,0x00)),
]

cols = [deps[:5], deps[5:]]
col_x_starts = [Inches(0.5), Inches(7.0)]

for ci, (col_deps, cx) in enumerate(zip(cols, col_x_starts)):
    for ri, (lib, purpose, col) in enumerate(col_deps):
        top = Inches(1.35 + ri * 1.08)
        add_rect(sl, cx, top, Inches(6.1), Inches(0.88),
                 fill_rgb=WHITE, line_rgb=col, line_pt=2)
        add_rect(sl, cx, top, Inches(0.18), Inches(0.88), fill_rgb=col)
        add_text(sl, lib,
                 cx+Inches(0.28), top+Inches(0.06),
                 Inches(5.6), Inches(0.38),
                 size=14, bold=True, color=col)
        add_text(sl, purpose,
                 cx+Inches(0.28), top+Inches(0.48),
                 Inches(5.6), Inches(0.34),
                 size=12, color=NAVY)


# ══════════════════════════════════════════════════════════════════════════════
# SLIDE 10 – Installation & Usage
# ══════════════════════════════════════════════════════════════════════════════
sl = prs.slides.add_slide(blank_layout)
std_header(sl, "Installation & Usage")

# left: setup
add_text(sl, "Setup Steps",
         Inches(0.5), Inches(1.2), Inches(5.8), Inches(0.38),
         size=17, bold=True, color=ACCENT)

setup = [
    ("1. Clone", "git clone https://github.com/randhana/Drowning-Detection-.git"),
    ("2. Virtual env", "python -m venv env\nsource env/bin/activate"),
    ("3. Install", "pip install -r requirements.txt"),
    ("4. Add videos", "Place clips inside the  videos/  folder"),
]
for i, (label, cmd) in enumerate(setup):
    top = Inches(1.7 + i * 1.3)
    add_rect(sl, Inches(0.5), top, Inches(5.8), Inches(1.15),
             fill_rgb=NAVY, line_rgb=ACCENT, line_pt=1)
    add_text(sl, label,
             Inches(0.65), top+Inches(0.06), Inches(5.4), Inches(0.34),
             size=13, bold=True, color=ACCENT)
    add_text(sl, cmd,
             Inches(0.65), top+Inches(0.44), Inches(5.4), Inches(0.65),
             size=12, italic=True, color=MID_GREY)

# right: run commands
add_text(sl, "Running the Detector",
         Inches(7.0), Inches(1.2), Inches(5.8), Inches(0.38),
         size=17, bold=True, color=GREEN)

run_cmds = [
    ("Video file", "python DrownDetect.py --source my_video.mp4"),
    ("Webcam",     "python DrownDetect.py --source 0"),
    ("Quit",       "Press  Q  on the keyboard"),
]
for i, (label, cmd) in enumerate(run_cmds):
    top = Inches(1.7 + i * 1.3)
    add_rect(sl, Inches(7.0), top, Inches(5.8), Inches(1.15),
             fill_rgb=NAVY, line_rgb=GREEN, line_pt=1)
    add_text(sl, label,
             Inches(7.15), top+Inches(0.06), Inches(5.4), Inches(0.34),
             size=13, bold=True, color=GREEN)
    add_text(sl, cmd,
             Inches(7.15), top+Inches(0.44), Inches(5.4), Inches(0.65),
             size=12, italic=True, color=MID_GREY)

add_text(sl, "Visual Output Legend",
         Inches(7.0), Inches(5.2), Inches(5.8), Inches(0.38),
         size=15, bold=True, color=ACCENT)
bullets(sl,
    items=[
        "Green bbox + 'Normal' → swimmer is safe",
        "Red bbox + 'ALERT DROWNING' → emergency detected",
    ],
    left=Inches(7.0), top=Inches(5.65),
    width=Inches(5.8), height=Inches(1.4), size=14, color=NAVY)


# ══════════════════════════════════════════════════════════════════════════════
# SLIDE 11 – Limitations & Future Work
# ══════════════════════════════════════════════════════════════════════════════
sl = prs.slides.add_slide(blank_layout)
std_header(sl, "Limitations & Future Work")

# left
add_text(sl, "Current Limitations",
         Inches(0.5), Inches(1.2), Inches(5.8), Inches(0.38),
         size=17, bold=True, color=RED)
bullets(sl,
    items=[
        "CNN may generalise poorly to novel environments / lighting",
        "Detection capped at 500 frames (single-person mode)",
        "50 px centroid threshold not calibrated for resolution",
        "Serial alert is commented out — needs manual enabling",
        "Only one camera stream supported at a time",
    ],
    left=Inches(0.5), top=Inches(1.7),
    width=Inches(5.8), height=Inches(3.8),
    size=15, color=NAVY, sym="⚠ ")

add_rect(sl, Inches(6.6), Inches(1.2), Inches(0.04), Inches(5.6),
         fill_rgb=MID_GREY)

# right
add_text(sl, "Future Directions",
         Inches(6.9), Inches(1.2), Inches(5.8), Inches(0.38),
         size=17, bold=True, color=GREEN)
future = [
    ("Pose Estimation",     "MediaPipe / OpenPose body-keypoint features"),
    ("Temporal Modelling",  "LSTM / transformer over sliding frame windows"),
    ("Multi-Camera Fusion", "Centralised pool-monitoring dashboard"),
    ("Edge Deployment",     "Jetson Nano / RPi 5 with TensorRT YOLOv8"),
    ("Cloud Alerts",        "MQTT push notifications to lifeguard phones"),
    ("Auto Calibration",    "Adapt threshold to camera FOV dynamically"),
]
for fi, (title, desc) in enumerate(future):
    top = Inches(1.7 + fi * 0.88)
    add_rect(sl, Inches(6.9), top, Inches(5.8), Inches(0.74),
             fill_rgb=WHITE, line_rgb=GREEN, line_pt=1.5)
    add_text(sl, f"✦  {title}",
             Inches(7.05), top+Inches(0.04), Inches(5.5), Inches(0.3),
             size=13, bold=True, color=GREEN)
    add_text(sl, desc,
             Inches(7.05), top+Inches(0.38), Inches(5.5), Inches(0.3),
             size=12, color=NAVY)


# ══════════════════════════════════════════════════════════════════════════════
# SLIDE 12 – Conclusion
# ══════════════════════════════════════════════════════════════════════════════
sl = prs.slides.add_slide(blank_layout)
add_rect(sl, 0, 0, SLIDE_W, SLIDE_H, fill_rgb=NAVY)
add_rect(sl, 0, 0, Inches(0.18), SLIDE_H, fill_rgb=ACCENT)

add_text(sl, "Conclusion",
         Inches(0.6), Inches(0.75), Inches(12.0), Inches(0.7),
         size=36, bold=True, color=WHITE)
add_rect(sl, Inches(0.6), Inches(1.52), Inches(5.0), Inches(0.05),
         fill_rgb=ACCENT)

points = [
    "End-to-end real-time drowning detection in a single frame cycle",
    "YOLOv8 robustly localises persons in varied aquatic environments",
    "Custom CNN classifies 'drowning' vs 'normal' for single-person scenes",
    "Centroid heuristic handles multi-person scenarios efficiently",
    "Dual alert: audio alarm (software) + OLED display (hardware)",
    "Modular design — each component upgradeable independently",
    "Solid foundation for a production-grade aquatic safety system",
]
for pi, pt in enumerate(points):
    add_text(sl, f"✔  {pt}",
             Inches(0.7), Inches(1.7 + pi*0.76),
             Inches(11.8), Inches(0.65),
             size=17,
             color=WHITE if pi % 2 == 0 else MID_GREY)

add_text(sl, "github.com/AbhishekIISERB/Drowning-Detection",
         Inches(0.6), Inches(7.1), Inches(8.0), Inches(0.34),
         size=12, italic=True, color=MID_GREY)


# ══════════════════════════════════════════════════════════════════════════════
# Save
# ══════════════════════════════════════════════════════════════════════════════
prs.save("Drowning_Detection_Presentation.pptx")
print("Saved: Drowning_Detection_Presentation.pptx")
