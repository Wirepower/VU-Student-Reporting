#!/usr/bin/env python3
"""Generate VU-Student-Reporting-V4-User-Guide.pdf with high-res full-colour screens and numbered callouts."""
from pathlib import Path
from PIL import Image, ImageDraw, ImageFont
from reportlab.lib.pagesizes import A4
from reportlab.lib.units import mm
from reportlab.lib.colors import HexColor, white
from reportlab.platypus import (
    SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle, Image as RLImage, PageBreak
)
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib.enums import TA_LEFT

ROOT = Path("/workspace/app_builds/VUSR-V4")
IMG_DIR = ROOT / "tools" / "guide_screens"
IMG_DIR.mkdir(parents=True, exist_ok=True)
OUT_PDF = ROOT / "VU-Student-Reporting-V4-User-Guide.pdf"

VU_BLUE = (0, 84, 147)
VU_DARK = (0, 60, 110)
BG = (246, 248, 251)
WHITE = (255, 255, 255)
BORDER = (195, 206, 220)
TEXT = (30, 38, 48)
MUTED = (110, 120, 134)
GREEN = (25, 125, 62)
RED = (185, 38, 38)
BADGE = (212, 42, 42)
GOLD_BG = (255, 244, 214)

def get_font(size, bold=False):
    candidates = [
        "/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf" if bold else "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf",
        "/usr/share/fonts/truetype/liberation/LiberationSans-Bold.ttf" if bold else "/usr/share/fonts/truetype/liberation/LiberationSans-Regular.ttf",
    ]
    for p in candidates:
        if Path(p).exists():
            return ImageFont.truetype(p, size)
    return ImageFont.load_default()

F_TITLE = get_font(22, True)
F_H2 = get_font(17, True)
F_BOLD = get_font(14, True)
F_REG = get_font(14, False)
F_SM = get_font(12, False)
F_SM_B = get_font(12, True)
F_BADGE = get_font(15, True)

def draw_badge(d, x, y, num):
    r = 15
    d.ellipse((x - r, y - r, x + r, y + r), fill=BADGE, outline=WHITE, width=2)
    txt = str(num)
    bbox = d.textbbox((0, 0), txt, font=F_BADGE)
    tw, th = bbox[2] - bbox[0], bbox[3] - bbox[1]
    d.text((x - tw / 2, y - th / 2 - 2), txt, fill=WHITE, font=F_BADGE)

def draw_box(d, xy, fill=WHITE, outline=BORDER, radius=6, width=1):
    d.rounded_rectangle(xy, radius=radius, fill=fill, outline=outline, width=width)

def draw_btn(d, xy, label, primary=False):
    fill = VU_BLUE if primary else WHITE
    fg = WHITE if primary else VU_BLUE
    outline = VU_BLUE
    draw_box(d, xy, fill=fill, outline=outline, radius=5, width=2)
    bbox = d.textbbox((0, 0), label, font=F_BOLD)
    tw, th = bbox[2] - bbox[0], bbox[3] - bbox[1]
    cx = (xy[0] + xy[2]) / 2
    cy = (xy[1] + xy[3]) / 2
    d.text((cx - tw / 2, cy - th / 2 - 1), label, fill=fg, font=F_BOLD)

def draw_window_frame(w, h, title, show_settings=False, session_text="", show_version=True):
    img = Image.new("RGB", (w, h), BG)
    d = ImageDraw.Draw(img)
    # Outer window border
    d.rectangle((0, 0, w - 1, h - 1), outline=VU_DARK, width=2)
    # VU Blue top bar
    d.rectangle((0, 0, w, 54), fill=VU_BLUE)
    d.text((20, 14), title, fill=WHITE, font=F_TITLE)
    if show_settings:
        draw_box(d, (w - 130, 10, w - 18, 44), fill=WHITE, outline=WHITE, radius=4)
        d.text((w - 105, 18), "Settings", fill=VU_BLUE, font=F_BOLD)
    # Bottom status bar
    d.rectangle((0, h - 34, w, h), fill=(238, 242, 248))
    d.line((0, h - 34, w, h - 34), fill=BORDER, width=1)
    if session_text:
        d.text((18, h - 25), session_text, fill=VU_BLUE, font=F_SM_B)
        tw = d.textbbox((0, 0), session_text, font=F_SM_B)[2]
        d.text((28 + tw, h - 25), "Log out", fill=RED, font=F_SM_B)
    if show_version:
        d.text((w - 64, h - 25), "v4.0.0", fill=(140, 148, 160), font=F_SM)
    return img, d

def render_teacher_home():
    w, h = 1360, 780
    img, d = draw_window_frame(w, h, "VU Student Reporting", show_settings=False, session_text="", show_version=True)

    # Status strip under top bar
    d.text((24, 68), "SQL Server: Connected (ElectrotechnologyHUB)", fill=GREEN, font=F_SM_B)
    d.text((430, 68), "Student Database Current as of: 19/12/2026", fill=TEXT, font=F_SM)
    draw_btn(d, (770, 62, 860, 92), "Retry", primary=False)

    # Left panel: Notice form
    draw_box(d, (24, 106, 860, 725), fill=WHITE)
    d.text((42, 122), "Block Group:", fill=TEXT, font=F_BOLD)
    draw_box(d, (170, 116, 480, 148), fill=WHITE)
    d.text((182, 124), "UEE30820-2026-B1 (Sample)", fill=TEXT, font=F_REG)

    d.text((510, 122), "Search ID:", fill=TEXT, font=F_BOLD)
    draw_box(d, (600, 116, 835, 148), fill=WHITE)
    d.text((612, 124), "s9990001", fill=MUTED, font=F_REG)

    d.text((42, 168), "Student(s):", fill=TEXT, font=F_BOLD)
    draw_box(d, (170, 162, 570, 196), fill=WHITE)
    d.text((182, 170), "s9990001 — Alex Sample", fill=TEXT, font=F_REG)
    draw_btn(d, (590, 160, 835, 198), "Check Students Units", primary=False)

    d.text((42, 220), "Teacher:", fill=TEXT, font=F_BOLD)
    draw_box(d, (170, 214, 480, 246), fill=WHITE)
    d.text((182, 222), "Jordan Teacher", fill=TEXT, font=F_REG)
    d.text((500, 222), "jordan.teacher@vu.edu.au", fill=MUTED, font=F_SM)

    d.text((42, 268), "Notice Subject:", fill=TEXT, font=F_BOLD)
    draw_box(d, (170, 262, 835, 294), fill=WHITE)
    d.text((182, 270), "Attendance & Progress Update", fill=TEXT, font=F_REG)

    d.text((42, 318), "Attendance:", fill=TEXT, font=F_BOLD)
    draw_box(d, (170, 312, 360, 344), fill=WHITE)
    d.text((182, 320), "Satisfactory", fill=TEXT, font=F_REG)
    d.text((390, 318), "Engagement:", fill=TEXT, font=F_BOLD)
    draw_box(d, (505, 312, 835, 344), fill=WHITE)
    d.text((517, 320), "Good", fill=TEXT, font=F_REG)

    d.text((42, 368), "Teacher Notes:", fill=TEXT, font=F_BOLD)
    draw_box(d, (170, 364, 835, 580), fill=WHITE)
    d.text((182, 376), "Alex has completed practical workshop tasks on schedule and is", fill=TEXT, font=F_REG)
    d.text((182, 398), "progressing well toward upcoming assessments.", fill=TEXT, font=F_REG)

    # Bottom action buttons on left panel
    draw_btn(d, (170, 610, 335, 652), "Preview email", primary=False)
    draw_btn(d, (355, 610, 560, 652), "Student Investigation", primary=False)
    draw_btn(d, (655, 610, 835, 652), "Submit", primary=True)
    d.text((170, 670), "Default email delivery: Opens an editable Outlook draft (review before sending).", fill=MUTED, font=F_SM)

    # Right panel: Student Summary
    draw_box(d, (884, 106, 1336, 725), fill=WHITE)
    d.text((904, 122), "Student Summary (Read-Only)", fill=VU_BLUE, font=F_H2)
    d.line((904, 152, 1316, 152), fill=BORDER, width=1)
    summary_rows = [
        ("Student:", "Alex Sample (s9990001)"),
        ("Qualification:", "UEE30820 — Cert III Electrotechnology"),
        ("Employer:", "Sample Electrical Pty Ltd"),
        ("Status:", "Active Apprentice"),
        ("Units Completed:", "18 / 23 units"),
        ("Profiling Avg:", "Exp 91%  |  Demo 88%"),
        ("Notices This Year:", "Absent: 1  |  Late: 0"),
    ]
    y = 170
    for k, v in summary_rows:
        d.text((904, y), k, fill=MUTED, font=F_SM_B)
        d.text((1045, y), v, fill=TEXT, font=F_REG)
        y += 34

    draw_box(d, (904, 430, 1316, 515), fill=(238, 246, 255), outline=(170, 200, 232))
    d.text((918, 444), "Normal Teacher Mode", fill=VU_BLUE, font=F_BOLD)
    d.text((918, 468), "No login required. Settings and database", fill=TEXT, font=F_SM)
    d.text((918, 488), "imports are hidden from the main screen.", fill=TEXT, font=F_SM)

    # Numbered Callouts
    draw_badge(d, 360, 27, 1)    # Top bar (no login/settings)
    draw_badge(d, 315, 114, 2)   # Block group
    draw_badge(d, 720, 114, 3)   # Search ID
    draw_badge(d, 360, 160, 4)   # Student selector
    draw_badge(d, 712, 156, 5)   # Check Students Units
    draw_badge(d, 480, 260, 6)   # Notice subject & fields
    draw_badge(d, 252, 606, 7)   # Preview email
    draw_badge(d, 745, 606, 8)   # Submit
    draw_badge(d, 1110, 122, 9)  # Student Summary
    draw_badge(d, w - 85, h - 18, 10)  # Subtle v4.0.0 hidden login trigger

    p = IMG_DIR / "01_teacher_home.png"
    img.save(p)
    return p

def render_student_units():
    w, h = 1360, 780
    img, d = draw_window_frame(w, h, "Student Units — Alex Sample (s9990001) — UEE30820", show_settings=False, session_text="Authorised (Jordan Teacher)", show_version=True)

    d.text((24, 68), "Units Database Current as of: 19/12/2026", fill=TEXT, font=F_SM_B)
    d.text((400, 68), "Exemplar Profiling: Loaded (Exp 91% / Demo 88%)", fill=GREEN, font=F_SM_B)
    draw_btn(d, (1160, 60, 1336, 92), "Refresh Profiling", primary=False)

    # Two aligned unit columns
    draw_box(d, (24, 106, 1336, 540), fill=WHITE)
    # Column headers
    for ox in (44, 690):
        d.text((ox, 118), "Exp%", fill=VU_BLUE, font=F_SM_B)
        d.text((ox + 58, 118), "Demo%", fill=VU_BLUE, font=F_SM_B)
        d.text((ox + 126, 118), "Completed Unit", fill=VU_BLUE, font=F_SM_B)
    d.line((36, 140, 1324, 140), fill=BORDER, width=1)

    left_units = [
        ("94%", "92%", True, "UEECD0007 — Apply WHS regulations & practices"),
        ("91%", "89%", True, "UEEEL0019 — Solve problems in DC circuits"),
        ("88%", "86%", True, "UEEEL0020 — Solve problems in low voltage AC"),
        ("90%", "85%", True, "UEEEL0021 — Solve problems in magnetic circuits"),
        ("95%", "93%", True, "UEEEL0023 — Terminate cables, cords and accessories"),
        ("86%", "84%", True, "UEEEL0024 — Solve problems in alternating current"),
        ("82%", "79%", False, "UEEEL0025 — Test and connect transformers"),
        ("91%", "88%", True, "UEEEL0018 — Select wiring systems & cables"),
    ]
    right_units = [
        ("96%", "95%", True, "UEEEL0003 — Arrange circuits, control & protection"),
        ("89%", "87%", True, "UEEEL0005 — Develop and connect electrical control"),
        ("92%", "90%", True, "UEEEL0008 — Evaluate & modify LV electrical"),
        ("87%", "85%", True, "UEEEL0009 — Evaluate & modify LV motors"),
        ("90%", "89%", True, "UEEEL0010 — Evaluate & modify LV switchboards"),
        ("85%", "82%", False, "UEEEL0014 — Isolate, test & troubleshoot"),
        ("93%", "91%", True, "UEEEL0047 — Identify, shut down & restart"),
        ("94%", "90%", True, "UEERL0004 — Disconnect/reconnect electrical"),
    ]

    for col_idx, units in enumerate([left_units, right_units]):
        ox = 44 if col_idx == 0 else 690
        y = 154
        for exp, demo, ticked, label in units:
            d.text((ox, y + 2), exp, fill=GREEN if int(exp[:-1]) >= 85 else RED, font=F_SM_B)
            d.text((ox + 58, y + 2), demo, fill=GREEN if int(demo[:-1]) >= 85 else RED, font=F_SM_B)
            # Checkbox
            bx = ox + 126
            draw_box(d, (bx, y + 1, bx + 18, y + 19), fill=VU_BLUE if ticked else WHITE, outline=VU_BLUE, radius=3)
            if ticked:
                d.text((bx + 3, y - 1), "✓", fill=WHITE, font=F_SM_B)
            d.text((bx + 26, y + 1), label, fill=TEXT, font=F_SM)
            y += 46

    # Authority to Sit & Profiling Correspondence section (visible ONLY when Authorised / Full Admin)
    draw_box(d, (24, 554, 1336, 730), fill=(242, 247, 253), outline=VU_BLUE, width=2)
    d.text((44, 568), "Authority to Sit & Profiling Correspondence (Hidden in Normal Teacher Mode)", fill=VU_BLUE, font=F_H2)
    d.text((44, 604), "Authorised Teacher / Signer:", fill=TEXT, font=F_BOLD)
    draw_box(d, (265, 598, 565, 630), fill=WHITE)
    d.text((277, 606), "Jordan Teacher", fill=TEXT, font=F_REG)

    draw_box(d, (600, 602, 618, 620), fill=VU_BLUE, outline=VU_BLUE, radius=3)
    d.text((603, 600), "✓", fill=WHITE, font=F_SM_B)
    d.text((628, 604), "SWP / LET Assessment", fill=TEXT, font=F_REG)

    draw_box(d, (830, 602, 848, 620), fill=WHITE, outline=VU_BLUE, radius=3)
    d.text((858, 604), "Licensed (LEP) Assessment", fill=TEXT, font=F_REG)

    draw_btn(d, (44, 654, 330, 698), "Generate Authority to Sit", primary=True)
    draw_btn(d, (355, 654, 690, 698), "Email Profiling Correspondence", primary=False)
    draw_btn(d, (1180, 654, 1310, 698), "Close", primary=False)

    draw_badge(d, 1248, 58, 1)   # Refresh Profiling
    draw_badge(d, 100, 126, 2)   # Aligned Exp/Demo columns
    draw_badge(d, 825, 162, 3)   # Unit checkboxes (read-only vs editable)
    draw_badge(d, 415, 596, 4)   # Authorised Teacher signer picker
    draw_badge(d, 187, 650, 5)   # Generate Authority to Sit
    draw_badge(d, 522, 650, 6)   # Email Profiling Correspondence

    p = IMG_DIR / "02_student_units.png"
    img.save(p)
    return p

def render_hidden_login():
    w, h = 1360, 780
    img, d = draw_window_frame(w, h, "VU Student Reporting", show_settings=True, session_text="Admin mode (Frank Offer)", show_version=True)

    # Dimmed background hint
    d.text((34, 74), "Admin Mode Active — Settings button is now visible in the top-right VU Blue bar.", fill=VU_BLUE, font=F_H2)

    # Draw the Authorised Access dialog centered
    dx, dy, dw, dh = 410, 190, 540, 290
    draw_box(d, (dx + 6, dy + 6, dx + dw + 6, dy + dh + 6), fill=(210, 218, 228), outline=(210, 218, 228), radius=8)
    draw_box(d, (dx, dy, dx + dw, dy + dh), fill=WHITE, outline=VU_BLUE, radius=8, width=2)
    d.rectangle((dx, dy, dx + dw, dy + 44), fill=VU_BLUE)
    d.text((dx + 18, dy + 11), "Authorised Access", fill=WHITE, font=F_H2)

    d.text((dx + 24, dy + 66), "Enter an authorised password to unlock elevated", fill=TEXT, font=F_REG)
    d.text((dx + 24, dy + 88), "access for this session:", fill=TEXT, font=F_REG)
    draw_box(d, (dx + 24, dy + 124, dx + dw - 24, dy + 162), fill=WHITE, outline=VU_BLUE, width=2)
    d.text((dx + 36, dy + 134), "••••••••••••", fill=TEXT, font=F_H2)

    draw_btn(d, (dx + dw - 240, dy + 216, dx + dw - 135, dy + 258), "Cancel", primary=False)
    draw_btn(d, (dx + dw - 120, dy + 216, dx + dw - 24, dy + 258), "Unlock", primary=True)

    # Info callout card below dialog
    draw_box(d, (220, 530, 1140, 690), fill=GOLD_BG, outline=(215, 175, 80), width=2)
    d.text((244, 548), "How to Trigger Login (Hidden from Normal Teachers):", fill=(115, 75, 0), font=F_H2)
    d.text((244, 582), "• Press  Ctrl + Shift + L  anywhere in the main window, OR", fill=TEXT, font=F_REG)
    d.text((244, 608), "• Double-click the subtle  v4.0.0  label in the bottom-right corner.", fill=TEXT, font=F_REG)
    d.text((244, 642), "Click  Log out  in the bottom-left bar (or close the app) to return to Normal Teacher mode immediately.", fill=TEXT, font=F_SM_B)

    draw_badge(d, w - 74, 27, 1)      # Settings button (Full Admin only)
    draw_badge(d, dx + 270, dy + 122, 2)  # Password field (masked)
    draw_badge(d, dx + dw - 72, dy + 212, 3)  # Unlock button
    draw_badge(d, 110, h - 18, 4)     # Session status + Log out
    draw_badge(d, w - 85, h - 18, 5)  # Subtle v4.0.0 trigger

    p = IMG_DIR / "03_hidden_login.png"
    img.save(p)
    return p

def render_sql_and_passwords():
    w, h = 1360, 780
    img, d = draw_window_frame(w, h, "Settings — VU Student Reporting V4 (Full Admin)", show_settings=False, session_text="Admin mode (Frank Offer)", show_version=True)

    # Tab strip
    tabs = ["SQL Connection", "Passwords & Access", "Database Imports", "General", "Email Settings", "Email Templates", "Profiling Units", "Thresholds", "Qualifications", "Teachers"]
    tx = 18
    for idx, t in enumerate(tabs):
        tw = max(92, len(t) * 8 + 18)
        active = idx in (0, 1)
        fill = WHITE if idx == 0 else ((232, 242, 252) if idx == 1 else (232, 236, 242))
        draw_box(d, (tx, 62, tx + tw, 94), fill=fill, outline=VU_BLUE if idx == 0 else BORDER, radius=4)
        d.text((tx + 8, 70), t, fill=VU_BLUE if active else TEXT, font=F_SM_B if active else F_SM)
        tx += tw + 4

    # Left half: SQL Connection panel
    draw_box(d, (18, 100, 675, 725), fill=WHITE, outline=VU_BLUE, width=2)
    d.text((36, 116), "SQL Connection (ElectrotechnologyHUB)", fill=VU_BLUE, font=F_H2)
    fields = [
        ("SQL Server:", "DEVSQLCENTRAL.AD.VU.EDU.AU"),
        ("Port:", "1433"),
        ("Database:", "ElectrotechnologyHUB"),
    ]
    y = 160
    for lbl, val in fields:
        d.text((36, y + 6), lbl, fill=TEXT, font=F_BOLD)
        draw_box(d, (165, y, 645, y + 34), fill=WHITE)
        d.text((176, y + 7), val, fill=TEXT, font=F_REG)
        y += 48

    d.text((165, 304), "Note: 'ElectrotechnologyReports' (V3.2 live) is blocked.", fill=RED, font=F_SM_B)
    d.text((36, 338), "Authentication:", fill=TEXT, font=F_BOLD)
    d.text((165, 338), "● Windows Authentication (default)", fill=TEXT, font=F_REG)
    d.text((165, 366), "○ SQL Server Login (DPAPI-encrypted password)", fill=MUTED, font=F_REG)

    d.text((36, 408), "Options:", fill=TEXT, font=F_BOLD)
    d.text((165, 408), "☑ Encrypt   ☑ Trust server certificate   ☑ Uses VPN", fill=TEXT, font=F_SM)

    draw_btn(d, (36, 466, 200, 508), "Test connection", primary=False)
    draw_btn(d, (214, 466, 445, 508), "Create missing SR tables", primary=False)
    draw_btn(d, (460, 466, 650, 508), "Save SQL connection", primary=True)

    draw_box(d, (36, 534, 650, 610), fill=(236, 250, 240), outline=GREEN)
    d.text((50, 548), "Status: Connected to DEVSQLCENTRAL.AD.VU.EDU.AU /", fill=GREEN, font=F_SM_B)
    d.text((50, 572), "ElectrotechnologyHUB. All 4 Student Reporting tables present.", fill=GREEN, font=F_SM)

    # Right half: Passwords & Access panel
    draw_box(d, (692, 100, 1342, 725), fill=WHITE, outline=VU_BLUE, width=2)
    d.text((710, 116), "Passwords & Access (PBKDF2-SHA256)", fill=VU_BLUE, font=F_H2)
    d.text((710, 148), "Stored hashed in ElectrotechnologyHUB (SAR_AccessPasswords).", fill=MUTED, font=F_SM)

    draw_btn(d, (710, 180, 865, 218), "Add password", primary=True)
    draw_btn(d, (880, 180, 1110, 218), "Edit / Change password", primary=False)
    draw_btn(d, (1125, 180, 1235, 218), "Remove", primary=False)

    # Table of password entries
    draw_box(d, (710, 238, 1322, 540), fill=WHITE)
    d.rectangle((710, 238, 1322, 272), fill=(236, 242, 250))
    d.text((724, 247), "Display Name", fill=VU_BLUE, font=F_SM_B)
    d.text((940, 247), "Access Level", fill=VU_BLUE, font=F_SM_B)
    d.text((1140, 247), "Last Updated", fill=VU_BLUE, font=F_SM_B)
    rows = [
        ("Frank Offer", "Full Admin", "19/12/2026 16:30"),
        ("Jordan Teacher", "Authorised Teacher", "19/12/2026 16:35"),
        ("Sam Coordinator", "Authorised Teacher", "19/12/2026 16:40"),
    ]
    ry = 286
    for n, lvl, dt in rows:
        d.text((724, ry), n, fill=TEXT, font=F_REG)
        d.text((940, ry), lvl, fill=VU_BLUE if lvl == "Full Admin" else GREEN, font=F_SM_B)
        d.text((1140, ry), dt, fill=MUTED, font=F_SM)
        d.line((714, ry + 30, 1318, ry + 30), fill=BORDER, width=1)
        ry += 42

    draw_box(d, (710, 560, 1322, 650), fill=GOLD_BG, outline=(215, 175, 80))
    d.text((724, 574), "Built-in Master Fallback Active", fill=(115, 75, 0), font=F_SM_B)
    d.text((724, 598), "V3.2's Settings password always unlocks Full Admin recovery", fill=TEXT, font=F_SM)
    d.text((724, 618), "even before SQL Server is configured.", fill=TEXT, font=F_SM)

    draw_badge(d, 405, 158, 1)  # Server / Port / DB
    draw_badge(d, 380, 336, 2)  # Auth & VPN options
    draw_badge(d, 118, 462, 3)  # Test connection
    draw_badge(d, 555, 462, 4)  # Save SQL connection
    draw_badge(d, 788, 176, 5)  # Add / Edit / Remove passwords
    draw_badge(d, 1020, 315, 6) # Access levels table

    p = IMG_DIR / "04_sql_and_passwords.png"
    img.save(p)
    return p

def render_imports_and_email():
    w, h = 1360, 780
    img, d = draw_window_frame(w, h, "Settings — Database Imports & Email Delivery (Full Admin)", show_settings=False, session_text="Admin mode (Frank Offer)", show_version=True)

    # Left half: Database Imports (strictly inside Settings!)
    draw_box(d, (18, 70, 710, 725), fill=WHITE, outline=VU_BLUE, width=2)
    d.text((36, 86), "Database Imports (Inside Settings Only)", fill=VU_BLUE, font=F_H2)
    d.text((36, 118), "Writes directly to ElectrotechnologyHUB so V4 & Hub stay in sync.", fill=MUTED, font=F_SM)

    draw_btn(d, (36, 154, 245, 196), "Import Agreements file", primary=False)
    draw_btn(d, (260, 154, 480, 196), "Import Unit Report file", primary=False)
    draw_btn(d, (495, 154, 690, 196), "Import Updates List", primary=False)

    # Drag and drop box
    draw_box(d, (36, 222, 690, 360), fill=(242, 247, 255), outline=VU_BLUE, width=2)
    d.text((150, 266), "Drag & Drop Agreements or Unit Report workbook here", fill=VU_BLUE, font=F_H2)
    d.text((195, 300), "(Directly from Outlook email or Windows Explorer)", fill=MUTED, font=F_SM)

    # Import log
    d.text((36, 382), "Import Log:", fill=TEXT, font=F_BOLD)
    draw_box(d, (36, 408, 690, 700), fill=(250, 251, 253))
    logs = [
        "Ready — drop an Agreements or Unit Report workbook above, or click a button.",
        "Agreements Monitoring headers detected automatically.",
        "Unit Report headers detected automatically.",
        "Updates.csv sets Student Database and Units Database dates.",
    ]
    ly = 424
    for ln in logs:
        d.text((48, ly), ln, fill=TEXT, font=F_SM)
        ly += 28

    # Right half: Email Settings & Other Tabs
    draw_box(d, (728, 70, 1342, 410), fill=WHITE, outline=VU_BLUE, width=2)
    d.text((746, 86), "Email Delivery (This PC Only)", fill=VU_BLUE, font=F_H2)
    d.text((746, 126), "● Generate email — open as Outlook draft (default)", fill=TEXT, font=F_BOLD)
    d.text((746, 158), "○ Send automatically (opt-in for this PC only)", fill=MUTED, font=F_REG)
    d.text((746, 196), "Routing addresses & global signature are shared in SQL:", fill=MUTED, font=F_SM)
    d.text((746, 226), "• Admin / Apptrain / Trades To & CC addresses", fill=TEXT, font=F_SM)
    d.text((746, 252), "• Global banner signature or Outlook default signature", fill=TEXT, font=F_SM)
    draw_btn(d, (746, 326, 930, 368), "Save addresses", primary=True)

    draw_box(d, (728, 428, 1342, 725), fill=WHITE, outline=BORDER, width=2)
    d.text((746, 444), "Additional Full Admin Settings Tabs", fill=VU_BLUE, font=F_H2)
    other_tabs = [
        "• Email Templates — edit notice templates & Profiling Correspondence",
        "• Profiling Units — tick boxes per unit for Profiling Correspondence",
        "• Thresholds — SWP/LET, LEP, and DV percentage thresholds",
        "• Authority Emails — Authority to Sit email wording & defaults",
        "• Qualifications — UEE30820 and successor qualifications",
        "• Teachers — add, edit, or remove teachers in SAR_TeacherList",
        "• Branding & Exemplar — VU logo and Exemplar API settings",
    ]
    oy = 482
    for ot in other_tabs:
        d.text((746, oy), ot, fill=TEXT, font=F_SM)
        oy += 32

    draw_badge(d, 140, 150, 1)  # Agreements / Unit Report buttons
    draw_badge(d, 592, 150, 2)  # Updates List button
    draw_badge(d, 363, 220, 3)  # Drag & drop zone
    draw_badge(d, 860, 124, 4)  # Email Delivery (Generate default)
    draw_badge(d, 980, 444, 5)  # Other Full Admin settings tabs

    p = IMG_DIR / "05_imports_and_email.png"
    img.save(p)
    return p

def build_pdf():
    imgs = [
        render_teacher_home(),
        render_student_units(),
        render_hidden_login(),
        render_sql_and_passwords(),
        render_imports_and_email(),
    ]

    s = getSampleStyleSheet()
    vu = HexColor("#005493")
    muted = HexColor("#55606E")
    s.add(ParagraphStyle("VTitle", parent=s["Title"], fontName="Helvetica-Bold", fontSize=20, textColor=vu, leading=24, spaceAfter=6, alignment=TA_LEFT))
    s.add(ParagraphStyle("VSub", parent=s["Normal"], fontSize=10.5, textColor=muted, leading=14, spaceAfter=12))
    s.add(ParagraphStyle("VH", parent=s["Heading2"], fontName="Helvetica-Bold", fontSize=13.5, textColor=vu, spaceBefore=6, spaceAfter=6))
    s.add(ParagraphStyle("VB", parent=s["Normal"], fontSize=9.5, leading=13, spaceAfter=5))
    s.add(ParagraphStyle("VC", parent=s["Normal"], fontSize=8.8, leading=12, spaceAfter=3))

    def footer(c, doc):
        c.saveState()
        c.setFont("Helvetica", 8)
        c.setFillColor(muted)
        c.drawString(16 * mm, 10 * mm, "VU Student Reporting V4 (4.0.0)  —  User Guide")
        c.drawRightString(A4[0] - 16 * mm, 10 * mm, f"Page {doc.page}")
        c.restoreState()

    doc = SimpleDocTemplate(
        str(OUT_PDF),
        pagesize=A4,
        leftMargin=16 * mm,
        rightMargin=16 * mm,
        topMargin=14 * mm,
        bottomMargin=16 * mm,
        title="VU Student Reporting V4 User Guide",
    )

    story = []
    # Page 1: Cover & Overview
    story.append(Paragraph("VU Student Reporting — Version 4.0.0", s["VTitle"]))
    story.append(Paragraph("Standalone Windows Desktop User Guide (SQL Server — ElectrotechnologyHUB)", s["VSub"]))
    story.append(Paragraph(
        "VU Student Reporting V4 upgrades the standalone V3.2 teacher reporting workflow to the modern VU Student Reporting interface "
        "while connecting directly to the shared <b>ElectrotechnologyHUB</b> SQL Server database. Any student notices, unit ticks, "
        "imports, qualifications, or templates updated in V4 stay immediately in sync with Electrotechnology Hub — while live V3.2's "
        "<b>ElectrotechnologyReports</b> database is explicitly blocked so V3.2 is never touched.", s["VB"]))
    story.append(Spacer(1, 6))

    story.append(Paragraph("Access Levels at a Glance", s["VH"]))
    tbl_data = [
        ["Mode", "How to Enter", "What You Can Do"],
        ["Normal Teacher\n(Default on startup)", "Open the app — no login prompt and no visible Login button.", "Select Block Groups & students, view Student Summary, open Check Students Units (read-only ticks & profiling %), preview and create Outlook draft notices."],
        ["Authorised Teacher", "Press Ctrl+Shift+L or double-click v4.0.0 (bottom-right) and enter an Authorised Teacher password.", "Everything above PLUS tick/untick student units without re-prompting, generate & sign Authority to Sit letters, and send Email Profiling Correspondence. Settings & Imports remain hidden."],
        ["Full Admin", "Press Ctrl+Shift+L or double-click v4.0.0 and enter a Full Admin password (or the built-in master fallback).", "Everything above PLUS the Settings button appears in the top bar: SQL Connection, Passwords & Access, Database Imports, Email Settings/Templates, Profiling Units, Thresholds, Qualifications, Teachers, Branding & Exemplar."],
    ]
    t = Table(tbl_data, colWidths=[38 * mm, 52 * mm, 88 * mm])
    t.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, 0), vu),
        ("TEXTCOLOR", (0, 0), (-1, 0), white),
        ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
        ("FONTSIZE", (0, 0), (-1, -1), 8.8),
        ("LEADING", (0, 0), (-1, -1), 12),
        ("GRID", (0, 0), (-1, -1), 0.5, HexColor("#C3CEDC")),
        ("VALIGN", (0, 0), (-1, -1), "TOP"),
        ("ROWBACKGROUNDS", (0, 1), (-1, -1), [HexColor("#FFFFFF"), HexColor("#F4F7FB")]),
        ("LEFTPADDING", (0, 0), (-1, -1), 6),
        ("RIGHTPADDING", (0, 0), (-1, -1), 6),
        ("TOPPADDING", (0, 0), (-1, -1), 6),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 6),
    ]))
    story.append(t)
    story.append(Spacer(1, 10))
    story.append(Paragraph("First-Run Checklist for Administrators", s["VH"]))
    story.append(Paragraph("1. Install with <b>VU-Student-Reporting-V4.msi</b>: double-click it and click <b>Install</b>. It installs just for you in "
        "%LOCALAPPDATA%\\Programs\\VU Student Reporting V4, with Start menu and desktop shortcuts, and <b>no administrator is needed</b>. "
        "You can also run <b>VU-Student-Reporting-V4.exe</b> directly (single-file Windows app, no installer required).", s["VB"]))
    story.append(Paragraph("<b>What's updated in V4:</b> the Cert III teachers from Electrotechnology Hub are loaded automatically into the Teacher dropdown, "
        "Settings › Teachers and the Authority to Sit signers (teachers you add or edit in Settings › Teachers are saved in Student Reporting only). "
        "In <b>Search Student ID</b>, click a result with the mouse to select that student, or use the Up/Down arrows and Enter. "
        "The main window has a vertical scroll bar and resizes to fit your screen, so <b>Notes</b> and <b>Submit</b> can always be reached.", s["VB"]))
    story.append(Paragraph("2. Press <b>Ctrl+Shift+L</b> (or double-click <b>v4.0.0</b> in the bottom-right corner) and unlock with your Full Admin password.", s["VB"]))
    story.append(Paragraph("3. Click <b>Settings › SQL Connection</b>, verify the SQL Server address and <b>ElectrotechnologyHUB</b> database, and click <b>Test connection</b>.", s["VB"]))
    story.append(Paragraph("4. Open <b>Settings › Passwords & Access</b> to add named Full Admin or Authorised Teacher passwords (stored hashed in SQL for all PCs).", s["VB"]))
    story.append(Paragraph("5. Click <b>Log out</b> in the bottom-left status bar when finished to return to Normal Teacher mode.", s["VB"]))

    # Helper to add one full-colour annotated screen + callout table on one page
    def add_screen_page(title, img_path, callouts):
        story.append(PageBreak())
        story.append(Paragraph(title, s["VH"]))
        story.append(RLImage(str(img_path), width=178 * mm, height=102 * mm))
        story.append(Spacer(1, 6))
        rows = [[Paragraph(f"<b>{num}</b>", s["VC"]), Paragraph(f"<b>{name}:</b> {desc}", s["VC"])] for num, name, desc in callouts]
        ct = Table(rows, colWidths=[10 * mm, 168 * mm])
        ct.setStyle(TableStyle([
            ("VALIGN", (0, 0), (-1, -1), "TOP"),
            ("BACKGROUND", (0, 0), (0, -1), HexColor("#FCECEC")),
            ("TEXTCOLOR", (0, 0), (0, -1), HexColor("#B92626")),
            ("ALIGN", (0, 0), (0, -1), "CENTER"),
            ("GRID", (0, 0), (-1, -1), 0.35, HexColor("#D8E0EA")),
            ("LEFTPADDING", (0, 0), (-1, -1), 5),
            ("RIGHTPADDING", (0, 0), (-1, -1), 5),
            ("TOPPADDING", (0, 0), (-1, -1), 3.5),
            ("BOTTOMPADDING", (0, 0), (-1, -1), 3.5),
        ]))
        story.append(ct)

    add_screen_page("1. Main Window — Normal Teacher Mode (No Login Required)", imgs[0], [
        ("1", "VU Blue Header", "Clean teacher workspace. No Login button, no Settings button, and no Database Import buttons appear in Normal Teacher mode."),
        ("2", "Block Group Selector", "Choose a block group to load its active students from ElectrotechnologyHUB."),
        ("3", "Search Student ID", "Jump directly to any student by typing their VU Student ID, name or email. Click a result in the list with the mouse to select that student, or use the Up/Down arrows and Enter."),
        ("4", "Student Selector", "Pick one or more students to report on."),
        ("5", "Check Students Units", "Opens the Student Units window showing unit completion ticks and Exemplar profiling percentages (read-only in Normal Teacher mode)."),
        ("6", "Notice Subject & Fields", "Choose the notice template, teacher name, attendance/engagement ratings, and free-text notes. The Teacher dropdown lists the Cert III teachers from Electrotechnology Hub automatically. If the window is small, use the scroll bar on the right to reach Notes and Submit."),
        ("7", "Preview email", "Preview the exact formatted email before opening it in Outlook."),
        ("8", "Submit", "Creates an editable Outlook draft by default (Send automatically is opt-in per PC inside Full Admin Settings)."),
        ("9", "Student Summary", "Read-only summary of qualification, employer, completed units, profiling average, and notice counts."),
        ("10", "Subtle Version Label (v4.0.0)", "Hidden admin/authorised unlock trigger: double-click v4.0.0 (or press Ctrl+Shift+L) to open the password prompt."),
    ])

    add_screen_page("2. Student Units Window — Aligned Columns & Authorised Controls", imgs[1], [
        ("1", "Refresh Profiling", "Reloads live Experience (Exp%) and Demonstration (Demo%) profiling figures from Exemplar."),
        ("2", "Aligned Unit Columns", "Includes the column-alignment fix so Exp%, Demo%, and unit checkboxes stay neatly aligned at 100%–150% DPI."),
        ("3", "Unit Checkboxes", "Read-only in Normal Teacher mode. Editable without re-prompting once unlocked as Authorised Teacher or Full Admin."),
        ("4", "Authorised Teacher Picker", "Visible only when unlocked as Authorised Teacher or Full Admin. Sign under your own name or pick another authorised signer."),
        ("5", "Generate Authority to Sit", "Hidden in Normal Teacher mode. Generates the Authority to Sit PDF letter and saves it to the configured folder and SQL."),
        ("6", "Email Profiling Correspondence", "Hidden in Normal Teacher mode. Composes the customisable Profiling Correspondence email listing ticked units below target."),
    ])

    add_screen_page("3. Hidden Access Unlock & Session Status (Admin Section)", imgs[2], [
        ("1", "Settings Button (Full Admin Only)", "Appears in the top-right VU Blue bar only while logged in as Full Admin. Hidden for Normal Teachers and Authorised Teachers."),
        ("2", "Authorised Access Password Box", "Opened ONLY via Ctrl+Shift+L or double-clicking v4.0.0. Checks PBKDF2-SHA256 hashes in ElectrotechnologyHUB, with the built-in master fallback for Full Admin recovery."),
        ("3", "Unlock Button", "Starts an elevated session (Full Admin or Authorised Teacher) until you click Log out or close the app."),
        ("4", "Session Indicator & Log out", "Appears in the bottom-left bar only while logged in (e.g. Admin mode (Name) — Log out). Click Log out to return to Normal Teacher mode immediately."),
        ("5", "Subtle v4.0.0 Label", "Remains unobtrusive in the bottom-right corner so teachers never think a login is required."),
    ])

    add_screen_page("4. Settings — SQL Connection & Passwords & Access (Full Admin)", imgs[3], [
        ("1", "Server, Port & Database", "Defaults to DEVSQLCENTRAL.AD.VU.EDU.AU, port 1433, database ElectrotechnologyHUB. V3.2's ElectrotechnologyReports database is explicitly blocked."),
        ("2", "Authentication & VPN Options", "Windows Authentication is the default. Optional SQL Server Login stores its password per Windows user using DPAPI encryption. Uses VPN is ticked by default."),
        ("3", "Test connection & Create Tables", "Tests SQL connectivity and checks all 4 Student Reporting tables (SrLists, SrItems, SrFolders, SrFiles). Create missing SR tables safely creates any missing table without touching existing data."),
        ("4", "Save SQL connection", "Validates settings, saves locally to %LOCALAPPDATA%\VUStudentReporting-V4\, and reconnects immediately."),
        ("5", "Add / Edit / Remove Passwords", "Full Admins can create, rename, change passwords, switch access levels, or remove entries stored as salted PBKDF2-SHA256 hashes in SAR_AccessPasswords."),
        ("6", "Access Levels & Master Fallback", "Assign each password as Full Admin or Authorised Teacher. The built-in master fallback remains active as Full Admin so you can never be locked out."),
    ])

    add_screen_page("5. Settings — Database Imports & Email Delivery (Full Admin)", imgs[4], [
        ("1", "Agreements & Unit Report Imports", "Located strictly inside Full Admin Settings (never on the main page). Imports write directly to ElectrotechnologyHUB so V4 and Electrotechnology Hub stay in sync."),
        ("2", "Import Updates List", "Imports Updates.csv to update the Student Database and Units Database 'Current as of' dates."),
        ("3", "Drag-and-Drop Import Area", "Drag Agreements or Unit Report workbooks directly from Outlook or Windows Explorer; headers are detected automatically."),
        ("4", "Email Delivery (This PC Only)", "Defaults to Generate email (opens an Outlook draft). Send automatically is opt-in per install and stored only on this PC."),
        ("5", "Additional Admin Settings Tabs", "Email Templates (including Profiling Correspondence), Profiling Units checkboxes, LEA Thresholds, Authority Emails, Qualifications, Teachers, Branding, and Exemplar API. Settings › Teachers shows the Cert III teachers loaded from Electrotechnology Hub (Source: Hub) together with teachers added in V4; Add, Edit and Remove only change Student Reporting's own list, never the Hub's teacher records."),
    ])

    doc.build(story, onFirstPage=footer, onLaterPages=footer)
    print("Generated PDF:", OUT_PDF, "bytes:", OUT_PDF.stat().st_size)

if __name__ == "__main__":
    build_pdf()
