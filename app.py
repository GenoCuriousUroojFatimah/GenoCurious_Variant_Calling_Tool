"""
GenoCurious Variant Calling Tool by Urooj Fatimah - one desktop window for all lab scripts.

Tools are listed in tools.json, scripts live in the scripts folder.
To add a new tool: put the script in scripts/ and add an entry in tools.json.
"""

import json
import math
import re
import sys
import time
from datetime import datetime
from pathlib import Path

from PySide6.QtCore import Qt, QPointF, QProcess, QProcessEnvironment, QSettings, QTimer, QUrl
from PySide6.QtGui import (
    QAction, QBrush, QColor, QDesktopServices, QFont, QIcon, QLinearGradient, QPainter,
    QPen, QPixmap, QPolygonF, QTextCursor,
)
from PySide6.QtWidgets import (
    QApplication, QDialog, QDialogButtonBox, QFileDialog, QFormLayout, QFrame,
    QHBoxLayout, QLabel, QLineEdit, QListWidget, QMainWindow, QMenu, QMessageBox,
    QPlainTextEdit, QPushButton, QStackedWidget, QTableWidget, QTableWidgetItem,
    QVBoxLayout, QWidget, QHeaderView,
)

APP_NAME = "GenoCurious Variant Calling Tool"
APP_AUTHOR = "Urooj Fatimah"
APP_FULL = f"{APP_NAME} by {APP_AUTHOR}"
APP_DIR = Path(sys.executable).parent if getattr(sys, "frozen", False) else Path(__file__).resolve().parent
SCRIPTS_DIR = APP_DIR / "scripts"
TOOLS_FILE = APP_DIR / "tools.json"
HISTORY_FILE = Path.home() / ".lab_tools_history.jsonl"

DEFAULTS = {"win_python": "py", "wsl_python": "python3", "wsl_distro": ""}


# ----------------------------------------------------------------- helpers
def to_wsl(path):
    """C:\\Users\\me\\file.xlsx  ->  /mnt/c/Users/me/file.xlsx"""
    p = str(path)
    m = re.match(r"^([A-Za-z]):[\\/](.*)$", p)
    if m:
        return f"/mnt/{m.group(1).lower()}/" + m.group(2).replace("\\", "/")
    return p.replace("\\", "/")


def stylesheet(dark):
    if dark:
        bg, panel, text, muted = "#261727", "#33203a", "#fbeaf4", "#cfa7c4"
        accent, accent2, field, border, log_bg = "#ff5fa2", "#b57bff", "#3d2646", "#5b3a66", "#1c1020"
    else:
        bg, panel, text, muted = "#fff3f9", "#ffffff", "#4a2043", "#9b6f93"
        accent, accent2, field, border, log_bg = "#f0509a", "#a66bff", "#ffffff", "#f6c9de", "#fffafd"
    grad = f"qlineargradient(x1:0, y1:0, x2:1, y2:0, stop:0 {accent}, stop:1 {accent2})"
    return f"""
    QWidget {{ background: {bg}; color: {text}; font-size: 13px; }}
    QListWidget {{ background: {panel}; border: 1px solid {border}; border-radius: 14px; padding: 8px; outline: none; }}
    QListWidget::item {{ padding: 10px 10px; border-radius: 10px; }}
    QListWidget::item:hover {{ background: {field}; }}
    QListWidget::item:selected {{ background: {grad}; color: white; }}
    QLineEdit {{ background: {field}; border: 1px solid {border}; border-radius: 9px; padding: 7px; }}
    QLineEdit:focus {{ border: 1px solid {accent}; }}
    QPlainTextEdit {{ background: {log_bg}; border: 1px solid {border}; border-radius: 12px; padding: 8px; }}
    QPushButton {{ background: {panel}; border: 1px solid {border}; border-radius: 10px; padding: 8px 16px; }}
    QPushButton:hover {{ border-color: {accent}; color: {accent}; }}
    QPushButton:disabled {{ color: {muted}; }}
    QPushButton#run {{ background: {grad}; color: white; border: none; font-weight: bold; }}
    QPushButton#run:hover {{ color: white; }}
    QPushButton#run:disabled {{ background: {border}; color: {muted}; }}
    QLabel#title {{ font-size: 20px; font-weight: bold; color: {accent}; }}
    QLabel#muted {{ color: {muted}; }}
    QLabel#badge {{ background: {panel}; border: 1px solid {border}; border-radius: 10px; padding: 2px 12px; color: {muted}; }}
    QLabel#bannerTitle {{ background: transparent; color: {accent}; font-family: "Segoe Script"; font-size: 34px; font-weight: bold; }}
    QLabel#bannerSub {{ background: transparent; color: {text}; font-size: 14px; }}
    QTableWidget {{ background: {panel}; border: 1px solid {border}; border-radius: 12px; gridline-color: {border}; }}
    QHeaderView::section {{ background: {panel}; border: none; padding: 6px; font-weight: bold; color: {accent}; }}
    QPushButton#optionsBtn {{
        background: {panel}; color: {accent}; border: 1px solid {border}; border-radius: 12px;
        padding: 9px 16px; text-align: center;
        font-family: "Segoe UI Semibold", "Segoe UI"; font-size: 15px; font-weight: 600;
    }}
    QPushButton#optionsBtn:hover {{ border-color: {accent}; }}
    QPushButton#optionsBtn::menu-indicator {{ image: none; width: 0px; }}
    QMenu {{ background: {panel}; border: 1px solid {border}; border-radius: 10px; padding: 6px; }}
    QMenu::item {{ padding: 8px 28px 8px 16px; border-radius: 7px; font-size: 13px; }}
    QMenu::item:selected {{ background: {grad}; color: white; }}
    QMenu::separator {{ height: 1px; background: {border}; margin: 6px 10px; }}
    QScrollBar:vertical {{ background: transparent; width: 10px; margin: 2px; }}
    QScrollBar::handle:vertical {{ background: {border}; border-radius: 5px; min-height: 28px; }}
    QScrollBar::handle:vertical:hover {{ background: {accent}; }}
    QScrollBar::add-line:vertical, QScrollBar::sub-line:vertical {{ height: 0px; }}
    QFrame[frameShape="5"] {{ color: {border}; }}
    """


def load_tools():
    with open(TOOLS_FILE, encoding="utf-8") as f:
        return json.load(f)


def log_history(entry):
    try:
        with open(HISTORY_FILE, "a", encoding="utf-8") as f:
            f.write(json.dumps(entry) + "\n")
    except OSError:
        pass


# ----------------------------------------------------------------- artwork
# Everything below ART-BEGIN / ART-END is plain geometry (no Qt): each function returns a list
# of drawing primitives that draw_primitives() paints with QPainter.
#   ("poly", [(x, y), ...], (r, g, b, a))            filled polygon
#   ("line", [(x, y), ...], (r, g, b, a), width)     stroked line
#   ("circle", cx, cy, radius, (r, g, b, a))         filled circle
# ART-BEGIN
PALETTE = {
    True: {"pink": (255, 95, 162), "lav": (181, 123, 255), "peach": (255, 176, 140),
           "mint": (120, 230, 200), "outline": (255, 255, 255), "shine": (255, 255, 255)},
    False: {"pink": (240, 80, 154), "lav": (166, 107, 255), "peach": (255, 150, 110),
            "mint": (70, 200, 170), "outline": (150, 90, 200), "shine": (255, 255, 255)},
}


def _a(color, alpha):
    return (color[0], color[1], color[2], int(alpha))


def _rot_pts(points, cx, cy, deg):
    if not deg:
        return list(points)
    a = math.radians(deg)
    ca, sa = math.cos(a), math.sin(a)
    return [(cx + (x - cx) * ca - (y - cy) * sa, cy + (x - cx) * sa + (y - cy) * ca) for x, y in points]


def _rot_prims(prims, cx, cy, deg):
    if not deg:
        return prims
    out = []
    for pr in prims:
        if pr[0] == "circle":
            (nx, ny), = _rot_pts([(pr[1], pr[2])], cx, cy, deg)
            out.append(("circle", nx, ny, pr[3], pr[4]))
        elif pr[0] == "poly":
            out.append(("poly", _rot_pts(pr[1], cx, cy, deg), pr[2]))
        else:
            out.append(("line", _rot_pts(pr[1], cx, cy, deg), pr[2], pr[3]))
    return out


def _rounded_rect(x, y, w, h, r, steps=6):
    r = min(r, w / 2.0, h / 2.0)
    pts = []
    for cx, cy, a0 in ((x + w - r, y + r, -90), (x + w - r, y + h - r, 0),
                       (x + r, y + h - r, 90), (x + r, y + r, 180)):
        for i in range(steps + 1):
            a = math.radians(a0 + 90.0 * i / steps)
            pts.append((cx + r * math.cos(a), cy + r * math.sin(a)))
    return pts


def _heart(cx, cy, size):
    pts = []
    for i in range(41):
        t = 2 * math.pi * i / 40
        x = 16 * math.sin(t) ** 3
        y = -(13 * math.cos(t) - 5 * math.cos(2 * t) - 2 * math.cos(3 * t) - math.cos(4 * t))
        pts.append((cx + x * size / 34.0, cy + (y - 2.5) * size / 34.0))
    return pts


def _sparkle(cx, cy, r):
    pts = []
    for i in range(8):
        rr = r if i % 2 == 0 else r * 0.28
        a = math.radians(-90 + 45 * i)
        pts.append((cx + rr * math.cos(a), cy + rr * math.sin(a)))
    return pts


def _u_shape(cx, yc, r, y_top, steps=10):
    """Open-top U: down the left side, round the bottom, up the right side."""
    pts = [(cx - r, y_top)]
    for i in range(steps + 1):
        a = math.radians(180 - 180.0 * i / steps)
        pts.append((cx + r * math.cos(a), yc + r * math.sin(a)))
    pts.append((cx + r, y_top))
    return pts


def _tube(cx, base, w, h, level, liquid, outline, shine, tilt=0.0):
    """Upright test tube standing on y = base, level = how full (0..1), tilted about its foot."""
    r = w / 2.0
    top = base - h
    yc = base - r
    liq_top = min(base - level * h, yc - 3)
    ri = r - 2.2
    prims = [
        ("poly", _u_shape(cx, yc, r, top) , _a(outline, 38)),
        ("poly", _u_shape(cx, yc, ri, liq_top), _a(liquid, 215)),
        ("line", [(cx - ri, liq_top), (cx + ri, liq_top)], _a(shine, 120), 1.6),
        ("line", _u_shape(cx, yc, r, top), _a(outline, 200), 2.0),
        ("poly", _rounded_rect(cx - r - 3, top - 4, w + 6, 7, 3), _a(outline, 215)),
        ("line", [(cx - r + 4.5, top + 12), (cx - r + 4.5, yc - 4)], _a(shine, 120), 2.0),
    ]
    span = base - liq_top
    for fx, fy, fr in ((-0.28, 0.30, 0.17), (0.30, 0.52, 0.13), (-0.08, 0.74, 0.11)):
        prims.append(("circle", cx + fx * r * 2, liq_top + fy * span, r * fr * 2, _a(shine, 150)))
    return _rot_prims(prims, cx, base, tilt)


def _helix(x0, x1, cy, amp, turns, tilt, c1, c2, rung_colors):
    """Horizontal DNA double helix; the strand in front is thicker and brighter."""
    n = 96
    length = x1 - x0
    s1, s2, front = [], [], []
    for i in range(n + 1):
        t = 2 * math.pi * turns * i / n
        x = x0 + length * i / n
        s1.append((x, cy + amp * math.sin(t)))
        s2.append((x, cy - amp * math.sin(t)))
        front.append((math.cos(t) + 1) / 2.0)            # 1 = strand 1 in front
    ops = []                                              # (z, primitive)
    for i in range(n):
        f1 = (front[i] + front[i + 1]) / 2
        ops.append((f1, ("line", [s1[i], s1[i + 1]], _a(c1, 95 + 150 * f1), 1.6 + 2.8 * f1)))
        f2 = 1 - f1
        ops.append((f2, ("line", [s2[i], s2[i + 1]], _a(c2, 95 + 150 * f2), 1.6 + 2.8 * f2)))
    k = 0
    for i in range(3, n - 2, 4):
        (xa, ya), (xb, yb) = s1[i], s2[i]
        ca, cb = rung_colors[k % len(rung_colors)], rung_colors[(k + 1) % len(rung_colors)]
        mid = ((xa + xb) / 2, (ya + yb) / 2)
        ops.append((0.5, ("line", [(xa, ya), mid], _a(ca, 200), 2.2)))
        ops.append((0.5, ("line", [mid, (xb, yb)], _a(cb, 200), 2.2)))
        ops.append((0.52, ("circle", xa, ya, 2.4, _a(c1, 235))))
        ops.append((0.52, ("circle", xb, yb, 2.4, _a(c2, 235))))
        k += 2
    ops.sort(key=lambda o: o[0])
    return _rot_prims([o[1] for o in ops], (x0 + x1) / 2.0, cy, tilt)


def banner_art(w, h, dark):
    c = PALETTE[dark]
    prims = []
    for fx, fy, r, col, al in ((0.46, 0.30, 30, "pink", 26), (0.60, 0.80, 20, "lav", 30),
                               (0.78, 0.25, 24, "peach", 30), (0.90, 0.75, 16, "mint", 34)):
        prims.append(("circle", w * fx, h * fy, r, _a(c[col], al)))
    hx0, hx1 = max(w * 0.40, w - 660), w - 270
    if hx1 - hx0 > 170:
        prims += _helix(hx0, hx1, h * 0.52, h * 0.25, (hx1 - hx0) / 150.0, -7,
                        c["pink"], c["lav"], [c["peach"], c["mint"], c["pink"], c["lav"]])
        prims.append(("poly", _heart(hx0 - 16, h * 0.30, 13), _a(c["pink"], 215)))
        prims.append(("poly", _heart(hx1 + 18, h * 0.20, 9), _a(c["lav"], 215)))
        prims.append(("poly", _sparkle(hx0 + 70, h * 0.13, 8), _a(c["peach"], 235)))
        prims.append(("poly", _sparkle(hx1 - 50, h * 0.88, 7), _a(c["mint"], 235)))
    base = h - 9
    for dx, hh, col, lv, tilt in ((215, 0.74, "pink", 0.62, -6), (170, 0.86, "lav", 0.50, 0),
                                  (125, 0.70, "peach", 0.70, 5), (80, 0.80, "mint", 0.55, 10)):
        prims += _tube(w - dx, base, 24, hh * h, lv, c[col], c["outline"], c["shine"], tilt)
    prims.append(("poly", _sparkle(w - 36, h * 0.18, 9), _a(c["pink"], 235)))
    prims.append(("poly", _heart(w - 255, h * 0.84, 8), _a(c["peach"], 215)))
    return prims


def side_art(w, h, dark):
    c = PALETTE[dark]
    prims = []
    base = h - 16
    prims.append(("poly", _rounded_rect(12, base + 1, w - 24, 8, 4), _a(c["pink"], 170)))
    n = 5
    cols = ["pink", "lav", "peach", "mint", "pink"]
    heights = (62, 76, 66, 80, 58)
    levels = (0.60, 0.50, 0.68, 0.55, 0.62)
    tilts = (-4, 0, 3, -2, 6)
    for i in range(n):
        cx = 12 + (w - 24) * (i + 0.5) / n
        prims += _tube(cx, base, 20, heights[i], levels[i], c[cols[i]], c["outline"], c["shine"], tilts[i])
    prims.append(("poly", _heart(w * 0.17, h * 0.13, 11), _a(c["pink"], 215)))
    prims.append(("poly", _sparkle(w * 0.50, h * 0.10, 8), _a(c["lav"], 235)))
    prims.append(("poly", _heart(w * 0.84, h * 0.22, 8), _a(c["peach"], 215)))
    return prims
# ART-END


def draw_primitives(p, prims):
    for pr in prims:
        kind = pr[0]
        if kind == "poly":
            p.setPen(Qt.NoPen)
            p.setBrush(QColor(*pr[2]))
            p.drawPolygon(QPolygonF([QPointF(x, y) for x, y in pr[1]]))
        elif kind == "line":
            pen = QPen(QColor(*pr[2]))
            pen.setWidthF(pr[3])
            pen.setCapStyle(Qt.RoundCap)
            pen.setJoinStyle(Qt.RoundJoin)
            p.setPen(pen)
            p.setBrush(Qt.NoBrush)
            p.drawPolyline(QPolygonF([QPointF(x, y) for x, y in pr[1]]))
        elif kind == "circle":
            p.setPen(Qt.NoPen)
            p.setBrush(QColor(*pr[4]))
            p.drawEllipse(QPointF(pr[1], pr[2]), pr[3], pr[3])


class HeaderBanner(QWidget):
    """Top banner: app name on the left, DNA helix and test tubes on the right."""

    def __init__(self, dark):
        super().__init__()
        self.dark = dark
        self.setFixedHeight(112)
        lay = QVBoxLayout(self)
        lay.setContentsMargins(28, 10, 28, 12)
        lay.setSpacing(0)
        lay.addStretch()
        title = QLabel("GenoCurious")
        title.setObjectName("bannerTitle")
        sub = QLabel(f"Variant Calling Tool by {APP_AUTHOR}")
        sub.setObjectName("bannerSub")
        lay.addWidget(title)
        lay.addWidget(sub)
        lay.addStretch()

    def paintEvent(self, event):
        p = QPainter(self)
        try:
            p.setRenderHint(QPainter.Antialiasing, True)
            w, h = self.width(), self.height()
            if self.dark:
                stops = ("#4a2454", "#33203a", "#261727")
                line = ("#ff5fa2", "#b57bff")
            else:
                stops = ("#ffd2e6", "#ffe6f1", "#fff3f9")
                line = ("#f0509a", "#a66bff")
            g = QLinearGradient(0, 0, w, 0)
            g.setColorAt(0.0, QColor(stops[0]))
            g.setColorAt(0.55, QColor(stops[1]))
            g.setColorAt(1.0, QColor(stops[2]))
            p.fillRect(0, 0, w, h, QBrush(g))
            draw_primitives(p, banner_art(w, h, self.dark))
            g2 = QLinearGradient(0, 0, w, 0)
            g2.setColorAt(0.0, QColor(line[0]))
            g2.setColorAt(1.0, QColor(line[1]))
            p.fillRect(0, h - 3, w, 3, QBrush(g2))
        except Exception:
            pass
        finally:
            p.end()


class SideArt(QWidget):
    """Little test-tube rack at the bottom of the sidebar."""

    def __init__(self, dark):
        super().__init__()
        self.dark = dark
        self.setFixedHeight(118)

    def paintEvent(self, event):
        p = QPainter(self)
        try:
            p.setRenderHint(QPainter.Antialiasing, True)
            draw_primitives(p, side_art(self.width(), self.height(), self.dark))
        except Exception:
            pass
        finally:
            p.end()


def make_icon():
    """Small pink app icon with a white DNA helix and a heart (drawn, no image file needed)."""
    try:
        pm = QPixmap(64, 64)
        pm.fill(Qt.transparent)
        p = QPainter(pm)
        p.setRenderHint(QPainter.Antialiasing, True)
        g = QLinearGradient(0, 0, 64, 64)
        g.setColorAt(0.0, QColor("#ff5fa2"))
        g.setColorAt(1.0, QColor("#b57bff"))
        p.setPen(Qt.NoPen)
        p.setBrush(QBrush(g))
        p.drawPolygon(QPolygonF([QPointF(x, y) for x, y in _rounded_rect(2, 2, 60, 60, 16)]))
        white = (255, 255, 255)
        draw_primitives(p, _helix(12, 52, 32, 12, 1.5, -35, white, (255, 220, 240), [(255, 220, 240), white]))
        draw_primitives(p, [("poly", _heart(48, 14, 10), _a(white, 240))])
        p.end()
        return QIcon(pm)
    except Exception:
        return QIcon()


# ----------------------------------------------------------------- settings
class SettingsDialog(QDialog):
    def __init__(self, settings, parent=None):
        super().__init__(parent)
        self.setWindowTitle("Settings")
        self.settings = settings
        form = QFormLayout(self)
        self.win = QLineEdit(settings.value("win_python", DEFAULTS["win_python"]))
        self.wsl = QLineEdit(settings.value("wsl_python", DEFAULTS["wsl_python"]))
        self.distro = QLineEdit(settings.value("wsl_distro", DEFAULTS["wsl_distro"]))
        self.distro.setPlaceholderText("leave empty for default distro")
        form.addRow("Windows Python command", self.win)
        form.addRow("WSL Python command", self.wsl)
        form.addRow("WSL distro (optional)", self.distro)
        box = QDialogButtonBox(QDialogButtonBox.Ok | QDialogButtonBox.Cancel)
        box.accepted.connect(self.save)
        box.rejected.connect(self.reject)
        form.addRow(box)
        self.setMinimumWidth(420)

    def save(self):
        self.settings.setValue("win_python", self.win.text().strip() or DEFAULTS["win_python"])
        self.settings.setValue("wsl_python", self.wsl.text().strip() or DEFAULTS["wsl_python"])
        self.settings.setValue("wsl_distro", self.distro.text().strip())
        self.accept()


# ----------------------------------------------------------------- tool page
class ToolPage(QWidget):
    def __init__(self, tool, settings):
        super().__init__()
        self.tool = tool
        self.settings = settings
        self.fields = {}
        self.auto_values = {}
        self.started_at = 0.0
        self.stopped = False

        root = QVBoxLayout(self)
        root.setContentsMargins(24, 20, 24, 20)
        root.setSpacing(12)

        head = QHBoxLayout()
        title = QLabel(tool["name"])
        title.setObjectName("title")
        badge = QLabel("Runs in WSL" if tool["runner"] == "wsl" else "Runs in Windows")
        badge.setObjectName("badge")
        head.addWidget(title)
        head.addWidget(badge)
        head.addStretch()
        root.addLayout(head)

        desc = QLabel(tool.get("description", ""))
        desc.setObjectName("muted")
        desc.setWordWrap(True)
        root.addWidget(desc)

        form = QFormLayout()
        form.setLabelAlignment(Qt.AlignLeft)
        form.setSpacing(10)
        for spec in tool["inputs"]:
            edit = QLineEdit()
            edit.setPlaceholderText(spec.get("placeholder", ""))
            default = spec.get("default", "")
            if spec.get("remember"):
                default = settings.value(f"{tool['id']}/{spec['key']}", default)
            edit.setText(default)
            self.fields[spec["key"]] = edit

            row = QHBoxLayout()
            row.addWidget(edit)
            if spec["type"] in ("file", "files", "save", "dir"):
                btn = QPushButton("Browse")
                btn.clicked.connect(lambda _=False, s=spec: self.browse(s))
                row.addWidget(btn)
            form.addRow(spec["label"], row)
        root.addLayout(form)

        # outputs are filled in automatically from the "input" field
        if "input" in self.fields:
            self.fields["input"].textChanged.connect(self.refresh_autos)
        self.refresh_autos()

        buttons = QHBoxLayout()
        self.run_btn = QPushButton("Run")
        self.run_btn.setObjectName("run")
        self.run_btn.clicked.connect(self.run)
        self.stop_btn = QPushButton("Stop")
        self.stop_btn.setEnabled(False)
        self.stop_btn.clicked.connect(self.stop)
        buttons.addWidget(self.run_btn)
        buttons.addWidget(self.stop_btn)
        self.enter_btn = None
        if tool.get("needs_enter"):
            self.enter_btn = QPushButton(tool.get("enter_label", "Continue"))
            self.enter_btn.setEnabled(False)
            self.enter_btn.clicked.connect(self.send_enter)
            buttons.addWidget(self.enter_btn)
        buttons.addStretch()
        self.open_btn = QPushButton("Open output folder")
        self.open_btn.clicked.connect(self.open_output)
        self.clear_btn = QPushButton("Clear log")
        self.clear_btn.clicked.connect(lambda: self.log.clear())
        buttons.addWidget(self.open_btn)
        buttons.addWidget(self.clear_btn)
        root.addLayout(buttons)

        self.status = QLabel("Ready")
        self.status.setObjectName("muted")
        root.addWidget(self.status)

        self.log = QPlainTextEdit()
        self.log.setReadOnly(True)
        mono = QFont("Consolas")
        mono.setStyleHint(QFont.Monospace)
        self.log.setFont(mono)
        root.addWidget(self.log, 1)

        self.proc = QProcess(self)
        self.proc.setProcessChannelMode(QProcess.MergedChannels)
        env = QProcessEnvironment.systemEnvironment()
        env.insert("PYTHONUTF8", "1")
        env.insert("PYTHONIOENCODING", "utf-8")
        self.proc.setProcessEnvironment(env)
        self.proc.readyReadStandardOutput.connect(self.on_output)
        self.proc.finished.connect(self.on_finished)
        self.proc.errorOccurred.connect(self.on_error)

    # ---- inputs
    def value(self, key):
        return self.fields[key].text().strip()

    def start_dir(self, spec):
        current = self.value(spec["key"]).split("; ")[0]
        if current:
            p = Path(current)
            return str(p if spec["type"] == "dir" else p.parent)
        return self.settings.value(f"{self.tool['id']}/last_dir", str(Path.home() / "Desktop"))

    def browse(self, spec):
        start = self.start_dir(spec)
        t = spec["type"]
        if t == "file":
            path, _ = QFileDialog.getOpenFileName(self, spec["label"], start, spec.get("filter", "All files (*)"))
        elif t == "files":
            paths, _ = QFileDialog.getOpenFileNames(self, spec["label"], start, spec.get("filter", "All files (*)"))
            if paths:
                self.fields[spec["key"]].setText("; ".join(str(Path(p)) for p in paths))
                self.settings.setValue(f"{self.tool['id']}/last_dir", str(Path(paths[0]).parent))
            return
        elif t == "save":
            path, _ = QFileDialog.getSaveFileName(self, spec["label"], self.value(spec["key"]) or start,
                                                  spec.get("filter", "All files (*)"))
        else:
            path = QFileDialog.getExistingDirectory(self, spec["label"], start)
        if path:
            self.fields[spec["key"]].setText(str(Path(path)))
            self.settings.setValue(f"{self.tool['id']}/last_dir", str(Path(path).parent if t != "dir" else Path(path)))

    def refresh_autos(self):
        src = self.value("input") if "input" in self.fields else ""
        for spec in self.tool["inputs"]:
            tpl = spec.get("auto")
            if not tpl or not src:
                continue
            p = Path(src)
            new = str(Path(tpl.format(dir=str(p.parent), stem=p.stem)))
            edit = self.fields[spec["key"]]
            if edit.text() == "" or edit.text() == self.auto_values.get(spec["key"]):
                edit.setText(new)
                self.auto_values[spec["key"]] = new

    # ---- running
    def validate(self):
        any_keys = self.tool.get("require_any")
        if any_keys and not any(self.value(k) for k in any_keys):
            return "Please choose a folder, or pick specific files."
        for spec in self.tool["inputs"]:
            v = self.value(spec["key"])
            if not v:
                if spec.get("optional"):
                    continue
                return f"Please fill in: {spec['label']}"
            if spec["type"] == "files":
                for item in v.split("; "):
                    if not Path(item).is_file():
                        return f"File not found: {item}"
            if spec["type"] == "file" and not Path(v).is_file():
                return f"File not found: {v}"
            if spec["type"] == "dir" and not Path(v).is_dir():
                return f"Folder not found: {v}"
        script = SCRIPTS_DIR / self.tool["script"]
        if not script.is_file():
            return f"Script missing: {script}"
        return None

    def build_command(self):
        wsl = self.tool["runner"] == "wsl"
        script = SCRIPTS_DIR / self.tool["script"]
        args = []
        for spec in self.tool["inputs"]:
            v = self.value(spec["key"])
            if not v:
                continue
            if spec["type"] == "files":
                items = v.split("; ")
                if wsl:
                    items = [to_wsl(i) for i in items]
                args += [spec["flag"]] + items
                continue
            if wsl and spec["type"] in ("file", "save", "dir"):
                v = to_wsl(v)
            args += [spec["flag"], v]
        if wsl:
            program = "wsl.exe"
            cmd = []
            distro = self.settings.value("wsl_distro", DEFAULTS["wsl_distro"])
            if distro:
                cmd += ["-d", distro]
            cmd += ["-e", self.settings.value("wsl_python", DEFAULTS["wsl_python"]), "-u", to_wsl(script)] + args
        else:
            program = self.settings.value("win_python", DEFAULTS["win_python"])
            cmd = ["-u", str(script)] + args
        return program, cmd

    def run(self):
        problem = self.validate()
        if problem:
            QMessageBox.warning(self, APP_NAME, problem)
            return
        for spec in self.tool["inputs"]:
            if spec.get("remember"):
                self.settings.setValue(f"{self.tool['id']}/{spec['key']}", self.value(spec["key"]))
        program, args = self.build_command()
        self.write(f"--- {datetime.now():%H:%M:%S}  {self.tool['name']} ---\n")
        self.stopped = False
        self.started_at = time.time()
        self.set_running(True)
        self.proc.start(program, args)

    def stop(self):
        if self.proc.state() != QProcess.NotRunning:
            self.stopped = True
            if self.tool.get("graceful_stop"):
                # Ask the script to save its progress and exit by itself.
                self.proc.write(b"STOP\n")
                self.write("(Stop requested: saving progress, please wait...)\n")
                self.stop_btn.setEnabled(False)
                QTimer.singleShot(120000, self.force_kill)
            else:
                self.proc.terminate()
                QTimer.singleShot(1500, self.force_kill)

    def force_kill(self):
        if self.proc.state() != QProcess.NotRunning:
            self.proc.kill()

    def send_enter(self):
        if self.proc.state() == QProcess.Running:
            self.proc.write(b"\n")
            self.write("(Continue sent)\n")

    def set_running(self, running):
        self.run_btn.setEnabled(not running)
        self.stop_btn.setEnabled(running)
        if self.enter_btn:
            self.enter_btn.setEnabled(running)
        self.status.setText("Running..." if running else self.status.text())

    def write(self, text):
        self.log.moveCursor(QTextCursor.End)
        self.log.insertPlainText(text)
        self.log.moveCursor(QTextCursor.End)

    def on_output(self):
        self.write(bytes(self.proc.readAll()).decode("utf-8", "replace").replace("\x00", "").replace("\r\n", "\n"))

    def on_error(self, err):
        if err == QProcess.FailedToStart:
            runner = "wsl.exe" if self.tool["runner"] == "wsl" else "the Windows Python command"
            self.write(f"Could not start {runner}. Check Settings and that it works in a terminal.\n")
            self.status.setText("Could not start")
            self.set_running(False)

    def on_finished(self, code, _status):
        secs = int(time.time() - self.started_at)
        if self.stopped:
            result = "Stopped"
        elif code == 0:
            result = "Finished"
        else:
            result = f"Failed (exit code {code})"
        self.status.setText(f"{result} in {secs}s")
        self.write(f"--- {result} ---\n\n")
        self.set_running(False)
        log_history({"time": datetime.now().strftime("%Y-%m-%d %H:%M:%S"), "tool": self.tool["name"],
                     "result": result, "seconds": secs})

    # ---- output folder
    def open_output(self):
        if "open" in self.tool:
            vals = {k: self.value(k) for k in self.fields}
            if vals.get("folder"):
                folder = Path(self.tool["open"].format(**vals))
            else:
                first = next((v.split("; ")[0] for k, v in vals.items() if v and k == "files"), "")
                folder = Path(first).parent / "Highlighted_Extracted" if first else None
        else:
            save = next((s for s in self.tool["inputs"] if s["type"] == "save"), None)
            folder = Path(self.value(save["key"])).parent if save and self.value(save["key"]) else None
        if folder and folder.is_dir():
            QDesktopServices.openUrl(QUrl.fromLocalFile(str(folder)))
        else:
            QMessageBox.information(self, APP_NAME, "The output folder does not exist yet. Run the tool first.")


# ----------------------------------------------------------------- history
class HistoryPage(QWidget):
    def __init__(self):
        super().__init__()
        lay = QVBoxLayout(self)
        lay.setContentsMargins(24, 20, 24, 20)
        title = QLabel("Run history")
        title.setObjectName("title")
        lay.addWidget(title)
        self.table = QTableWidget(0, 4)
        self.table.setHorizontalHeaderLabels(["Time", "Tool", "Result", "Seconds"])
        self.table.horizontalHeader().setSectionResizeMode(QHeaderView.Stretch)
        self.table.setEditTriggers(QTableWidget.NoEditTriggers)
        self.table.verticalHeader().setVisible(False)
        lay.addWidget(self.table)

    def refresh(self):
        rows = []
        if HISTORY_FILE.is_file():
            for line in HISTORY_FILE.read_text(encoding="utf-8").splitlines()[-200:]:
                try:
                    rows.append(json.loads(line))
                except ValueError:
                    continue
        rows.reverse()
        self.table.setRowCount(len(rows))
        for i, r in enumerate(rows):
            for j, key in enumerate(["time", "tool", "result", "seconds"]):
                self.table.setItem(i, j, QTableWidgetItem(str(r.get(key, ""))))


# ----------------------------------------------------------------- main window
class MainWindow(QMainWindow):
    def __init__(self):
        super().__init__()
        self.setWindowTitle(APP_FULL)
        self.setMinimumSize(900, 560)
        self.resize(1100, 760)
        self.settings = QSettings("LabTools", "LabToolsApp")
        self.dark = self.settings.value("dark", "true") == "true"

        central = QWidget()
        outer = QVBoxLayout(central)
        outer.setContentsMargins(0, 0, 0, 0)
        outer.setSpacing(0)
        self.banner = HeaderBanner(self.dark)
        outer.addWidget(self.banner)
        body = QWidget()
        outer.addWidget(body, 1)
        lay = QHBoxLayout(body)
        lay.setContentsMargins(0, 0, 0, 0)
        lay.setSpacing(0)

        side = QWidget()
        side.setFixedWidth(250)
        sl = QVBoxLayout(side)
        sl.setContentsMargins(12, 14, 12, 8)
        sl.setSpacing(10)
        # The Options menu sits directly above the tool list.
        self.options_btn = QPushButton("Options  \u25BE")
        self.options_btn.setObjectName("optionsBtn")
        self.options_btn.setCursor(Qt.PointingHandCursor)
        self.options_menu = QMenu(self.options_btn)
        self.options_btn.setMenu(self.options_menu)
        sl.addWidget(self.options_btn)
        self.list = QListWidget()
        self.list.setHorizontalScrollBarPolicy(Qt.ScrollBarAlwaysOff)
        self.list.setTextElideMode(Qt.ElideRight)
        sl.addWidget(self.list, 1)
        self.side_art = SideArt(self.dark)
        sl.addWidget(self.side_art)
        lay.addWidget(side)

        line = QFrame()
        line.setFrameShape(QFrame.VLine)
        lay.addWidget(line)

        self.stack = QStackedWidget()
        lay.addWidget(self.stack, 1)
        self.setCentralWidget(central)

        try:
            tools = load_tools()
        except (OSError, ValueError) as e:
            QMessageBox.critical(self, APP_NAME, f"Could not read tools.json:\n{e}")
            tools = []
        for tool in tools:
            self.list.addItem(tool["name"])
            self.stack.addWidget(ToolPage(tool, self.settings))
        self.history = HistoryPage()
        self.list.addItem("History")
        self.stack.addWidget(self.history)
        self.list.currentRowChanged.connect(self.switch)
        self.list.setCurrentRow(0)

        menu = self.options_menu
        act_settings = QAction("Settings...", self)
        act_settings.triggered.connect(lambda: SettingsDialog(self.settings, self).exec())
        act_theme = QAction("Switch dark / light", self)
        act_theme.triggered.connect(self.toggle_theme)
        act_folder = QAction("Open app folder", self)
        act_folder.triggered.connect(lambda: QDesktopServices.openUrl(QUrl.fromLocalFile(str(APP_DIR))))
        act_about = QAction("About", self)
        act_about.triggered.connect(self.show_about)
        menu.addAction(act_settings)
        menu.addAction(act_theme)
        menu.addAction(act_folder)
        menu.addSeparator()
        menu.addAction(act_about)
        self.apply_theme()

    def switch(self, row):
        self.stack.setCurrentIndex(row)
        if self.stack.currentWidget() is self.history:
            self.history.refresh()

    def apply_theme(self):
        QApplication.instance().setStyleSheet(stylesheet(self.dark))
        for art_widget in (self.banner, self.side_art):
            art_widget.dark = self.dark
            art_widget.update()

    def show_about(self):
        QMessageBox.information(
            self, "About",
            f"{APP_FULL}\n\n"
            "Variant file tools for duplicate removal, CADD scoring (API), Franklin classification, "
            "gene highlighting and format conversion.\n\n"
            "Every generated Excel file gets a Citations sheet with the credit line and the references "
            "for the resources used (CADD, Franklin, ACMG/AMP). Generated CSV files get a "
            "<name>_citations.txt file next to them.",
        )

    def toggle_theme(self):
        self.dark = not self.dark
        self.settings.setValue("dark", "true" if self.dark else "false")
        self.apply_theme()


def main():
    app = QApplication(sys.argv)
    app.setApplicationName(APP_NAME)
    app.setWindowIcon(make_icon())
    win = MainWindow()
    win.show()
    sys.exit(app.exec())


if __name__ == "__main__":
    main()
