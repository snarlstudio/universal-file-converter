import sys
import os
import math
import json
import zipfile
import urllib.request
import subprocess
import threading
from pathlib import Path
from PIL import Image, ImageEnhance, ImageFilter, ImageOps
from docx import Document
import fitz
import pythoncom
import win32gui
import win32api

from PyQt6.QtWidgets import (
    QApplication, QWidget, QDialog, QVBoxLayout, QHBoxLayout,
    QPushButton, QLabel, QMessageBox
)
from PyQt6.QtCore import Qt, pyqtSignal, QObject, QRectF, QPointF, QTimer, QRect, QPoint
from PyQt6.QtGui import (
    QFont, QPainter, QColor, QPen, QPainterPath, QPixmap,
    QPolygonF, QRadialGradient, QLinearGradient, QImage
)

APP_NAME = "SnarlFileStudio"
APP_VERSION = "1.0.7"
GITHUB_REPO = "snarlstudio/universal-file-converter"
API_LATEST_URL = f"https://api.github.com/repos/{GITHUB_REPO}/releases/latest"

class AppSignals(QObject):
    combo_pressed = pyqtSignal()
    combo_released = pyqtSignal()
    conversion_done = pyqtSignal()
    open_crop_tool = pyqtSignal(str)
    update_available = pyqtSignal(str, str, str)
    update_progress = pyqtSignal(str)

def is_cursor_over_file_manager():
    try:
        pos = win32gui.GetCursorPos()
        hwnd = win32gui.WindowFromPoint(pos)
        root_hwnd = win32gui.GetAncestor(hwnd, 2)
        if win32gui.IsIconic(root_hwnd):
            return False
        class_name = win32gui.GetClassName(root_hwnd)
        if class_name in ("CabinetWClass", "ExploreWClass", "Progman", "WorkerW"):
            return True
        fg_hwnd = win32gui.GetForegroundWindow()
        fg_class = win32gui.GetClassName(fg_hwnd)
        return fg_class in ("CabinetWClass", "ExploreWClass", "Progman", "WorkerW")
    except Exception:
        return False

def pil_to_qpixmap(pil_img: Image.Image) -> QPixmap:
    rgba = pil_img.convert("RGBA")
    data = rgba.tobytes("raw", "RGBA")
    qimg = QImage(data, rgba.width, rgba.height, QImage.Format.Format_RGBA8888)
    return QPixmap.fromImage(qimg)

def convert_office_to_pdf_windows(input_path: Path, output_path: Path):
    import win32com.client
    ext = input_path.suffix.lower()
    in_str, out_str = str(input_path.resolve()), str(output_path.resolve())
    if ext in (".docx", ".doc", ".rtf", ".odt"):
        word = win32com.client.DispatchEx("Word.Application")
        word.Visible = False
        try:
            doc = word.Documents.Open(in_str, ReadOnly=True)
            doc.SaveAs(out_str, FileFormat=17)
            doc.Close(False)
        finally:
            word.Quit()
    elif ext in (".xlsx", ".xls", ".ods", ".csv"):
        excel = win32com.client.DispatchEx("Excel.Application")
        excel.Visible = False
        try:
            wb = excel.Workbooks.Open(in_str, ReadOnly=True)
            wb.ExportAsFixedFormat(0, out_str)
            wb.Close(False)
        finally:
            excel.Quit()
    elif ext in (".pptx", ".ppt", ".odp"):
        ppt = win32com.client.DispatchEx("PowerPoint.Application")
        try:
            pres = ppt.Presentations.Open(in_str, WithWindow=False)
            pres.SaveAs(out_str, 32)
            pres.Close()
        finally:
            ppt.Quit()

class InteractiveCropCanvas(QWidget):
    def __init__(self, pixmap: QPixmap):
        super().__init__()
        self.pixmap = pixmap
        self.setFixedSize(pixmap.size())
        self.setMouseTracking(True)
        self.setFocusPolicy(Qt.FocusPolicy.StrongFocus)
        self.reset_selection()
        self.drag_mode = None
        self.last_pos = QPoint()
        self.handle_radius = 8

    def reset_selection(self):
        mx = int(self.pixmap.width() * 0.08)
        my = int(self.pixmap.height() * 0.08)
        self.sel = QRect(mx, my, max(30, self.pixmap.width() - mx * 2), max(30, self.pixmap.height() - my * 2))

    def update_pixmap(self, new_pixmap: QPixmap):
        self.pixmap = new_pixmap
        self.setFixedSize(new_pixmap.size())
        self.reset_selection()
        self.update()

    def get_handles(self):
        r = self.sel
        cx, cy = r.center().x(), r.center().y()
        return {
            "tl": r.topLeft(), "tr": r.topRight(), "bl": r.bottomLeft(), "br": r.bottomRight(),
            "t": QPoint(cx, r.top()), "b": QPoint(cx, r.bottom()),
            "l": QPoint(r.left(), cy), "r": QPoint(r.right(), cy),
        }

    def hit_test(self, pos: QPoint):
        for name, pt in self.get_handles().items():
            if (pos - pt).manhattanLength() <= self.handle_radius + 6:
                return name
        return "move" if self.sel.contains(pos) else "new"

    def update_cursor_shape(self, mode):
        cursors = {
            "tl": Qt.CursorShape.SizeFDiagCursor, "br": Qt.CursorShape.SizeFDiagCursor,
            "tr": Qt.CursorShape.SizeBDiagCursor, "bl": Qt.CursorShape.SizeBDiagCursor,
            "t": Qt.CursorShape.SizeVerCursor, "b": Qt.CursorShape.SizeVerCursor,
            "l": Qt.CursorShape.SizeHorCursor, "r": Qt.CursorShape.SizeHorCursor,
            "move": Qt.CursorShape.SizeAllCursor, "new": Qt.CursorShape.CrossCursor,
        }
        self.setCursor(cursors.get(mode, Qt.CursorShape.CrossCursor))

    def mousePressEvent(self, event):
        if event.button() == Qt.MouseButton.LeftButton:
            self.setFocus()
            self.drag_mode = self.hit_test(event.pos())
            self.last_pos = event.pos()
            if self.drag_mode == "new":
                self.sel = QRect(event.pos(), event.pos())
            self.update()

    def mouseMoveEvent(self, event):
        pos = event.pos()
        if not self.drag_mode:
            self.update_cursor_shape(self.hit_test(pos))
            return
        w, h = self.width(), self.height()
        clamped = QPoint(max(0, min(pos.x(), w)), max(0, min(pos.y(), h)))
        if self.drag_mode == "new":
            self.sel = QRect(self.last_pos, clamped).normalized()
        elif self.drag_mode == "move":
            delta = clamped - self.last_pos
            self.last_pos = clamped
            moved = self.sel.translated(delta)
            if moved.left() < 0: moved.moveLeft(0)
            if moved.top() < 0: moved.moveTop(0)
            if moved.right() > w: moved.moveRight(w)
            if moved.bottom() > h: moved.moveBottom(h)
            self.sel = moved
        else:
            l, t, r, b = self.sel.left(), self.sel.top(), self.sel.right(), self.sel.bottom()
            if "l" in self.drag_mode: l = min(clamped.x(), r - 15)
            if "r" in self.drag_mode: r = max(clamped.x(), l + 15)
            if "t" in self.drag_mode: t = min(clamped.y(), b - 15)
            if "b" in self.drag_mode: b = max(clamped.y(), t + 15)
            self.sel = QRect(QPoint(l, t), QPoint(r, b))
        self.update()

    def mouseReleaseEvent(self, event):
        if event.button() == Qt.MouseButton.LeftButton:
            if self.sel.width() < 15 or self.sel.height() < 15:
                self.sel = QRect(0, 0, self.width(), self.height())
            self.drag_mode = None
            self.update()

    def keyPressEvent(self, event):
        key = event.key()
        mods = event.modifiers()
        step = 15 if (mods & Qt.KeyboardModifier.ShiftModifier) else 2
        w, h = self.width(), self.height()
        if key in (Qt.Key.Key_Left, Qt.Key.Key_Right, Qt.Key.Key_Up, Qt.Key.Key_Down):
            if mods & Qt.KeyboardModifier.ControlModifier:
                if key == Qt.Key.Key_Right: self.sel.setRight(min(w, self.sel.right() + step))
                elif key == Qt.Key.Key_Left: self.sel.setRight(max(self.sel.left() + 15, self.sel.right() - step))
                elif key == Qt.Key.Key_Down: self.sel.setBottom(min(h, self.sel.bottom() + step))
                elif key == Qt.Key.Key_Up: self.sel.setBottom(max(self.sel.top() + 15, self.sel.bottom() - step))
            else:
                dx = -step if key == Qt.Key.Key_Left else (step if key == Qt.Key.Key_Right else 0)
                dy = -step if key == Qt.Key.Key_Up else (step if key == Qt.Key.Key_Down else 0)
                moved = self.sel.translated(dx, dy)
                if moved.left() < 0: moved.moveLeft(0)
                if moved.top() < 0: moved.moveTop(0)
                if moved.right() > w: moved.moveRight(w)
                if moved.bottom() > h: moved.moveBottom(h)
                self.sel = moved
            self.update()
        else:
            super().keyPressEvent(event)

    def set_aspect_ratio(self, rw, rh):
        w, h = self.width(), self.height()
        if rw is None:
            self.sel = QRect(0, 0, w, h)
        else:
            if w / h > rw / rh:
                nh = int(h * 0.85)
                nw = int(nh * rw / rh)
            else:
                nw = int(w * 0.85)
                nh = int(nw * rh / rw)
            self.sel = QRect((w - nw) // 2, (h - nh) // 2, nw, nh)
        self.update()

    def paintEvent(self, event):
        painter = QPainter(self)
        painter.drawPixmap(0, 0, self.pixmap)
        overlay = QPainterPath()
        overlay.addRect(QRectF(self.rect()))
        hole = QPainterPath()
        hole.addRect(QRectF(self.sel))
        painter.fillPath(overlay.subtracted(hole), QColor(45, 15, 30, 145))
        painter.setPen(QPen(QColor(255, 105, 180), 2.5))
        painter.drawRect(self.sel)
        painter.setPen(QPen(QColor(255, 192, 203, 120), 1, Qt.PenStyle.DashLine))
        x1, x2 = self.sel.left() + self.sel.width() / 3, self.sel.left() + 2 * self.sel.width() / 3
        y1, y2 = self.sel.top() + self.sel.height() / 3, self.sel.top() + 2 * self.sel.height() / 3
        painter.drawLine(QPointF(x1, self.sel.top()), QPointF(x1, self.sel.bottom()))
        painter.drawLine(QPointF(x2, self.sel.top()), QPointF(x2, self.sel.bottom()))
        painter.drawLine(QPointF(self.sel.left(), y1), QPointF(self.sel.right(), y1))
        painter.drawLine(QPointF(self.sel.left(), y2), QPointF(self.sel.right(), y2))
        painter.setBrush(QColor(255, 240, 246))
        painter.setPen(QPen(QColor(255, 77, 148), 2))
        for pt in self.get_handles().values():
            painter.drawEllipse(pt, 5, 5)

class ImageCropDialog(QDialog):
    def __init__(self, image_path: str):
        super().__init__()
        self.image_path = Path(image_path)
        self.setWindowTitle(f"♡ {APP_NAME} Studio - {self.image_path.name} ♡")
        self.setWindowFlags(self.windowFlags() | Qt.WindowType.WindowStaysOnTopHint)
        self.setStyleSheet("background-color: #2b1422; color: #ffe4f0;")
        self.base_pil = Image.open(self.image_path).convert("RGBA")
        self.current_pil = self.base_pil.copy()

        layout = QVBoxLayout(self)
        hint = QLabel("♡ Tarik titik pink • Panah: geser presisi • Ctrl+Panah: ubah ukuran • Enter: simpan ♡")
        hint.setStyleSheet("color: #ffb3d9; font-size: 12px; font-weight: bold;")
        layout.addWidget(hint)

        self.canvas = InteractiveCropCanvas(self.build_scaled_pixmap())
        layout.addWidget(self.canvas, alignment=Qt.AlignmentFlag.AlignCenter)

        top_bar = QHBoxLayout()
        for label, rw, rh in [("Bebas", None, None), ("1:1", 1, 1), ("16:9", 16, 9), ("4:5", 4, 5)]:
            btn = QPushButton(label)
            btn.setStyleSheet("background-color: #592543; color: #ffe4f0; padding: 5px 10px; border-radius: 8px;")
            btn.setFocusPolicy(Qt.FocusPolicy.NoFocus)
            btn.clicked.connect(lambda _, w=rw, h=rh: self.canvas.set_aspect_ratio(w, h))
            top_bar.addWidget(btn)
        for label, act in [("↺ Putar", "rot_l"), ("↻ Putar", "rot_r"), ("⇄ Flip", "flip")]:
            btn = QPushButton(label)
            btn.setStyleSheet("background-color: #702d54; color: #ffd6e8; padding: 5px 10px; border-radius: 8px;")
            btn.setFocusPolicy(Qt.FocusPolicy.NoFocus)
            btn.clicked.connect(lambda _, a=act: self.apply_transform(a))
            top_bar.addWidget(btn)
        layout.addLayout(top_bar)

        bot_bar = QHBoxLayout()
        for label, ft in [("Asli", "orig"), ("☀ Cerah", "bright"), ("✦ Tajam", "vivid"), ("◐ B&W", "bw")]:
            btn = QPushButton(label)
            btn.setStyleSheet("background-color: #4a2038; color: #ffb3d9; padding: 5px 10px; border-radius: 8px;")
            btn.setFocusPolicy(Qt.FocusPolicy.NoFocus)
            btn.clicked.connect(lambda _, f=ft: self.apply_filter(f))
            bot_bar.addWidget(btn)
        bot_bar.addStretch()
        cancel_btn = QPushButton("Batal")
        cancel_btn.setStyleSheet("background-color: #4a2038; color: #ffd6e8; padding: 7px 14px; border-radius: 9px;")
        cancel_btn.setFocusPolicy(Qt.FocusPolicy.NoFocus)
        cancel_btn.clicked.connect(self.reject)
        save_btn = QPushButton("♡ Simpan Foto")
        save_btn.setStyleSheet("background-color: #ff69b4; color: #ffffff; font-weight: bold; padding: 7px 18px; border-radius: 9px;")
        save_btn.setFocusPolicy(Qt.FocusPolicy.NoFocus)
        save_btn.clicked.connect(self.save_cropped)
        bot_bar.addWidget(cancel_btn)
        bot_bar.addWidget(save_btn)
        layout.addLayout(bot_bar)
        self.canvas.setFocus()

    def build_scaled_pixmap(self) -> QPixmap:
        full_pix = pil_to_qpixmap(self.current_pil)
        scaled = full_pix.scaled(820, 520, Qt.AspectRatioMode.KeepAspectRatio, Qt.TransformationMode.SmoothTransformation)
        self.scale_x = self.current_pil.width / scaled.width()
        self.scale_y = self.current_pil.height / scaled.height()
        return scaled

    def apply_transform(self, action: str):
        if action == "rot_l":
            self.base_pil = self.base_pil.rotate(90, expand=True)
            self.current_pil = self.current_pil.rotate(90, expand=True)
        elif action == "rot_r":
            self.base_pil = self.base_pil.rotate(-90, expand=True)
            self.current_pil = self.current_pil.rotate(-90, expand=True)
        elif action == "flip":
            self.base_pil = ImageOps.mirror(self.base_pil)
            self.current_pil = ImageOps.mirror(self.current_pil)
        self.canvas.update_pixmap(self.build_scaled_pixmap())

    def apply_filter(self, ftype: str):
        img = self.base_pil.copy()
        if ftype == "bright":
            img = ImageEnhance.Contrast(ImageEnhance.Brightness(img).enhance(1.18)).enhance(1.08)
        elif ftype == "vivid":
            img = ImageEnhance.Color(ImageEnhance.Contrast(img).enhance(1.22)).enhance(1.25).filter(ImageFilter.UnsharpMask(1.2, 120, 2))
        elif ftype == "bw":
            alpha = img.getchannel("A")
            img = ImageOps.grayscale(img).convert("RGBA")
            img.putalpha(alpha)
        self.current_pil = img
        self.canvas.update_pixmap(self.build_scaled_pixmap())

    def keyPressEvent(self, event):
        if event.key() in (Qt.Key.Key_Return, Qt.Key.Key_Enter): self.save_cropped()
        elif event.key() == Qt.Key.Key_Escape: self.reject()
        else: super().keyPressEvent(event)

    def save_cropped(self):
        sel = self.canvas.sel
        box = (
            max(0, int(sel.x() * self.scale_x)),
            max(0, int(sel.y() * self.scale_y)),
            min(self.current_pil.width, int((sel.x() + sel.width()) * self.scale_x)),
            min(self.current_pil.height, int((sel.y() + sel.height()) * self.scale_y))
        )
        self.current_pil.crop(box).save(str(self.image_path.parent / f"{self.image_path.stem}_edited.png"), "PNG")
        self.accept()

class RadialConverterWheel(QWidget):
    def __init__(self, signals: AppSignals):
        super().__init__()
        self.signals = signals
        self.is_converting = False
        self.hovered_sector = None
        self.dragged_ext = "DROP ♡"
        self.status_text = None
        self.latest_version = None
        self.latest_exe_url = None
        self.latest_notes = ""
        self.is_updating = False

        names = ["PDF", "DOCX", "MERGE", "TINY", "JPG", "PNG", "WEBP", "CROP", "HD", "NO BG", "ZIP", "TXT"]
        span = 360.0 / len(names)
        self.sectors = []
        for i, name in enumerate(names):
            start_angle = (90.0 - (span / 2.0) - i * span) % 360.0
            self.sectors.append({"name": name, "start_angle": start_angle, "span": span})

        self.init_ui()
        self.signals.conversion_done.connect(self.on_conversion_finished)
        self.signals.open_crop_tool.connect(self.launch_crop_dialog)
        self.signals.update_available.connect(self.on_update_found)
        self.signals.update_progress.connect(self.on_update_status)

    def init_ui(self):
        self.setWindowTitle(APP_NAME)
        self.setWindowFlags(
            Qt.WindowType.FramelessWindowHint |
            Qt.WindowType.WindowStaysOnTopHint |
            Qt.WindowType.Tool
        )
        self.setAttribute(Qt.WidgetAttribute.WA_TranslucentBackground)
        self.setAttribute(Qt.WidgetAttribute.WA_ShowWithoutActivating)
        self.setAcceptDrops(True)
        self.resize(310, 355)

        self.update_btn = QPushButton("", self)
        self.update_btn.setGeometry(45, 316, 220, 30)
        self.update_btn.setStyleSheet("""
            QPushButton {
                background-color: rgba(255, 64, 145, 225);
                color: #ffffff;
                border: 2px solid #ffffff;
                border-radius: 14px;
                font-weight: bold;
                font-size: 11px;
            }
            QPushButton:hover {
                background-color: rgba(255, 20, 120, 245);
            }
        """)
        self.update_btn.hide()
        self.update_btn.clicked.connect(self.prompt_and_install_update)

    def on_update_found(self, new_ver: str, exe_url: str, notes: str):
        self.latest_version = new_ver
        self.latest_exe_url = exe_url
        self.latest_notes = notes
        self.update_btn.setText(f"✨ {APP_NAME} v{new_ver} • Update")
        self.update_btn.show()

    def on_update_status(self, text: str):
        self.update_btn.setText(text)
        self.update_btn.show()

    def prompt_and_install_update(self):
        if self.is_updating or not self.latest_exe_url:
            return
        self.is_updating = True
        msg = QMessageBox(self)
        msg.setWindowTitle(f"Update {APP_NAME} v{self.latest_version}")
        msg.setText(f"Fitur baru {APP_NAME} v{self.latest_version} tersedia!\n\nCatatan Pembaruan:\n{self.latest_notes[:350]}\n\nUpdate langsung sekarang?")
        msg.setStandardButtons(QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No)
        msg.setStyleSheet("background-color: #2b1422; color: #ffe4f0;")
        if msg.exec() == QMessageBox.StandardButton.Yes:
            self.update_btn.setEnabled(False)
            self.update_btn.setText("♡ Mengunduh update...")
            threading.Thread(target=self.download_and_replace_exe, daemon=True).start()
        else:
            self.is_updating = False

    def download_and_replace_exe(self):
        try:
            if not getattr(sys, "frozen", False):
                self.signals.update_progress.emit("Jalankan dari .exe untuk auto-update")
                self.is_updating = False
                return
            current_exe = Path(sys.executable).resolve()
            new_exe = current_exe.with_name(f"{APP_NAME}_new.exe")
            bat_script = current_exe.with_name("apply_snarl_update.bat")
            req = urllib.request.Request(self.latest_exe_url, headers={"User-Agent": APP_NAME})
            with urllib.request.urlopen(req, timeout=30) as resp, open(new_exe, "wb") as out:
                out.write(resp.read())
            bat_content = f'@echo off\ntimeout /t 2 /nobreak > nul\nmove /y "{new_exe}" "{current_exe}"\nstart "" "{current_exe}"\ndel "%~f0"\n'
            bat_script.write_text(bat_content, encoding="utf-8")
            subprocess.Popen(["cmd.exe", "/c", str(bat_script)], creationflags=subprocess.CREATE_NO_WINDOW)
            os._exit(0)
        except Exception as e:
            self.signals.update_progress.emit(f"Gagal update: {str(e)[:22]}")
            self.is_updating = False

    def show_window(self):
        if not self.isVisible():
            self.hovered_sector = None
            self.dragged_ext = "DROP ♡"
            self.status_text = None
            screen = QApplication.primaryScreen().availableGeometry()
            self.move(screen.center().x() - (self.width() // 2), screen.center().y() - (self.height() // 2))
            self.show()
            self.raise_()
            self.update()

    def hide_window(self):
        if self.isVisible() and not self.is_converting and not self.is_updating:
            self.hide()

    def on_conversion_finished(self):
        self.is_converting = False
        self.hovered_sector = None
        self.dragged_ext = "DROP ♡"
        self.status_text = None
        if not self.is_updating:
            self.hide()

    def launch_crop_dialog(self, file_path: str):
        self.on_conversion_finished()
        dlg = ImageCropDialog(file_path)
        dlg.exec()

    def get_sector_at_pos(self, pos: QPointF):
        cx, cy = self.width() / 2, 168.0
        dx, dy = pos.x() - cx, cy - pos.y()
        dist = math.hypot(dx, dy)
        if dist < 38 or dist > 138:
            return None
        angle = math.degrees(math.atan2(dy, dx))
        if angle < 0:
            angle += 360
        for sec in self.sectors:
            s, e = sec["start_angle"], (sec["start_angle"] + sec["span"]) % 360
            if (s < e and s <= angle < e) or (s >= e and (angle >= s or angle < e)):
                return sec["name"]
        return None

    def dragEnterEvent(self, event):
        if event.mimeData().hasUrls():
            event.accept()
            urls = event.mimeData().urls()
            if len(urls) > 1:
                self.dragged_ext = f"{len(urls)} ♡"
            elif urls:
                ext = Path(urls[0].toLocalFile()).suffix.upper().replace(".", "")
                self.dragged_ext = ext if ext else "FILE"
            self.hovered_sector = self.get_sector_at_pos(event.position())
            self.update()
        else:
            event.ignore()

    def dragMoveEvent(self, event):
        if event.mimeData().hasUrls():
            event.accept()
            new_sector = self.get_sector_at_pos(event.position())
            if new_sector != self.hovered_sector:
                self.hovered_sector = new_sector
                self.update()

    def dragLeaveEvent(self, event):
        self.hovered_sector = None
        self.dragged_ext = "DROP ♡"
        self.update()

    def dropEvent(self, event):
        target_format = self.get_sector_at_pos(event.position())
        files = [u.toLocalFile() for u in event.mimeData().urls()]
        if files and target_format:
            if target_format == "CROP":
                img_exts = {'.jpg', '.jpeg', '.png', '.webp', '.bmp', '.tiff', '.tif'}
                if Path(files[0]).suffix.lower() in img_exts:
                    self.signals.open_crop_tool.emit(files[0])
                else:
                    self.on_conversion_finished()
                return
            self.is_converting = True
            self.status_text = "♡..."
            self.update()
            threading.Thread(target=self.process_files, args=(files, target_format), daemon=True).start()
        else:
            self.on_conversion_finished()

    def paintEvent(self, event):
        painter = QPainter(self)
        painter.setRenderHint(QPainter.RenderHint.Antialiasing)
        cx, cy = self.width() / 2, 168.0
        outer_r, inner_r = 128, 39

        left_ear = QPolygonF([QPointF(cx - 96, cy - 82), QPointF(cx - 105, cy - 148), QPointF(cx - 38, cy - 118)])
        right_ear = QPolygonF([QPointF(cx + 96, cy - 82), QPointF(cx + 105, cy - 148), QPointF(cx + 38, cy - 118)])
        ear_grad = QLinearGradient(cx, cy - 150, cx, cy - 80)
        ear_grad.setColorAt(0.0, QColor(255, 220, 238, 175))
        ear_grad.setColorAt(1.0, QColor(255, 130, 190, 120))
        painter.setPen(QPen(QColor(255, 255, 255, 200), 2, Qt.PenStyle.SolidLine, Qt.PenCapStyle.RoundCap, Qt.PenJoinStyle.RoundJoin))
        painter.setBrush(ear_grad)
        painter.drawPolygon(left_ear)
        painter.drawPolygon(right_ear)

        painter.setPen(Qt.PenStyle.NoPen)
        painter.setBrush(QColor(255, 165, 210, 115))
        painter.drawPolygon(QPolygonF([QPointF(cx - 87, cy - 88), QPointF(cx - 94, cy - 133), QPointF(cx - 49, cy - 112)]))
        painter.drawPolygon(QPolygonF([QPointF(cx + 87, cy - 88), QPointF(cx + 94, cy - 133), QPointF(cx + 49, cy - 112)]))

        glass_grad = QRadialGradient(QPointF(cx - 32, cy - 40), outer_r * 1.35)
        glass_grad.setColorAt(0.0, QColor(255, 245, 250, 165))
        glass_grad.setColorAt(0.55, QColor(255, 175, 215, 125))
        glass_grad.setColorAt(1.0, QColor(245, 105, 175, 145))
        painter.setPen(QPen(QColor(255, 255, 255, 215), 2.2))
        painter.setBrush(glass_grad)
        painter.drawEllipse(QPointF(cx, cy), outer_r, outer_r)

        outer_rect = QRectF(cx - outer_r + 4, cy - outer_r + 4, (outer_r - 4) * 2, (outer_r - 4) * 2)
        inner_rect = QRectF(cx - inner_r, cy - inner_r, inner_r * 2, inner_r * 2)

        for sec in self.sectors:
            name = sec["name"]
            start, span = sec["start_angle"] + 1.4, sec["span"] - 2.8
            is_hovered = (self.hovered_sector == name)
            path = QPainterPath()
            path.arcMoveTo(outer_rect, start)
            path.arcTo(outer_rect, start, span)
            path.arcTo(inner_rect, start + span, -span)
            path.closeSubpath()
            if is_hovered:
                painter.setBrush(QColor(255, 64, 145, 200))
                painter.setPen(QPen(QColor(255, 255, 255, 230), 1.5))
            else:
                painter.setBrush(QColor(255, 255, 255, 80))
                painter.setPen(QPen(QColor(255, 255, 255, 135), 0.9))
            painter.drawPath(path)
            mid_rad = math.radians(sec["start_angle"] + sec["span"] / 2)
            text_r = (outer_r + inner_r) / 2 + 2
            tx, ty = cx + text_r * math.cos(mid_rad), cy - text_r * math.sin(mid_rad)
            painter.setFont(QFont("Segoe UI", 8, QFont.Weight.Bold))
            painter.setPen(QColor(255, 255, 255) if is_hovered else QColor(140, 18, 76))
            painter.drawText(QRectF(tx - 24, ty - 10, 48, 20), Qt.AlignmentFlag.AlignCenter, name)
        gloss_grad = QLinearGradient(cx, cy - outer_r, cx, cy - 10)
        gloss_grad.setColorAt(0.0, QColor(255, 255, 255, 130))
        gloss_grad.setColorAt(1.0, QColor(255, 255, 255, 0))
        painter.setPen(Qt.PenStyle.NoPen)
        painter.setBrush(gloss_grad)
        painter.drawEllipse(QPointF(cx, cy - outer_r * 0.44), outer_r * 0.68, outer_r * 0.32)

        center_grad = QRadialGradient(QPointF(cx - 8, cy - 10), inner_r)
        if self.hovered_sector:
            center_grad.setColorAt(0.0, QColor(255, 130, 185, 225))
            center_grad.setColorAt(1.0, QColor(255, 45, 130, 200))
        else:
            center_grad.setColorAt(0.0, QColor(255, 180, 218, 210))
            center_grad.setColorAt(1.0, QColor(255, 95, 170, 175))
        painter.setBrush(center_grad)
        painter.setPen(QPen(QColor(255, 255, 255, 225), 2.2))
        painter.drawEllipse(QPointF(cx, cy), inner_r - 2, inner_r - 2)

        painter.setPen(QPen(QColor(255, 255, 255, 210), 1.3, Qt.PenStyle.SolidLine, Qt.PenCapStyle.RoundCap))
        painter.drawLine(QPointF(cx - 34, cy - 4), QPointF(cx - 25, cy - 2))
        painter.drawLine(QPointF(cx - 34, cy + 4), QPointF(cx - 25, cy + 2))
        painter.drawLine(QPointF(cx + 34, cy - 4), QPointF(cx + 25, cy - 2))
        painter.drawLine(QPointF(cx + 34, cy + 4), QPointF(cx + 25, cy + 2))

        center_label = self.status_text if self.status_text else self.dragged_ext
        painter.setFont(QFont("Segoe UI", 8, QFont.Weight.Bold))
        painter.setPen(QColor(255, 255, 255))
        painter.drawText(QRectF(cx - 30, cy - 14, 60, 28), Qt.AlignmentFlag.AlignCenter, center_label)

    def process_files(self, files, target_format):
        pythoncom.CoInitialize()
        img_exts = {'.jpg', '.jpeg', '.png', '.webp', '.bmp', '.tiff', '.tif', '.ico', '.gif'}
        office_exts = {'.docx', '.doc', '.xlsx', '.xls', '.pptx', '.ppt', '.odt', '.ods', '.odp', '.rtf', '.txt', '.html', '.csv'}

        if target_format == "ZIP" and files:
            first = Path(files[0])
            zip_name = first.stem if len(files) == 1 else f"{first.stem}_arsip"
            try:
                with zipfile.ZipFile(first.parent / f"{zip_name}.zip", "w", zipfile.ZIP_DEFLATED) as zf:
                    for f in files:
                        p = Path(f)
                        if p.is_file():
                            zf.write(p, arcname=p.name)
                        elif p.is_dir():
                            for sub in p.rglob("*"):
                                if sub.is_file():
                                    zf.write(sub, arcname=sub.relative_to(p.parent))
            except Exception as e:
                print(f"Gagal membuat ZIP: {e}")
            pythoncom.CoUninitialize()
            self.signals.conversion_done.emit()
            return

        if target_format == "MERGE" and files:
            first = Path(files[0])
            merged_doc = fitz.open()
            try:
                for f in sorted(files):
                    p = Path(f)
                    if p.suffix.lower() == '.pdf':
                        src = fitz.open(str(p))
                        merged_doc.insert_pdf(src)
                        src.close()
                    elif p.suffix.lower() in img_exts:
                        img_doc = fitz.open(str(p))
                        pdf_bytes = img_doc.convert_to_pdf()
                        img_doc.close()
                        src = fitz.open("pdf", pdf_bytes)
                        merged_doc.insert_pdf(src)
                        src.close()
                if len(merged_doc) > 0:
                    merged_doc.save(str(first.parent / f"{first.stem}_merged.pdf"), garbage=3, deflate=True)
            except Exception as e:
                print(f"Gagal menggabungkan PDF: {e}")
            finally:
                merged_doc.close()
            pythoncom.CoUninitialize()
            self.signals.conversion_done.emit()
            return

    def get_sector_at_pos(self, pos: QPointF):
        cx, cy = self.width() / 2, 168.0
        dx, dy = pos.x() - cx, cy - pos.y()
        dist = math.hypot(dx, dy)
        if dist < 38 or dist > 138:
            return None
        angle = math.degrees(math.atan2(dy, dx))
        if angle < 0:
            angle += 360
        for sec in self.sectors:
            s, e = sec["start_angle"], (sec["start_angle"] + sec["span"]) % 360
            if (s < e and s <= angle < e) or (s >= e and (angle >= s or angle < e)):
                return sec["name"]
        return None

    def dragEnterEvent(self, event):
        if event.mimeData().hasUrls():
            event.accept()
            urls = event.mimeData().urls()
            if len(urls) > 1:
                self.dragged_ext = f"{len(urls)} ♡"
            elif urls:
                ext = Path(urls[0].toLocalFile()).suffix.upper().replace(".", "")
                self.dragged_ext = ext if ext else "FILE"
            self.hovered_sector = self.get_sector_at_pos(event.position())
            self.update()
        else:
            event.ignore()

    def dragMoveEvent(self, event):
        if event.mimeData().hasUrls():
            event.accept()
            new_sector = self.get_sector_at_pos(event.position())
            if new_sector != self.hovered_sector:
                self.hovered_sector = new_sector
                self.update()

    def dragLeaveEvent(self, event):
        self.hovered_sector = None
        self.dragged_ext = "DROP ♡"
        self.update()

    def dropEvent(self, event):
        target_format = self.get_sector_at_pos(event.position())
        files = [u.toLocalFile() for u in event.mimeData().urls()]
        if files and target_format:
            if target_format == "CROP":
                img_exts = {'.jpg', '.jpeg', '.png', '.webp', '.bmp', '.tiff', '.tif'}
                if Path(files[0]).suffix.lower() in img_exts:
                    self.signals.open_crop_tool.emit(files[0])
                else:
                    self.on_conversion_finished()
                return
            self.is_converting = True
            self.status_text = "♡..."
            self.update()
            threading.Thread(target=self.process_files, args=(files, target_format), daemon=True).start()
        else:
            self.on_conversion_finished()

    def paintEvent(self, event):
        painter = QPainter(self)
        painter.setRenderHint(QPainter.RenderHint.Antialiasing)
        cx, cy = self.width() / 2, 168.0
        outer_r, inner_r = 128, 39

        left_ear = QPolygonF([QPointF(cx - 96, cy - 82), QPointF(cx - 105, cy - 148), QPointF(cx - 38, cy - 118)])
        right_ear = QPolygonF([QPointF(cx + 96, cy - 82), QPointF(cx + 105, cy - 148), QPointF(cx + 38, cy - 118)])
        ear_grad = QLinearGradient(cx, cy - 150, cx, cy - 80)
        ear_grad.setColorAt(0.0, QColor(255, 220, 238, 175))
        ear_grad.setColorAt(1.0, QColor(255, 130, 190, 120))
        painter.setPen(QPen(QColor(255, 255, 255, 200), 2, Qt.PenStyle.SolidLine, Qt.PenCapStyle.RoundCap, Qt.PenJoinStyle.RoundJoin))
        painter.setBrush(ear_grad)
        painter.drawPolygon(left_ear)
        painter.drawPolygon(right_ear)

        painter.setPen(Qt.PenStyle.NoPen)
        painter.setBrush(QColor(255, 165, 210, 115))
        painter.drawPolygon(QPolygonF([QPointF(cx - 87, cy - 88), QPointF(cx - 94, cy - 133), QPointF(cx - 49, cy - 112)]))
        painter.drawPolygon(QPolygonF([QPointF(cx + 87, cy - 88), QPointF(cx + 94, cy - 133), QPointF(cx + 49, cy - 112)]))

        glass_grad = QRadialGradient(QPointF(cx - 32, cy - 40), outer_r * 1.35)
        glass_grad.setColorAt(0.0, QColor(255, 245, 250, 165))
        glass_grad.setColorAt(0.55, QColor(255, 175, 215, 125))
        glass_grad.setColorAt(1.0, QColor(245, 105, 175, 145))
        painter.setPen(QPen(QColor(255, 255, 255, 215), 2.2))
        painter.setBrush(glass_grad)
        painter.drawEllipse(QPointF(cx, cy), outer_r, outer_r)

        outer_rect = QRectF(cx - outer_r + 4, cy - outer_r + 4, (outer_r - 4) * 2, (outer_r - 4) * 2)
        inner_rect = QRectF(cx - inner_r, cy - inner_r, inner_r * 2, inner_r * 2)

        for sec in self.sectors:
            name = sec["name"]
            start, span = sec["start_angle"] + 1.4, sec["span"] - 2.8
            is_hovered = (self.hovered_sector == name)
            path = QPainterPath()
            path.arcMoveTo(outer_rect, start)
            path.arcTo(outer_rect, start, span)
            path.arcTo(inner_rect, start + span, -span)
            path.closeSubpath()
            if is_hovered:
                painter.setBrush(QColor(255, 64, 145, 200))
                painter.setPen(QPen(QColor(255, 255, 255, 230), 1.5))
            else:
                painter.setBrush(QColor(255, 255, 255, 80))
                painter.setPen(QPen(QColor(255, 255, 255, 135), 0.9))
            painter.drawPath(path)
            mid_rad = math.radians(sec["start_angle"] + sec["span"] / 2)
            text_r = (outer_r + inner_r) / 2 + 2
            tx, ty = cx + text_r * math.cos(mid_rad), cy - text_r * math.sin(mid_rad)
            painter.setFont(QFont("Segoe UI", 8, QFont.Weight.Bold))
            painter.setPen(QColor(255, 255, 255) if is_hovered else QColor(140, 18, 76))
            painter.drawText(QRectF(tx - 24, ty - 10, 48, 20), Qt.AlignmentFlag.AlignCenter, name)
        gloss_grad = QLinearGradient(cx, cy - outer_r, cx, cy - 10)
        gloss_grad.setColorAt(0.0, QColor(255, 255, 255, 130))
        gloss_grad.setColorAt(1.0, QColor(255, 255, 255, 0))
        painter.setPen(Qt.PenStyle.NoPen)
        painter.setBrush(gloss_grad)
        painter.drawEllipse(QPointF(cx, cy - outer_r * 0.44), outer_r * 0.68, outer_r * 0.32)

        center_grad = QRadialGradient(QPointF(cx - 8, cy - 10), inner_r)
        if self.hovered_sector:
            center_grad.setColorAt(0.0, QColor(255, 130, 185, 225))
            center_grad.setColorAt(1.0, QColor(255, 45, 130, 200))
        else:
            center_grad.setColorAt(0.0, QColor(255, 180, 218, 210))
            center_grad.setColorAt(1.0, QColor(255, 95, 170, 175))
        painter.setBrush(center_grad)
        painter.setPen(QPen(QColor(255, 255, 255, 225), 2.2))
        painter.drawEllipse(QPointF(cx, cy), inner_r - 2, inner_r - 2)

        painter.setPen(QPen(QColor(255, 255, 255, 210), 1.3, Qt.PenStyle.SolidLine, Qt.PenCapStyle.RoundCap))
        painter.drawLine(QPointF(cx - 34, cy - 4), QPointF(cx - 25, cy - 2))
        painter.drawLine(QPointF(cx - 34, cy + 4), QPointF(cx - 25, cy + 2))
        painter.drawLine(QPointF(cx + 34, cy - 4), QPointF(cx + 25, cy - 2))
        painter.drawLine(QPointF(cx + 34, cy + 4), QPointF(cx + 25, cy + 2))

        center_label = self.status_text if self.status_text else self.dragged_ext
        painter.setFont(QFont("Segoe UI", 8, QFont.Weight.Bold))
        painter.setPen(QColor(255, 255, 255))
        painter.drawText(QRectF(cx - 30, cy - 14, 60, 28), Qt.AlignmentFlag.AlignCenter, center_label)

    def process_files(self, files, target_format):
        pythoncom.CoInitialize()
        img_exts = {'.jpg', '.jpeg', '.png', '.webp', '.bmp', '.tiff', '.tif', '.ico', '.gif'}
        office_exts = {'.docx', '.doc', '.xlsx', '.xls', '.pptx', '.ppt', '.odt', '.ods', '.odp', '.rtf', '.txt', '.html', '.csv'}

        if target_format == "ZIP" and files:
            first = Path(files[0])
            zip_name = first.stem if len(files) == 1 else f"{first.stem}_arsip"
            try:
                with zipfile.ZipFile(first.parent / f"{zip_name}.zip", "w", zipfile.ZIP_DEFLATED) as zf:
                    for f in files:
                        p = Path(f)
                        if p.is_file():
                            zf.write(p, arcname=p.name)
                        elif p.is_dir():
                            for sub in p.rglob("*"):
                                if sub.is_file():
                                    zf.write(sub, arcname=sub.relative_to(p.parent))
            except Exception as e:
                print(f"Gagal membuat ZIP: {e}")
            pythoncom.CoUninitialize()
            self.signals.conversion_done.emit()
            return

        if target_format == "MERGE" and files:
            first = Path(files[0])
            merged_doc = fitz.open()
            try:
                for f in sorted(files):
                    p = Path(f)
                    if p.suffix.lower() == '.pdf':
                        src = fitz.open(str(p))
                        merged_doc.insert_pdf(src)
                        src.close()
                    elif p.suffix.lower() in img_exts:
                        img_doc = fitz.open(str(p))
                        pdf_bytes = img_doc.convert_to_pdf()
                        img_doc.close()
                        src = fitz.open("pdf", pdf_bytes)
                        merged_doc.insert_pdf(src)
                        src.close()
                if len(merged_doc) > 0:
                    merged_doc.save(str(first.parent / f"{first.stem}_merged.pdf"), garbage=3, deflate=True)
            except Exception as e:
                print(f"Gagal menggabungkan PDF: {e}")
            finally:
                merged_doc.close()
            pythoncom.CoUninitialize()
            self.signals.conversion_done.emit()
            return

        for file_path in files:
            path = Path(file_path)
            ext = path.suffix.lower()
            out_dir = path.parent
            out_file = out_dir / f"{path.stem}.{target_format.lower()}"

            try:
                if target_format == "NO BG" and ext in img_exts:
                    import cv2
                    import numpy as np
                    pil_src = Image.open(path).convert("RGB")
                    orig_w, orig_h = pil_src.size
                    scale = min(1.0, 520 / max(orig_w, orig_h))
                    small = pil_src.resize((int(orig_w * scale), int(orig_h * scale)), Image.Resampling.LANCZOS)
                    img_np = np.array(small)
                    h, w = img_np.shape[:2]
                    mask = np.zeros((h, w), np.uint8)
                    bgd_model, fgd_model = np.zeros((1, 65), np.float64), np.zeros((1, 65), np.float64)
                    mx, my = max(4, int(w * 0.05)), max(4, int(h * 0.05))
                    cv2.grabCut(img_np, mask, (mx, my, w - mx * 2, h - my * 2), bgd_model, fgd_model, 3, cv2.GC_INIT_WITH_RECT)
                    alpha_small = np.where((mask == 2) | (mask == 0), 0, 255).astype("uint8")
                    alpha_pil = Image.fromarray(alpha_small).resize((orig_w, orig_h), Image.Resampling.BILINEAR)
                    res = pil_src.convert("RGBA")
                    res.putalpha(alpha_pil)
                    res.save(out_dir / f"{path.stem}_nobg.png", "PNG")

                elif target_format == "HD" and ext in img_exts:
                    img = Image.open(path).convert("RGB")
                    up = img.resize((img.width * 2, img.height * 2), Image.Resampling.LANCZOS)
                    up = ImageOps.autocontrast(up, cutoff=0.5)
                    up = ImageEnhance.Color(up).enhance(1.12)
                    up = ImageEnhance.Sharpness(up).enhance(1.35)
                    up = up.filter(ImageFilter.UnsharpMask(radius=1.3, percent=130, threshold=3))
                    up.save(out_dir / f"{path.stem}_HD.png", "PNG")

                elif target_format == "TINY":
                    if ext == '.pdf':
                        doc = fitz.open(str(path))
                        doc.save(str(out_dir / f"{path.stem}_compressed.pdf"), garbage=4, deflate=True, clean=True)
                        doc.close()
                    elif ext in img_exts:
                        Image.open(path).convert("RGB").save(out_dir / f"{path.stem}_compressed.jpg", "JPEG", quality=70, optimize=True)

                elif target_format in ("JPG", "PNG", "WEBP") and ext in img_exts:
                    img = Image.open(path)
                    if target_format == "JPG": img.convert("RGB").save(out_file, "JPEG", quality=95)
                    elif target_format == "PNG": img.convert("RGBA").save(out_file, "PNG")
                    elif target_format == "WEBP": img.convert("RGBA").save(out_file, "WEBP", quality=90)

                elif target_format in ("JPG", "PNG", "WEBP") and ext == '.pdf':
                    doc = fitz.open(str(path))
                    for i, page in enumerate(doc):
                        suffix_num = f"_{i+1}" if len(doc) > 1 else ""
                        page.get_pixmap(dpi=150).save(str(out_dir / f"{path.stem}{suffix_num}.{target_format.lower()}"))
                    doc.close()

                elif target_format == "PDF":
                    if ext in office_exts:
                        convert_office_to_pdf_windows(path, out_file)
                    elif ext in img_exts:
                        Image.open(path).convert("RGB").save(out_file, "PDF", resolution=150.0)

                elif target_format == "DOCX" and ext == '.pdf':
                    cv = Converter(str(path))
                    cv.convert(str(out_file))
                    cv.close()

                elif target_format == "TXT" and ext == '.pdf':
                    doc = fitz.open(str(path))
                    full_text = "\n\n".join(page.get_text() for page in doc)
                    doc.close()
                    out_file.write_text(full_text, encoding="utf-8")

            except Exception as e:
                print(f"Gagal memproses {path.name} ke {target_format}: {e}")

        pythoncom.CoUninitialize()
        self.signals.conversion_done.emit()

def check_github_updates(signals: AppSignals):
    try:
        req = urllib.request.Request(API_LATEST_URL, headers={"User-Agent": APP_NAME})
        with urllib.request.urlopen(req, timeout=8) as resp:
            data = json.loads(resp.read().decode("utf-8"))
            tag = data.get("tag_name", "").lstrip("v").strip()
            body = data.get("body", "Peningkatan performa dan fitur baru.")
            assets = data.get("assets", [])
            if tag and tag != APP_VERSION:
                exe_url = next((a["browser_download_url"] for a in assets if a["name"].endswith(".exe")), None)
                if exe_url:
                    signals.update_available.emit(tag, exe_url, body)
    except Exception:
        pass

def start_windows_monitor(signals: AppSignals):
    combo_active = False
    timer = QTimer()
    def check_keys():
        nonlocal combo_active
        ctrl_held = (win32api.GetAsyncKeyState(0x11) & 0x8000) != 0
        shift_held = (win32api.GetAsyncKeyState(0x10) & 0x8000) != 0
        if ctrl_held and shift_held and not combo_active:
            combo_active = True
            if is_cursor_over_file_manager():
                signals.combo_pressed.emit()
        elif (not ctrl_held or not shift_held) and combo_active:
            combo_active = False
            signals.combo_released.emit()
    timer.timeout.connect(check_keys)
    timer.start(40)
    return timer

def main():
    app = QApplication(sys.argv)
    app.setApplicationName(APP_NAME)
    app.setQuitOnLastWindowClosed(False)
    signals = AppSignals()
    window = RadialConverterWheel(signals)
    signals.combo_pressed.connect(window.show_window)
    signals.combo_released.connect(window.hide_window)
    window._win_timer = start_windows_monitor(signals)
    threading.Thread(target=check_github_updates, args=(signals,), daemon=True).start()
    sys.exit(app.exec())

if __name__ == "__main__":
    main()
