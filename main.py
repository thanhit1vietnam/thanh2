import sys
import os
import time
import math
import wave
import struct
import socket
import platform
import tempfile
import webbrowser
import subprocess
from datetime import datetime

import psutil
import openpyxl
from openpyxl.styles import Font as XLFont, PatternFill, Alignment, Border, Side

from PyQt6.QtCore import Qt, QTimer, QThread, pyqtSignal, QRectF
from PyQt6.QtGui import QPainter, QPen, QColor, QFont, QTextDocument, QPageSize
from PyQt6.QtPrintSupport import QPrinter
from PyQt6.QtWidgets import (
    QApplication, QMainWindow, QWidget, QVBoxLayout, QHBoxLayout,
    QGridLayout, QLabel, QPushButton, QLineEdit, QScrollArea, QFrame,
    QStackedWidget, QTreeWidget, QTreeWidgetItem, QTextEdit,
    QFileDialog, QMessageBox, QProgressBar, QComboBox
)

# Hỗ trợ WMI & Winsound trên Windows
try:
    import wmi
    import pythoncom
    HAS_WMI = True
except ImportError:
    HAS_WMI = False

try:
    import winsound
    HAS_WINSOUND = True
except ImportError:
    HAS_WINSOUND = False


# ==========================================
# 4 GIAO DIỆN MÀU (THEMES) GIỐNG ẢNH MẪU
# ==========================================
THEMES = {
    "Ngọc Bích": {
        "bg": "#F3FBF9", "sidebar": "#E6F7F2", "card": "#FFFFFF",
        "accent": "#0D9488", "accent_soft": "#CCFBF1", "text": "#134E4A",
        "muted": "#5B7875", "border": "#C5EAE1", "badge_bg": "#CCFBF1"
    },
    "Lục Bảo": {
        "bg": "#F3FBF4", "sidebar": "#E6F6E8", "card": "#FFFFFF",
        "accent": "#16A34A", "accent_soft": "#DCFCE7", "text": "#14532D",
        "muted": "#5A7562", "border": "#C6E9CC", "badge_bg": "#DCFCE7"
    },
    "Hoàng Kim": {
        "bg": "#FFFDF8", "sidebar": "#FFF6E8", "card": "#FFFFFF",
        "accent": "#D97706", "accent_soft": "#FDE68A", "text": "#1F2937",
        "muted": "#6B7280", "border": "#F2E3C9", "badge_bg": "#FEF3C7"
    },
    "Đêm Xanh": {
        "bg": "#0F172A", "sidebar": "#1E293B", "card": "#1E293B",
        "accent": "#38BDF8", "accent_soft": "#0C4A6E", "text": "#F8FAFC",
        "muted": "#94A3B8", "border": "#334155", "badge_bg": "#1E3A5F"
    }
}

# Đường dẫn trang tải Driver chính hãng theo nhà sản xuất
VENDOR_DRIVER_URLS = {
    "gigabyte": "https://www.gigabyte.com/Support",
    "asus": "https://www.asus.com/support/download-center/",
    "msi": "https://www.msi.com/support/download/",
    "asrock": "https://www.asrock.com/support/",
    "dell": "https://www.dell.com/support/home/",
    "hp": "https://support.hp.com/drivers",
    "hewlett": "https://support.hp.com/drivers",
    "lenovo": "https://pcsupport.lenovo.com/",
    "acer": "https://www.acer.com/support/drivers-and-manuals",
    "intel": "https://www.intel.com/content/www/us/en/download-center/home.html",
}


# ==========================================
# WIDGET ĐỒNG HỒ TRÒN (CIRCULAR GAUGE)
# ==========================================
class CircularGauge(QWidget):
    def __init__(self, title, color="#22C55E", is_pc_card=False):
        super().__init__()
        self.title = title
        self.color = QColor(color)
        self.is_pc_card = is_pc_card
        self.value = 0.0
        self.center_text = "0%"
        self.sub_text = ""
        self.footer_text = ""
        self.dark_mode = False
        self.setMinimumSize(148, 175)

    def set_dark_mode(self, is_dark):
        self.dark_mode = is_dark
        self.update()

    def set_data(self, value, center_text, sub_text="", footer_text="", title=None):
        self.value = max(0.0, min(100.0, float(value)))
        self.center_text = center_text
        self.sub_text = sub_text
        self.footer_text = footer_text
        if title is not None:
            self.title = title
        self.update()

    def paintEvent(self, event):
        painter = QPainter(self)
        painter.setRenderHint(QPainter.RenderHint.Antialiasing)

        w, h = self.width(), self.height()
        size = min(w - 28, 102)
        rect = QRectF((w - size) / 2, 8, size, size)

        track_color = QColor("#334155") if self.dark_mode else QColor("#E5E7EB")
        text_primary = QColor("#F8FAFC") if self.dark_mode else QColor("#1F2937")
        text_muted = QColor("#94A3B8") if self.dark_mode else QColor("#6B7280")

        # Vòng nền
        bg_pen = QPen(track_color, 8, Qt.PenStyle.SolidLine, Qt.PenCapStyle.RoundCap)
        painter.setPen(bg_pen)
        painter.drawArc(rect, 225 * 16, -270 * 16)

        # Vòng tiến trình
        fg_pen = QPen(self.color, 8, Qt.PenStyle.SolidLine, Qt.PenCapStyle.RoundCap)
        painter.setPen(fg_pen)
        span = int(-270 * (self.value / 100.0) * 16)
        painter.drawArc(rect, 225 * 16, span)

        # Nội dung ở giữa vòng tròn
        if self.is_pc_card:
            painter.setPen(text_primary)
            painter.setFont(QFont("Segoe UI Emoji", 24))
            painter.drawText(QRectF(rect.x(), rect.y() + 18, rect.width(), 56),
                             Qt.AlignmentFlag.AlignCenter, "🖥️")
        else:
            painter.setPen(text_primary)
            painter.setFont(QFont("Segoe UI", 13, QFont.Weight.Bold))
            painter.drawText(QRectF(rect.x(), rect.y() + 24, rect.width(), 28),
                             Qt.AlignmentFlag.AlignCenter, self.center_text)

            painter.setPen(text_muted)
            painter.setFont(QFont("Segoe UI", 7))
            painter.drawText(QRectF(rect.x() + 6, rect.y() + 52, rect.width() - 12, 24),
                             Qt.AlignmentFlag.AlignCenter, self.sub_text)

        # Tiêu đề dưới vòng tròn
        painter.setPen(text_primary)
        painter.setFont(QFont("Segoe UI", 9, QFont.Weight.Bold))
        painter.drawText(QRectF(2, size + 12, w - 4, 20),
                         Qt.AlignmentFlag.AlignCenter, self.title)

        # Mô tả phần cứng dưới cùng
        painter.setPen(text_muted)
        painter.setFont(QFont("Segoe UI", 7))
        painter.drawText(QRectF(4, size + 33, w - 8, 42),
                         Qt.AlignmentFlag.AlignHCenter | Qt.TextFlag.TextWordWrap, self.footer_text)


# ==========================================
# LUỒNG QUÉT PHẦN CỨNG CHI TIẾT (WMI)
# ==========================================
class HardwareScanThread(QThread):
    finished_scan = pyqtSignal(dict)

    def run(self):
        data = {
            "pc_type": {}, "serial": {}, "mainboard": {}, "bios": {},
            "os": {}, "cpu": {}, "ram": {}, "gpu": {}, "disks": {}, "network": {},
            "cpu_name": platform.processor() or "CPU",
            "gpu_name": "Không xác định",
            "gpu_vram": "N/A",
            "manufacturer": ""
        }

        if HAS_WMI:
            pythoncom.CoInitialize()
            try:
                c = wmi.WMI()

                # 1. Loại máy tính
                cs = c.Win32_ComputerSystem()[0]
                enclosure = c.Win32_SystemEnclosure()[0]
                chassis_types = enclosure.ChassisTypes or [3]
                is_laptop = any(t in [8, 9, 10, 14, 31] for t in chassis_types)
                battery = psutil.sensors_battery()

                data["manufacturer"] = str(cs.Manufacturer or "").strip()
                data["pc_type"] = {
                    "Loại máy": "Laptop" if is_laptop else "Desktop",
                    "Nhà sản xuất": data["manufacturer"] or "Default string",
                    "Tên máy": str(cs.Name).strip(),
                    "Model": str(cs.Model).strip(),
                    "System Family": str(getattr(cs, "SystemFamily", "N/A")).strip(),
                    "Pin": f"{battery.percent}% ({'Đang sạc' if battery.power_plugged else 'Dùng pin'})"
                           if battery else "✖ Không có (Desktop)"
                }

                # 2. Service Tag / UUID
                csp = c.Win32_ComputerSystemProduct()[0]
                data["serial"] = {
                    "UUID": str(csp.UUID).strip(),
                    "Serial Number": str(enclosure.SerialNumber).strip()
                }

                # 3. Mainboard
                bb = c.Win32_BaseBoard()[0]
                mb_mfg = str(bb.Manufacturer).strip()
                if not data["manufacturer"] or data["manufacturer"].lower() == "default string":
                    data["manufacturer"] = mb_mfg
                data["mainboard"] = {
                    "Nhà sản xuất": mb_mfg,
                    "Model": str(bb.Product).strip(),
                    "Serial": str(bb.SerialNumber).strip(),
                    "Version": str(bb.Version).strip()
                }

                # 4. BIOS / UEFI
                bios = c.Win32_BIOS()[0]
                rel = str(bios.ReleaseDate)[:8] if bios.ReleaseDate else ""
                if len(rel) == 8:
                    rel = f"{rel[6:8]}/{rel[4:6]}/{rel[0:4]}"
                data["bios"] = {
                    "Nhà sản xuất": str(bios.Manufacturer).strip(),
                    "Phiên bản": str(bios.SMBIOSBIOSVersion).strip(),
                    "Ngày phát hành": rel or "N/A",
                    "SMBIOS Version": f"{bios.SMBIOSMajorVersion}.{bios.SMBIOSMinorVersion}"
                }

                # 5. Hệ điều hành
                os_info = c.Win32_OperatingSystem()[0]
                install_date = str(os_info.InstallDate)[:8] if os_info.InstallDate else ""
                if len(install_date) == 8:
                    install_date = f"{install_date[6:8]}/{install_date[4:6]}/{install_date[0:4]}"
                data["os"] = {
                    "Tên HĐH": str(os_info.Caption).strip(),
                    "Phiên bản": str(os_info.Version).strip(),
                    "Kiến trúc": str(os_info.OSArchitecture).strip(),
                    "Build Number": str(os_info.BuildNumber).strip(),
                    "Ngày cài đặt": install_date or "N/A"
                }

                # 6. CPU
                cpu = c.Win32_Processor()[0]
                data["cpu_name"] = str(cpu.Name).strip()
                data["cpu"] = {
                    "Tên CPU": data["cpu_name"],
                    "Số nhân / Luồng": f"{cpu.NumberOfCores} nhân / {cpu.NumberOfLogicalProcessors} luồng",
                    "Xung nhịp cơ bản": f"{cpu.MaxClockSpeed} MHz",
                    "Socket": str(cpu.SocketDesignation).strip()
                }

                # 7. RAM
                ram_sticks = c.Win32_PhysicalMemory()
                ram_dict = {"Tổng dung lượng": f"{psutil.virtual_memory().total / (1024**3):.1f} GB"}
                for idx, stick in enumerate(ram_sticks, 1):
                    cap_gb = int(stick.Capacity or 0) / (1024**3)
                    spd = getattr(stick, "Speed", "N/A")
                    mfg = str(getattr(stick, "Manufacturer", "")).strip()
                    ram_dict[f"Khe RAM {idx}"] = f"{cap_gb:.0f} GB - {spd} MHz ({mfg})"
                data["ram"] = ram_dict

                # 8. GPU
                gpus = c.Win32_VideoController()
                gpu_dict = {}
                for idx, g in enumerate(gpus, 1):
                    g_name = str(g.Name).strip()
                    vram_b = int(g.AdapterRAM or 0)
                    vram_s = f"{vram_b / (1024**3):.1f} GB" if vram_b > 0 else "Shared/N/A"
                    if idx == 1:
                        data["gpu_name"] = g_name
                        data["gpu_vram"] = f"{vram_s} VRAM"
                    gpu_dict[f"GPU {idx}"] = f"{g_name} ({vram_s})"
                    gpu_dict[f"Driver {idx}"] = str(g.DriverVersion).strip()
                data["gpu"] = gpu_dict

                # 9. Ổ cứng vật lý
                disks_dict = {}
                for idx, d in enumerate(c.Win32_DiskDrive(), 1):
                    size_gb = int(d.Size or 0) / (1024**3)
                    disks_dict[f"Ổ đĩa {idx}"] = f"{str(d.Model).strip()} ({size_gb:.0f} GB - {d.InterfaceType})"
                data["disks"] = disks_dict

                # 10. Mạng
                net_dict = {}
                for nic in c.Win32_NetworkAdapterConfiguration(IPEnabled=True):
                    ips = ", ".join(nic.IPAddress) if nic.IPAddress else "N/A"
                    net_dict[str(nic.Description)[:32]] = f"IP: {ips} | MAC: {nic.MACAddress}"
                data["network"] = net_dict or {"Trạng thái": "Không có kết nối mạng"}

            except Exception as e:
                data["pc_type"]["Ghi chú"] = f"Lỗi đọc WMI: {e}"
            finally:
                pythoncom.CoUninitialize()
        else:
            data["pc_type"] = {"Tên máy": socket.gethostname(), "HĐH": platform.system()}
            data["os"] = {"Tên HĐH": platform.platform()}
            data["cpu"] = {"Tên CPU": platform.processor() or "Unknown"}

        self.finished_scan.emit(data)


# ==========================================
# LUỒNG CHẠY LỆNH HỆ THỐNG (ASYNC CONSOLE)
# ==========================================
class CommandRunnerThread(QThread):
    output_line = pyqtSignal(str)
    finished_cmd = pyqtSignal(int)

    def __init__(self, command):
        super().__init__()
        self.command = command

    def run(self):
        try:
            proc = subprocess.Popen(
                self.command, shell=True,
                stdout=subprocess.PIPE, stderr=subprocess.STDOUT,
                text=True, encoding="utf-8", errors="replace"
            )
            for line in proc.stdout:
                self.output_line.emit(line.rstrip())
            code = proc.wait()
            self.finished_cmd.emit(code)
        except Exception as e:
            self.output_line.emit(f"Lỗi thực thi: {e}")
            self.finished_cmd.emit(-1)


# ==========================================
# LUỒNG ĐO TỐC ĐỘ Ổ ĐĨA THỰC TẾ (MB/S)
# ==========================================
class DiskBenchThread(QThread):
    progress = pyqtSignal(int, str)
    finished_bench = pyqtSignal(float, float)

    def __init__(self, target_dir, size_mb=128):
        super().__init__()
        self.target_dir = target_dir
        self.size_mb = size_mb

    def run(self):
        test_file = os.path.join(self.target_dir, f"btp_bench_{int(time.time())}.tmp")
        chunk = os.urandom(1024 * 1024)  # 1 MB
        try:
            # Ghi tuần tự
            self.progress.emit(10, f"Đang kiểm tra tốc độ GHI ({self.size_mb} MB)...")
            t0 = time.perf_counter()
            with open(test_file, "wb") as f:
                for i in range(self.size_mb):
                    f.write(chunk)
                    if i % 8 == 0:
                        self.progress.emit(10 + int(40 * i / self.size_mb), f"Đang ghi {i}/{self.size_mb} MB...")
                f.flush()
                os.fsync(f.fileno())
            write_speed = self.size_mb / max(0.001, time.perf_counter() - t0)

            # Đọc tuần tự
            self.progress.emit(55, f"Đang kiểm tra tốc độ ĐỌC ({self.size_mb} MB)...")
            t1 = time.perf_counter()
            with open(test_file, "rb") as f:
                i = 0
                while f.read(1024 * 1024):
                    i += 1
                    if i % 8 == 0:
                        self.progress.emit(55 + int(40 * i / self.size_mb), f"Đang đọc {i}/{self.size_mb} MB...")
            read_speed = self.size_mb / max(0.001, time.perf_counter() - t1)

            self.progress.emit(100, "Hoàn tất đo tốc độ ổ đĩa!")
            self.finished_bench.emit(read_speed, write_speed)
        except Exception as e:
            self.progress.emit(0, f"Lỗi đo ổ đĩa: {e}")
            self.finished_bench.emit(0.0, 0.0)
        finally:
            if os.path.exists(test_file):
                try:
                    os.remove(test_file)
                except OSError:
                    pass


# ==========================================
# WIDGET KIỂM TRA BÀN PHÍM & LOA
# ==========================================
class HardwareTesterWidget(QWidget):
    def __init__(self):
        super().__init__()
        self.key_buttons = {}
        self.setFocusPolicy(Qt.FocusPolicy.StrongFocus)
        layout = QVBoxLayout(self)
        layout.setSpacing(14)

        # Phần kiểm tra Loa
        audio_card = QFrame()
        audio_card.setStyleSheet("background:#FFFFFF; border:1px solid #E5E7EB; border-radius:10px; padding:12px;")
        a_lay = QHBoxLayout(audio_card)
        a_lay.addWidget(QLabel("🔊 Kiểm tra Loa (Âm thanh mẫu):"))
        btn_left = QPushButton("Loa Trái (Left)")
        btn_right = QPushButton("Loa Phải (Right)")
        btn_stereo = QPushButton("Cả 2 Loa (Stereo)")
        for b, mode in [(btn_left, "L"), (btn_right, "R"), (btn_stereo, "S")]:
            b.setStyleSheet("background:#2563EB; color:white; font-weight:bold; padding:6px 14px; border-radius:6px;")
            b.clicked.connect(lambda checked, m=mode: self.play_test_tone(m))
            a_lay.addWidget(b)
        a_lay.addStretch()
        layout.addWidget(audio_card)

        # Phần kiểm tra Bàn phím
        kb_card = QFrame()
        kb_card.setStyleSheet("background:#FFFFFF; border:1px solid #E5E7EB; border-radius:10px; padding:12px;")
        kb_lay = QVBoxLayout(kb_card)
        hdr_row = QHBoxLayout()
        hdr_row.addWidget(QLabel("⌨️ Kiểm tra Bàn Phím (Nhấn phím bất kỳ — phím sáng xanh là hoạt động):"))
        btn_reset = QPushButton("Đặt lại phím")
        btn_reset.clicked.connect(self.reset_keys)
        hdr_row.addStretch()
        hdr_row.addWidget(btn_reset)
        kb_lay.addLayout(hdr_row)

        rows = [
            ["ESC", "F1", "F2", "F3", "F4", "F5", "F6", "F7", "F8", "F9", "F10", "F11", "F12"],
            ["1", "2", "3", "4", "5", "6", "7", "8", "9", "0", "-", "=", "BACKSPACE"],
            ["TAB", "Q", "W", "E", "R", "T", "Y", "U", "I", "O", "P", "[", "]"],
            ["CAPS", "A", "S", "D", "F", "G", "H", "J", "K", "L", ";", "'", "ENTER"],
            ["SHIFT", "Z", "X", "C", "V", "B", "N", "M", ",", ".", "/", "SPACE"]
        ]
        for r in rows:
            h_row = QHBoxLayout()
            h_row.setSpacing(4)
            for k in r:
                lbl = QLabel(k)
                lbl.setAlignment(Qt.AlignmentFlag.AlignCenter)
                lbl.setMinimumSize(46 if len(k) <= 2 else 74, 38)
                lbl.setStyleSheet(
                    "background:#F3F4F6; color:#1F2937; border:1px solid #D1D5DB; "
                    "border-radius:6px; font-weight:bold;"
                )
                self.key_buttons[k] = lbl
                h_row.addWidget(lbl)
            kb_lay.addLayout(h_row)
        layout.addWidget(kb_card)
        layout.addStretch()

    def keyPressEvent(self, event):
        key_map = {
            Qt.Key.Key_Escape: "ESC", Qt.Key.Key_Backspace: "BACKSPACE",
            Qt.Key.Key_Tab: "TAB", Qt.Key.Key_CapsLock: "CAPS",
            Qt.Key.Key_Return: "ENTER", Qt.Key.Key_Enter: "ENTER",
            Qt.Key.Key_Shift: "SHIFT", Qt.Key.Key_Space: "SPACE",
        }
        for i in range(1, 13):
            key_map[getattr(Qt.Key, f"Key_F{i}")] = f"F{i}"

        name = key_map.get(event.key(), event.text().upper())
        if name in self.key_buttons:
            self.key_buttons[name].setStyleSheet(
                "background:#22C55E; color:white; border:1px solid #16A34A; "
                "border-radius:6px; font-weight:bold;"
            )

    def reset_keys(self):
        for lbl in self.key_buttons.values():
            lbl.setStyleSheet(
                "background:#F3F4F6; color:#1F2937; border:1px solid #D1D5DB; "
                "border-radius:6px; font-weight:bold;"
            )

    def play_test_tone(self, mode):
        if not HAS_WINSOUND:
            QMessageBox.information(self, "Âm thanh", "Chức năng phát âm thanh hoạt động trên Windows.")
            return
        tmp_wav = os.path.join(tempfile.gettempdir(), f"btp_tone_{mode}.wav")
        sample_rate = 44100
        duration = 0.8
        freq = 523.25  # C5
        with wave.open(tmp_wav, "w") as wf:
            wf.setnchannels(2)
            wf.setsampwidth(2)
            wf.setframerate(sample_rate)
            frames = bytearray()
            for i in range(int(sample_rate * duration)):
                val = int(20000 * math.sin(2 * math.pi * freq * i / sample_rate))
                left = val if mode in ("L", "S") else 0
                right = val if mode in ("R", "S") else 0
                frames += struct.pack("<hh", left, right)
            wf.writeframes(frames)
        winsound.PlaySound(tmp_wav, winsound.SND_FILENAME | winsound.SND_ASYNC)


# ==========================================
# CỬA SỔ CHÍNH: BTP TOOL PRO
# ==========================================
class BTPToolPro(QMainWindow):
    def __init__(self):
        super().__init__()
        self.setWindowTitle("Bạch Tịnh Phong Tool Pro — Công Cụ Kỹ Thuật Máy Tính")
        self.resize(1300, 800)

        self.current_theme = "Hoàng Kim"
        self.current_lang = "VI"
        self.hw_data = {}
        self.theme_buttons = {}
        self.last_net = psutil.net_io_counters()
        self.last_net_time = time.time()

        self._build_ui()
        self.apply_theme("Hoàng Kim")
        self.start_hardware_scan()

        # Cập nhật đồng hồ đo thời gian thực mỗi 1.5 giây
        self.timer = QTimer(self)
        self.timer.timeout.connect(self.update_realtime_stats)
        self.timer.start(1500)

    def _build_ui(self):
        central = QWidget()
        self.setCentralWidget(central)
        root = QHBoxLayout(central)
        root.setContentsMargins(0, 0, 0, 0)
        root.setSpacing(0)

        # ============ SIDEBAR TRÁI ============
        self.sidebar = QFrame()
        self.sidebar.setFixedWidth(275)
        self.sidebar.setObjectName("Sidebar")
        sb_layout = QVBoxLayout(self.sidebar)
        sb_layout.setContentsMargins(12, 12, 12, 12)
        sb_layout.setSpacing(8)

        # Logo & Branding
        brand_row = QHBoxLayout()
        logo_lbl = QLabel("BP")
        logo_lbl.setFixedSize(38, 38)
        logo_lbl.setAlignment(Qt.AlignmentFlag.AlignCenter)
        logo_lbl.setStyleSheet(
            "background: qlineargradient(x1:0, y1:0, x2:1, y2:1, stop:0 #F59E0B, stop:1 #0D9488); "
            "color:white; font-weight:bold; font-size:15px; border-radius:10px;"
        )
        brand_txt = QVBoxLayout()
        brand_txt.setSpacing(1)
        title_line = QHBoxLayout()
        t_lbl = QLabel("BTP Tool")
        t_lbl.setFont(QFont("Segoe UI", 12, QFont.Weight.Bold))
        pro_lbl = QLabel("PRO")
        pro_lbl.setStyleSheet("background:#F59E0B; color:white; font-size:9px; font-weight:bold; padding:2px 6px; border-radius:5px;")
        title_line.addWidget(t_lbl)
        title_line.addWidget(pro_lbl)
        title_line.addStretch()
        sub_lbl = QLabel("Công Cụ Kỹ Thuật Máy Tính")
        sub_lbl.setStyleSheet("font-size:10px; color:#6B7280;")
        brand_txt.addLayout(title_line)
        brand_txt.addWidget(sub_lbl)
        brand_row.addWidget(logo_lbl)
        brand_row.addLayout(brand_txt)
        sb_layout.addLayout(brand_row)

        # 4 nút chọn Theme
        theme_row = QHBoxLayout()
        theme_row.setSpacing(4)
        for name in THEMES.keys():
            b = QPushButton(name)
            b.setCursor(Qt.CursorShape.PointingHandCursor)
            b.setFont(QFont("Segoe UI", 8))
            b.clicked.connect(lambda checked, n=name: self.apply_theme(n))
            self.theme_buttons[name] = b
            theme_row.addWidget(b)
        sb_layout.addLayout(theme_row)

        # Nút đổi ngôn ngữ
        lang_row = QHBoxLayout()
        self.btn_vi = QPushButton("🇻🇳 Tiếng Việt")
        self.btn_en = QPushButton("🇺🇸 English")
        self.btn_vi.clicked.connect(lambda: self.set_language("VI"))
        self.btn_en.clicked.connect(lambda: self.set_language("EN"))
        lang_row.addWidget(self.btn_vi)
        lang_row.addWidget(self.btn_en)
        sb_layout.addLayout(lang_row)

        # Thanh tìm kiếm nhanh
        self.search_input = QLineEdit()
        self.search_input.setPlaceholderText("🔍 Tìm nhanh chức năng...")
        self.search_input.textChanged.connect(self.filter_menu)
        sb_layout.addWidget(self.search_input)

        # Cây menu 12 nhóm chức năng giống ảnh
        self.menu_tree = QTreeWidget()
        self.menu_tree.setHeaderHidden(True)
        self.menu_tree.setIndentation(14)
        self.menu_tree.itemClicked.connect(self.on_menu_clicked)
        self._populate_menu()
        sb_layout.addWidget(self.menu_tree)

        root.addWidget(self.sidebar)

        # ============ NỘI DUNG PHẢI ============
        right = QWidget()
        r_layout = QVBoxLayout(right)
        r_layout.setContentsMargins(18, 12, 18, 8)
        r_layout.setSpacing(10)

        # Header trên cùng
        top_bar = QHBoxLayout()
        self.page_title = QLabel("🖥️  Xem Cấu Hình Máy Tính")
        self.page_title.setFont(QFont("Segoe UI", 14, QFont.Weight.Bold))
        self.clock_lbl = QLabel()
        self.clock_lbl.setFont(QFont("Segoe UI", 9))
        self.clock_lbl.setStyleSheet("color:#6B7280;")
        life_lbl = QLabel("● LIFETIME")
        life_lbl.setStyleSheet("background:#DCFCE7; color:#059669; font-weight:bold; padding:4px 12px; border-radius:12px;")
        top_bar.addWidget(self.page_title)
        top_bar.addStretch()
        top_bar.addWidget(self.clock_lbl)
        top_bar.addWidget(life_lbl)
        r_layout.addLayout(top_bar)

        # Vùng trang chức năng (StackedWidget)
        self.pages = QStackedWidget()
        self.page_sysinfo = self._build_sysinfo_page()
        self.page_console = self._build_console_page()
        self.page_bench = self._build_disk_bench_page()
        self.page_hw_test = HardwareTesterWidget()

        self.pages.addWidget(self.page_sysinfo)
        self.pages.addWidget(self.page_console)
        self.pages.addWidget(self.page_bench)
        self.pages.addWidget(self.page_hw_test)
        r_layout.addWidget(self.pages)

        # Thanh trạng thái dưới cùng
        footer = QHBoxLayout()
        self.status_lbl = QLabel("● Sẵn sàng...")
        self.status_lbl.setStyleSheet("color:#10B981; font-weight:bold; font-size:11px;")
        mid_lbl = QLabel("Bạch Tịnh Phong Tool")
        mid_lbl.setStyleSheet("color:#6B7280; font-size:11px;")
        ver_lbl = QLabel("v20.5.1111.26")
        ver_lbl.setStyleSheet("color:#6B7280; font-size:11px;")
        footer.addWidget(self.status_lbl)
        footer.addStretch()
        footer.addWidget(mid_lbl)
        footer.addStretch()
        footer.addWidget(ver_lbl)
        r_layout.addLayout(footer)

        root.addWidget(right)

    def _populate_menu(self):
        self.menu_groups = {
            "THÔNG TIN MÁY TÍNH (3)": [
                "Xem Cấu Hình Máy Tính",
                "Tra Cứu CPU & Bo Mạch Chủ",
                "Kiểm Tra Key Windows & Office"
            ],
            "KIỂM TRA VÀ CHẨN ĐOÁN (4)": [
                "Chẩn Đoán Lỗi Hệ Thống",
                "Kiểm Tra Laptop Đã Sửa",
                "Kiểm Tra Bàn Phím, Loa, Camera",
                "Đo Tốc Độ Ổ Đĩa"
            ],
            "SỬA LỖI WINDOWS (3)": [
                "Sửa Lỗi Hệ Thống (SFC / DISM)",
                "Sửa Lỗi Windows Update",
                "Khởi Động Lại Windows Explorer"
            ],
            "DRIVER & MÁY IN (9)": [
                "Kiểm Tra Driver Thiếu",
                "Mở Device Manager",
                "Khởi Động Lại Dịch Vụ Máy In (Spooler)",
                "Xóa Hàng Đợi In Bị Kẹt",
                "Mở Quản Lý Máy In",
                "Xuất Danh Sách Driver Hiện Tại",
                "Mở Trang Driver Chính Hãng",
                "Kiểm Tra Cổng USB",
                "Kiểm Tra Thiết Bị Âm Thanh"
            ],
            "TỐI ƯU HỆ THỐNG WINDOWS (9)": [
                "Bật Chế Độ High Performance",
                "Bật Chế Độ Ultimate Performance",
                "Quản Lý Ứng Dụng Khởi Động (Startup)",
                "Tắt Hibernate Giải Phóng Ổ C",
                "Tối Ưu Ổ Đĩa (Defrag / TRIM)",
                "Kiểm Tra Hiệu Năng Hệ Thống",
                "Mở Quản Lý Dịch Vụ (Services)",
                "Mở Cấu Hình Hệ Thống (msconfig)",
                "Mở Resource Monitor"
            ],
            "CÀI ĐẶT PHẦN MỀM (6)": [
                "Cài Google Chrome (Winget)",
                "Cài 7-Zip (Winget)",
                "Cài UniKey / Bộ Gõ",
                "Cài VLC Media Player (Winget)",
                "Cài Visual C++ Redistributable",
                "Cập Nhật Tất Cả Phần Mềm (Winget)"
            ],
            "DỌN DẸP VÀ GỠ BỎ (7)": [
                "Dọn Rác Hệ Thống (%TEMP%)",
                "Dọn Rác Windows Prefetch",
                "Dọn Thùng Rác (Recycle Bin)",
                "Mở Disk Cleanup",
                "Dọn Cache Windows Update",
                "Mở Trình Gỡ Cài Đặt Ứng Dụng",
                "Kiểm Tra Dung Lượng Ổ Cứng"
            ],
            "QUẢN LÝ MẠNG VÀ CHIA SẺ (3)": [
                "Xem Địa Chỉ IP & DNS",
                "Làm Mới Mạng (Flush DNS / Reset)",
                "Kiểm Tra Ping & Tốc Độ Mạng"
            ],
            "SAO LƯU DỮ LIỆU VÀ USB BOOT (6)": [
                "Tạo Điểm Khôi Phục Hệ Thống",
                "Mở System Restore",
                "Mở Quản Lý Phân Vùng (DiskMgmt)",
                "Kiểm Tra Danh Sách USB Đang Cắm",
                "Kiểm Tra Định Dạng Ổ Đĩa (GPT/MBR)",
                "Mở Công Cụ Sao Lưu Windows"
            ],
            "BẢO MẬT MÁY TÍNH (6)": [
                "Kiểm Tra Trạng Thái Windows Defender",
                "Quét Nhanh Virus (Quick Scan)",
                "Kiểm Tra Tường Lửa (Firewall)",
                "Mở Windows Security",
                "Kiểm Tra Tài Khoản Người Dùng",
                "Kiểm Tra Cổng Mạng Đang Mở (Netstat)"
            ],
            "TIỆN ÍCH HỖ TRỢ (3)": [
                "Mở Task Manager",
                "Mở Control Panel",
                "Mở Registry Editor"
            ],
            "CẬP NHẬT PHẦN MỀM (1)": [
                "Kiểm Tra Phiên Bản BTP Tool Pro"
            ]
        }

        for group, items in self.menu_groups.items():
            parent = QTreeWidgetItem([group])
            parent.setFont(0, QFont("Segoe UI", 8, QFont.Weight.Bold))
            for sub in items:
                child = QTreeWidgetItem([sub])
                child.setFont(0, QFont("Segoe UI", 9))
                parent.addChild(child)
            self.menu_tree.addTopLevelItem(parent)
            if group.startswith("THÔNG TIN") or group.startswith("KIỂM TRA"):
                parent.setExpanded(True)

    # --- TRANG 1: XEM CẤU HÌNH MÁY TÍNH ---
    def _build_sysinfo_page(self):
        page = QWidget()
        layout = QVBoxLayout(page)
        layout.setContentsMargins(0, 0, 0, 0)
        layout.setSpacing(10)

        # Hàng 6 đồng hồ đo tròn
        gauge_row = QHBoxLayout()
        self.g_pc = CircularGauge(f"PC: {socket.gethostname()}", "#EA580C", is_pc_card=True)
        self.g_cpu = CircularGauge("CPU", "#22C55E")
        self.g_ram = CircularGauge("RAM", "#3B82F6")
        self.g_gpu = CircularGauge("GPU", "#A855F7")
        self.g_net = CircularGauge("Mạng", "#9CA3AF")
        self.g_disk = CircularGauge("Ổ Cứng", "#F59E0B")
        self.gauges = [self.g_pc, self.g_cpu, self.g_ram, self.g_gpu, self.g_net, self.g_disk]
        for g in self.gauges:
            gauge_row.addWidget(g)
        layout.addLayout(gauge_row)

        # Thanh nút hành động màu sắc giống ảnh
        btn_row = QHBoxLayout()
        btn_row.setSpacing(8)
        actions = [
            ("🔄 Quét Lại", "#F59E0B", "#FFFFFF", self.start_hardware_scan),
            ("📋 Sao Chép", "#E5E7EB", "#1F2937", self.copy_sysinfo),
            ("📊 Xuất Excel", "#10B981", "#FFFFFF", self.export_excel),
            ("📄 Xuất PDF", "#F43F5E", "#FFFFFF", self.export_pdf),
            ("🌐 Driver Hãng", "#3B82F6", "#FFFFFF", self.open_vendor_drivers),
            ("🔧 Driver Thiếu", "#EA580C", "#FFFFFF", self.check_missing_drivers),
        ]
        for text, bg, fg, fn in actions:
            b = QPushButton(text)
            b.setCursor(Qt.CursorShape.PointingHandCursor)
            b.setStyleSheet(
                f"background:{bg}; color:{fg}; font-weight:bold; "
                f"padding:7px 14px; border-radius:8px; border:none;"
            )
            b.clicked.connect(fn)
            btn_row.addWidget(b)
        btn_row.addStretch()
        self.scan_badge = QLabel("⏳ Đang quét...")
        self.scan_badge.setStyleSheet("background:#ECFDF5; color:#047857; padding:6px 14px; border-radius:12px; font-weight:bold;")
        btn_row.addWidget(self.scan_badge)
        layout.addLayout(btn_row)

        # Vùng cuộn 2 cột chứa thẻ thông tin phần cứng
        scroll = QScrollArea()
        scroll.setWidgetResizable(True)
        scroll.setFrameShape(QFrame.Shape.NoFrame)
        self.cards_container = QWidget()
        self.cards_grid = QGridLayout(self.cards_container)
        self.cards_grid.setSpacing(12)
        scroll.setWidget(self.cards_container)
        layout.addWidget(scroll)

        return page

    # --- TRANG 2: CONSOLE CHẠY CÔNG CỤ ---
    def _build_console_page(self):
        page = QWidget()
        layout = QVBoxLayout(page)
        self.tool_desc = QLabel("Chọn chức năng ở thanh bên trái để thực thi.")
        self.tool_desc.setFont(QFont("Segoe UI", 10))
        self.btn_run_tool = QPushButton("▶ Thực Thi Ngay")
        self.btn_run_tool.setFixedWidth(180)
        self.btn_run_tool.setCursor(Qt.CursorShape.PointingHandCursor)
        self.btn_run_tool.setStyleSheet(
            "background:#2563EB; color:white; font-weight:bold; padding:8px 16px; border-radius:8px;"
        )
        self.console_out = QTextEdit()
        self.console_out.setReadOnly(True)
        self.console_out.setFont(QFont("Consolas", 9))
        self.console_out.setStyleSheet("background:#0F172A; color:#E2E8F0; border-radius:10px; padding:12px;")
        layout.addWidget(self.tool_desc)
        layout.addWidget(self.btn_run_tool)
        layout.addWidget(self.console_out)
        return page

    # --- TRANG 3: ĐO TỐC ĐỘ Ổ ĐĨA ---
    def _build_disk_bench_page(self):
        page = QWidget()
        layout = QVBoxLayout(page)
        layout.setSpacing(12)

        top = QHBoxLayout()
        top.addWidget(QLabel("Chọn ổ đĩa cần đo:"))
        self.drive_combo = QComboBox()
        for part in psutil.disk_partitions():
            if "cdrom" not in part.opts and part.fstype:
                self.drive_combo.addItem(part.mountpoint)
        top.addWidget(self.drive_combo)

        self.btn_start_bench = QPushButton("⚡ Bắt Đầu Đo (128 MB)")
        self.btn_start_bench.setStyleSheet(
            "background:#F59E0B; color:white; font-weight:bold; padding:8px 18px; border-radius:8px;"
        )
        self.btn_start_bench.clicked.connect(self.start_disk_benchmark)
        top.addWidget(self.btn_start_bench)
        top.addStretch()
        layout.addLayout(top)

        self.bench_progress = QProgressBar()
        self.bench_status = QLabel("Sẵn sàng đo tốc độ đọc/ghi tuần tự.")
        self.bench_result = QLabel("Tốc độ ĐỌC: -- MB/s   |   Tốc độ GHI: -- MB/s")
        self.bench_result.setFont(QFont("Segoe UI", 14, QFont.Weight.Bold))
        self.bench_result.setStyleSheet("color:#0D9488; padding:12px;")

        layout.addWidget(self.bench_progress)
        layout.addWidget(self.bench_status)
        layout.addWidget(self.bench_result)
        layout.addStretch()
        return page

    def _create_info_card(self, title, accent_color, rows_dict):
        is_dark = self.current_theme == "Đêm Xanh"
        card_bg = "#1E293B" if is_dark else "#FFFFFF"
        border_c = "#334155" if is_dark else "#E5E7EB"
        lbl_muted = "#94A3B8" if is_dark else "#6B7280"
        lbl_val = "#F8FAFC" if is_dark else "#111827"

        card = QFrame()
        card.setObjectName("InfoCard")
        card.setStyleSheet(
            f"QFrame#InfoCard {{ background: {card_bg}; border: 1px solid {border_c}; "
            f"border-left: 4px solid {accent_color}; border-radius: 10px; }}"
        )
        vbox = QVBoxLayout(card)
        vbox.setContentsMargins(14, 10, 14, 12)

        hdr = QLabel(title)
        hdr.setFont(QFont("Segoe UI", 10, QFont.Weight.Bold))
        hdr.setStyleSheet(f"color: {accent_color}; border-bottom: 1px solid {border_c}; padding-bottom: 6px;")
        vbox.addWidget(hdr)

        grid = QGridLayout()
        grid.setVerticalSpacing(6)
        grid.setColumnStretch(1, 1)
        for idx, (k, v) in enumerate(rows_dict.items()):
            k_lbl = QLabel(f"{k}:")
            k_lbl.setStyleSheet(f"color: {lbl_muted};")
            v_lbl = QLabel(str(v))
            v_lbl.setStyleSheet(f"color: {lbl_val}; font-weight: bold;")
            v_lbl.setWordWrap(True)
            v_lbl.setTextInteractionFlags(Qt.TextInteractionFlag.TextSelectableByMouse)
            grid.addWidget(k_lbl, idx, 0, Qt.AlignmentFlag.AlignTop)
            grid.addWidget(v_lbl, idx, 1, Qt.AlignmentFlag.AlignTop)
        vbox.addLayout(grid)
        vbox.addStretch()
        return card

    # ==========================================
    # CẬP NHẬT THÔNG SỐ THỜI GIAN THỰC
    # ==========================================
    def update_realtime_stats(self):
        self.clock_lbl.setText(datetime.now().strftime("%H:%M:%S | %d/%m/%Y"))

        # CPU
        cpu_pct = psutil.cpu_percent()
        freq = psutil.cpu_freq()
        freq_s = f"{freq.current / 1000:.2f} GHz" if freq else ""
        self.g_cpu.set_data(cpu_pct, f"{cpu_pct:.0f}%", freq_s, self.hw_data.get("cpu_name", "CPU"))

        # RAM
        ram = psutil.virtual_memory()
        used_gb = ram.used / (1024**3)
        tot_gb = ram.total / (1024**3)
        self.g_ram.set_data(ram.percent, f"{ram.percent:.0f}%",
                            f"{used_gb:.1f} / {tot_gb:.1f} GB", f"{tot_gb:.1f} GB Total")

        # GPU
        self.g_gpu.set_data(18, "GPU", self.hw_data.get("gpu_vram", ""), self.hw_data.get("gpu_name", "GPU"))

        # Mạng
        now = time.time()
        net = psutil.net_io_counters()
        dt = max(0.1, now - self.last_net_time)
        speed_kb = ((net.bytes_recv - self.last_net.bytes_recv) +
                    (net.bytes_sent - self.last_net.bytes_sent)) / 1024 / dt
        self.last_net, self.last_net_time = net, now
        net_pct = min(100, speed_kb / 120)
        self.g_net.set_data(net_pct, f"{net_pct:.0f}%", f"{speed_kb:.1f} KB/s", "Ethernet / Wi-Fi")

        # Ổ cứng
        free_list = []
        c_pct = 0
        for part in psutil.disk_partitions():
            if "cdrom" in part.opts or not part.fstype:
                continue
            try:
                u = psutil.disk_usage(part.mountpoint)
                if part.device.upper().startswith("C"):
                    c_pct = u.percent
                gb = u.free / (1024**3)
                free_list.append(f"{part.device[:2]} {gb:.0f}GB" if gb < 1000 else f"{part.device[:2]} {gb/1024:.1f}TB")
            except PermissionError:
                pass
        self.g_disk.set_data(c_pct, f"{c_pct:.0f}%", "% Disk Used", ", ".join(free_list[:6]))

        # PC Card
        kind = self.hw_data.get("pc_type", {}).get("Loại máy", "Máy Tính Để Bàn")
        self.g_pc.set_data(100, "PC", "", "Máy Tính Để Bàn" if kind == "Desktop" else "Máy Tính Xách Tay",
                           title=f"PC: {socket.gethostname()}")

    # ==========================================
    # QUÉT PHẦN CỨNG & XUẤT FILE
    # ==========================================
    def start_hardware_scan(self):
        self.scan_badge.setText("⏳ Đang quét...")
        self.status_lbl.setText("● Đang quét cấu hình phần cứng...")
        self.scanner = HardwareScanThread()
        self.scanner.finished_scan.connect(self.on_scan_done)
        self.scanner.start()

    def on_scan_done(self, data):
        self.hw_data = data
        self._render_hw_cards()
        self.scan_badge.setText("✓ Hoàn tất • 10 mục")
        self.status_lbl.setText("● Sẵn sàng...")
        self.update_realtime_stats()

    def _render_hw_cards(self):
        while self.cards_grid.count():
            item = self.cards_grid.takeAt(0)
            if item.widget():
                item.widget().deleteLater()

        cards = [
            ("🖥️ LOẠI MÁY TÍNH", "#3B82F6", self.hw_data.get("pc_type", {})),
            ("🔑 SERVICE TAG / SERIAL NUMBER", "#8B5CF6", self.hw_data.get("serial", {})),
            ("🧩 BO MẠCH CHỦ (MAINBOARD)", "#0EA5E9", self.hw_data.get("mainboard", {})),
            ("⚙️ BIOS / UEFI", "#EC4899", self.hw_data.get("bios", {})),
            ("🪟 HỆ ĐIỀU HÀNH", "#10B981", self.hw_data.get("os", {})),
            ("⚡ BỘ VI XỬ LÝ (CPU)", "#22C55E", self.hw_data.get("cpu", {})),
            ("💾 BỘ NHỚ RAM", "#6366F1", self.hw_data.get("ram", {})),
            ("🎮 CARD ĐỒ HỌA (GPU)", "#A855F7", self.hw_data.get("gpu", {})),
            ("💽 Ổ CỨNG LƯU TRỮ", "#F59E0B", self.hw_data.get("disks", {})),
            ("🌐 CARD MẠNG", "#06B6D4", self.hw_data.get("network", {})),
        ]
        for idx, (title, color, info) in enumerate(cards):
            card = self._create_info_card(title, color, info)
            self.cards_grid.addWidget(card, idx // 2, idx % 2)

    def copy_sysinfo(self):
        lines = [f"=== BÁO CÁO CẤU HÌNH MÁY TÍNH ({datetime.now().strftime('%d/%m/%Y %H:%M')}) ==="]
        for k, v in self.hw_data.items():
            if isinstance(v, dict) and v:
                lines.append(f"\n[{k.upper()}]")
                for sub_k, sub_v in v.items():
                    lines.append(f"  {sub_k}: {sub_v}")
        QApplication.clipboard().setText("\n".join(lines))
        QMessageBox.information(self, "Đã sao chép", "Đã sao chép toàn bộ cấu hình máy tính vào Clipboard!")

    def export_excel(self):
        path, _ = QFileDialog.getSaveFileName(self, "Xuất báo cáo Excel", "CauHinhMayTinh.xlsx", "Excel (*.xlsx)")
        if not path:
            return
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Cau Hinh May Tinh"
        ws.append(["Nhóm thông tin", "Thông số", "Giá trị"])

        hdr_fill = PatternFill("solid", fgColor="1E3A5F")
        hdr_font = XLFont(bold=True, color="FFFFFF")
        for cell in ws[1]:
            cell.fill = hdr_fill
            cell.font = hdr_font
            cell.alignment = Alignment(horizontal="center")

        for k, v in self.hw_data.items():
            if isinstance(v, dict):
                for sub_k, sub_v in v.items():
                    ws.append([k.upper(), sub_k, str(sub_v)])

        ws.column_dimensions["A"].width = 22
        ws.column_dimensions["B"].width = 28
        ws.column_dimensions["C"].width = 62
        wb.save(path)
        QMessageBox.information(self, "Thành công", f"Đã xuất báo cáo Excel:\n{path}")

    def export_pdf(self):
        path, _ = QFileDialog.getSaveFileName(self, "Xuất báo cáo PDF", "CauHinhMayTinh.pdf", "PDF (*.pdf)")
        if not path:
            return
        html = f"<h2>BÁO CÁO CẤU HÌNH MÁY TÍNH</h2><p>Thời gian: {datetime.now().strftime('%H:%M:%S %d/%m/%Y')}</p><hr>"
        for k, v in self.hw_data.items():
            if isinstance(v, dict) and v:
                html += f"<h3>{k.upper()}</h3><ul>"
                for sub_k, sub_v in v.items():
                    html += f"<li><b>{sub_k}:</b> {sub_v}</li>"
                html += "</ul>"
        doc = QTextDocument()
        doc.setHtml(html)
        printer = QPrinter(QPrinter.PrinterMode.HighResolution)
        printer.setOutputFormat(QPrinter.OutputFormat.PdfFormat)
        printer.setOutputFileName(path)
        printer.setPageSize(QPageSize(QPageSize.PageSizeId.A4))
        doc.print(printer)
        QMessageBox.information(self, "Thành công", f"Đã xuất báo cáo PDF:\n{path}")

    def open_vendor_drivers(self):
        mfg = self.hw_data.get("manufacturer", "").lower()
        url = "https://www.google.com/search?q=" + mfg + "+drivers+download"
        for key, link in VENDOR_DRIVER_URLS.items():
            if key in mfg:
                url = link
                break
        webbrowser.open(url)

    def check_missing_drivers(self):
        self.open_console_tool(
            "🔧 Kiểm Tra Driver Thiếu",
            "Quét tất cả thiết bị đang báo lỗi hoặc thiếu Driver trong Windows.",
            'powershell -Command "Get-PnpDevice | Where-Object {$_.Status -ne \'OK\'} | Format-Table Status, Class, FriendlyName -AutoSize"'
        )

    def start_disk_benchmark(self):
        drive = self.drive_combo.currentText() or tempfile.gettempdir()
        self.btn_start_bench.setEnabled(False)
        self.bench_thread = DiskBenchThread(drive, size_mb=128)
        self.bench_thread.progress.connect(lambda p, msg: (self.bench_progress.setValue(p), self.bench_status.setText(msg)))
        self.bench_thread.finished_bench.connect(self.on_bench_done)
        self.bench_thread.start()

    def on_bench_done(self, read_s, write_s):
        self.btn_start_bench.setEnabled(True)
        self.bench_result.setText(f"Tốc độ ĐỌC: {read_s:.1f} MB/s   |   Tốc độ GHI: {write_s:.1f} MB/s")

    # ==========================================
    # XỬ LÝ CHỌN CHỨC NĂNG TRÊN MENU
    # ==========================================
    def on_menu_clicked(self, item, col):
        name = item.text(0)
        if item.childCount() > 0:
            item.setExpanded(not item.isExpanded())
            return

        if name == "Xem Cấu Hình Máy Tính":
            self.page_title.setText("🖥️  Xem Cấu Hình Máy Tính")
            self.pages.setCurrentWidget(self.page_sysinfo)
            return

        if name == "Đo Tốc Độ Ổ Đĩa":
            self.page_title.setText("⚡  Đo Tốc Độ Ổ Đĩa")
            self.pages.setCurrentWidget(self.page_bench)
            return

        if name == "Kiểm Tra Bàn Phím, Loa, Camera":
            self.page_title.setText("⌨️  Kiểm Tra Bàn Phím & Loa")
            self.pages.setCurrentWidget(self.page_hw_test)
            self.page_hw_test.setFocus()
            return

        if name == "Mở Trang Driver Chính Hãng":
            self.open_vendor_drivers()
            return

        if name == "Kiểm Tra Phiên Bản BTP Tool Pro":
            QMessageBox.information(self, "Phiên bản", "BTP Tool Pro v20.5.1111.26 — Bạn đang sử dụng phiên bản mới nhất!")
            return

        commands = {
            "Tra Cứu CPU & Bo Mạch Chủ": (
                "Hiển thị thông số chi tiết CPU và Bo mạch chủ từ WMI.",
                'powershell -Command "Get-CimInstance Win32_Processor | Format-List Name,NumberOfCores,MaxClockSpeed; Get-CimInstance Win32_BaseBoard | Format-List Manufacturer,Product,SerialNumber"'
            ),
            "Kiểm Tra Key Windows & Office": (
                "Tra cứu khóa bản quyền OEM (BIOS) và trạng thái kích hoạt Windows.",
                'powershell -Command "(Get-WmiObject -query \'select * from SoftwareLicensingService\').OA3xOriginalProductKey" && cscript //nologo C:\\Windows\\System32\\slmgr.vbs /xpr'
            ),
            "Chẩn Đoán Lỗi Hệ Thống": (
                "Kiểm tra sức khỏe ổ cứng, nhật ký lỗi hệ thống gần nhất.",
                'powershell -Command "Get-PhysicalDisk | Format-Table FriendlyName,MediaType,HealthStatus,Size -AutoSize; Get-EventLog -LogName System -EntryType Error -Newest 10 | Format-Table TimeGenerated,Source,Message -Wrap"'
            ),
            "Kiểm Tra Laptop Đã Sửa": (
                "Tạo báo cáo pin (Battery Report) và kiểm tra thời gian hoạt động hệ thống.",
                'powercfg /batteryreport /output "%TEMP%\\battery_report.html" && start "" "%TEMP%\\battery_report.html"'
            ),
            "Sửa Lỗi Hệ Thống (SFC / DISM)": (
                "Quét và tự động sửa chữa tập tin hệ thống Windows bị hỏng (Cần quyền Admin).",
                "DISM /Online /Cleanup-Image /RestoreHealth && sfc /scannow"
            ),
            "Sửa Lỗi Windows Update": (
                "Khởi động lại các dịch vụ Windows Update để khắc phục lỗi kẹt cập nhật.",
                "net stop wuauserv & net stop bits & net start bits & net start wuauserv"
            ),
            "Khởi Động Lại Windows Explorer": (
                "Khởi động lại thanh Taskbar và giao diện Explorer khi bị treo.",
                "taskkill /f /im explorer.exe && start explorer.exe"
            ),
            "Kiểm Tra Driver Thiếu": (
                "Liệt kê các thiết bị đang bị lỗi hoặc thiếu Driver.",
                'powershell -Command "Get-PnpDevice | Where-Object {$_.Status -ne \'OK\'} | Format-Table Status, Class, FriendlyName -AutoSize"'
            ),
            "Mở Device Manager": ("Mở trình quản lý thiết bị Windows.", "devmgmt.msc"),
            "Khởi Động Lại Dịch Vụ Máy In (Spooler)": (
                "Khởi động lại Print Spooler khi máy in bị treo lệnh.",
                "net stop spooler && net start spooler"
            ),
            "Xóa Hàng Đợi In Bị Kẹt": (
                "Dừng Spooler, xóa toàn bộ file lệnh in cũ và khởi động lại.",
                'net stop spooler && del /Q /F /S "%systemroot%\\System32\\Spool\\Printers\\*.*" && net start spooler'
            ),
            "Mở Quản Lý Máy In": ("Mở giao diện Devices and Printers.", "control printers"),
            "Xuất Danh Sách Driver Hiện Tại": ("Liệt kê tất cả driver đang cài trên máy.", "driverquery /fo table"),
            "Bật Chế Độ High Performance": ("Kích hoạt gói năng lượng Hiệu suất cao.", "powercfg /setactive 8c5e7fda-e8bf-4a96-9a85-a6e23a8c635c"),
            "Bật Chế Độ Ultimate Performance": ("Thêm và kích hoạt gói Ultimate Performance.", "powercfg -duplicatescheme e9a42b02-d5df-448d-aa00-03f14749eb61"),
            "Tắt Hibernate Giải Phóng Ổ C": ("Tắt chế độ ngủ đông để giải phóng file hiberfil.sys.", "powercfg -h off"),
            "Dọn Rác Hệ Thống (%TEMP%)": ("Xóa các file tạm trong thư mục %TEMP%.", 'del /q /f /s "%TEMP%\\*"'),
            "Dọn Thùng Rác (Recycle Bin)": ("Làm trống thùng rác Windows.", 'powershell -Command "Clear-RecycleBin -Force -ErrorAction SilentlyContinue"'),
            "Mở Disk Cleanup": ("Mở công cụ dọn đĩa chuẩn của Windows.", "cleanmgr"),
            "Xem Địa Chỉ IP & DNS": ("Hiển thị cấu hình mạng chi tiết.", "ipconfig /all"),
            "Làm Mới Mạng (Flush DNS / Reset)": ("Xóa bộ nhớ đệm DNS và làm mới kết nối.", "ipconfig /flushdns && netsh winsock reset"),
            "Kiểm Tra Ping & Tốc Độ Mạng": ("Kiểm tra độ trễ mạng tới Google DNS (8.8.8.8).", "ping 8.8.8.8 -n 6"),
            "Cài Google Chrome (Winget)": ("Cài đặt nhanh Google Chrome qua Winget.", "winget install -e --id Google.Chrome"),
            "Cài 7-Zip (Winget)": ("Cài đặt nhanh 7-Zip qua Winget.", "winget install -e --id 7zip.7zip"),
            "Cài VLC Media Player (Winget)": ("Cài đặt nhanh VLC Media Player.", "winget install -e --id VideoLAN.VLC"),
            "Cập Nhật Tất Cả Phần Mềm (Winget)": ("Nâng cấp toàn bộ phần mềm đã cài qua Winget.", "winget upgrade --all"),
            "Kiểm Tra Trạng Thái Windows Defender": ("Xem trạng thái bảo vệ thời gian thực.", 'powershell -Command "Get-MpComputerStatus | Format-List AntivirusEnabled,RealTimeProtectionEnabled,AntivirusSignatureLastUpdated"'),
            "Quét Nhanh Virus (Quick Scan)": ("Chạy quét nhanh Windows Defender.", 'powershell -Command "Start-MpScan -ScanType QuickScan"'),
            "Mở Task Manager": ("Mở Task Manager.", "taskmgr"),
            "Mở Control Panel": ("Mở Control Panel.", "control"),
            "Mở Registry Editor": ("Mở Registry Editor.", "regedit"),
            "Mở Quản Lý Phân Vùng (DiskMgmt)": ("Mở Disk Management.", "diskmgmt.msc"),
            "Mở Quản Lý Dịch Vụ (Services)": ("Mở Services.", "services.msc"),
            "Mở Cấu Hình Hệ Thống (msconfig)": ("Mở System Configuration.", "msconfig"),
            "Mở Resource Monitor": ("Mở Resource Monitor.", "resmon"),
            "Mở Windows Security": ("Mở trung tâm bảo mật Windows.", "start windowsdefender:"),
            "Kiểm Tra Cổng Mạng Đang Mở (Netstat)": ("Liệt kê các kết nối và cổng đang lắng nghe.", "netstat -ano"),
        }

        if name in commands:
            desc, cmd = commands[name]
            self.open_console_tool(name, desc, cmd)
        else:
            self.open_console_tool(name, f"Công cụ: {name}", f'echo "Chức năng [{name}] sẵn sàng để tùy biến thêm lệnh."')

    def open_console_tool(self, title, desc, cmd):
        self.page_title.setText(title)
        self.tool_desc.setText(desc)
        self.console_out.clear()
        self.pages.setCurrentWidget(self.page_console)
        try:
            self.btn_run_tool.clicked.disconnect()
        except TypeError:
            pass
        self.btn_run_tool.clicked.connect(lambda: self.run_command(cmd))

    def run_command(self, cmd):
        self.console_out.clear()
        self.console_out.append(f"> {cmd}\n")
        self.btn_run_tool.setEnabled(False)
        self.status_lbl.setText("● Đang thực thi lệnh...")
        self.runner = CommandRunnerThread(cmd)
        self.runner.output_line.connect(self.console_out.append)
        self.runner.finished_cmd.connect(lambda code: (
            self.console_out.append(f"\n✓ Hoàn tất (Exit code: {code})."),
            self.btn_run_tool.setEnabled(True),
            self.status_lbl.setText("● Sẵn sàng...")
        ))
        self.runner.start()

    # ==========================================
    # TÌM KIẾM, ĐỔI THEME & NGÔN NGỮ
    # ==========================================
    def filter_menu(self, text):
        q = text.lower().strip()
        for i in range(self.menu_tree.topLevelItemCount()):
            parent = self.menu_tree.topLevelItem(i)
            any_visible = False
            for j in range(parent.childCount()):
                child = parent.child(j)
                match = q in child.text(0).lower()
                child.setHidden(not match)
                if match:
                    any_visible = True
            parent.setHidden(not any_visible and q not in parent.text(0).lower())
            if q:
                parent.setExpanded(True)

    def apply_theme(self, theme_name):
        self.current_theme = theme_name
        t = THEMES[theme_name]
        is_dark = theme_name == "Đêm Xanh"

        self.setStyleSheet(f"""
            QMainWindow, QWidget {{ background-color: {t['bg']}; color: {t['text']}; font-family: 'Segoe UI'; }}
            QFrame#Sidebar {{ background-color: {t['sidebar']}; border-right: 1px solid {t['border']}; }}
            QTreeWidget {{ background: transparent; border: none; color: {t['text']}; outline: none; }}
            QTreeWidget::item {{ padding: 4px 6px; }}
            QTreeWidget::item:selected {{ background: {t['accent_soft']}; color: {t['accent']}; border-radius: 6px; font-weight: bold; }}
            QLineEdit {{ background: {t['card']}; color: {t['text']}; border: 1px solid {t['border']}; border-radius: 8px; padding: 6px 10px; }}
            QPushButton {{ border: 1px solid {t['border']}; border-radius: 6px; padding: 4px 6px; background: {t['card']}; color: {t['text']}; }}
        """)

        for name, btn in self.theme_buttons.items():
            if name == theme_name:
                btn.setStyleSheet(
                    f"background:{t['accent_soft']}; color:{t['accent']}; "
                    f"border:1px solid {t['accent']}; border-radius:6px; font-weight:bold; padding:4px 4px;"
                )
            else:
                btn.setStyleSheet(
                    f"background:transparent; color:{t['muted']}; border:none; padding:4px 4px;"
                )

        for g in self.gauges:
            g.set_dark_mode(is_dark)

        if self.hw_data:
            self._render_hw_cards()

    def set_language(self, lang):
        self.current_lang = lang
        if lang == "EN":
            self.search_input.setPlaceholderText("🔍 Quick search tools...")
            self.page_title.setText("🖥️  System Hardware Information")
        else:
            self.search_input.setPlaceholderText("🔍 Tìm nhanh chức năng...")
            self.page_title.setText("🖥️  Xem Cấu Hình Máy Tính")


if __name__ == "__main__":
    app = QApplication(sys.argv)
    window = BTPToolPro()
    window.show()
    sys.exit(app.exec())
