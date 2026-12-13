import ctypes
from ctypes import wintypes
from datetime import datetime
import io
import json
import os
from pathlib import Path
import subprocess
import sys
import tempfile
import threading
import tkinter as tk
from tkinter import filedialog, messagebox

import customtkinter as ctk
from PIL import Image, ImageDraw, ImageFont, ImageOps, ImageWin

try:
    import pymupdf as fitz
except ImportError:
    import fitz

import pythoncom
import pywintypes
import win32com.client
import win32con
import win32gui
import win32print
import win32ui


APP_TITLE = "HP DeskJet 2320 — Локальный Центр"
CONFIG_PATH = Path.home() / ".hp2320_center_config.json"

# --- Win32 константы (явно заданы, чтобы не зависеть от версии pywin32) ---
DM_ORIENTATION = 0x00000001
DM_PAPERSIZE = 0x00000002
DM_COPIES = 0x00000100
DM_PRINTQUALITY = 0x00000400
DM_COLOR = 0x00000800
DM_FORMNAME = 0x00010000

DMORIENT_PORTRAIT = 1
DMORIENT_LANDSCAPE = 2
DMCOLOR_MONOCHROME = 1
DMCOLOR_COLOR = 2

DMRES_DRAFT = -1
DMRES_LOW = -2
DMRES_MEDIUM = -3
DMRES_HIGH = -4

DMPAPER_LETTER = 1
DMPAPER_A4 = 9
DMPAPER_A5 = 11

DM_OUT_BUFFER = 2
DM_IN_PROMPT = 4
DM_IN_BUFFER = 8

DC_PAPERS = 2
DC_PAPERNAMES = 16
DC_COPIES = 18

HORZRES = 8
VERTRES = 10
LOGPIXELSX = 88
LOGPIXELSY = 90
PHYSICALWIDTH = 110
PHYSICALHEIGHT = 111
PHYSICALOFFSETX = 112
PHYSICALOFFSETY = 113

PRINTER_STATUS_MAP = [
    (0x00000002, "Ошибка принтера"),
    (0x00000008, "Замятие бумаги"),
    (0x00000010, "Нет бумаги"),
    (0x00000040, "Проблема с бумагой"),
    (0x00400000, "Открыта крышка"),
    (0x00000080, "Не в сети (Offline)"),
    (0x00000001, "На паузе"),
    (0x00040000, "Закончились чернила"),
    (0x00020000, "Мало чернил"),
    (0x00100000, "Требуется внимание"),
    (0x00000400, "Идёт печать"),
    (0x00000200, "Занят"),
    (0x00004000, "Обработка задания"),
]
PRINTER_ATTRIBUTE_WORK_OFFLINE = 0x00000400

WIA_DEVICE_TYPE_SCANNER = 1
WIA_FORMAT_BMP = "{B96B3CAB-0728-11D3-9D7B-0000F81EF32E}"


# ============================================================================
# ВСПОМОГАТЕЛЬНЫЕ ФУНКЦИИ
# ============================================================================

def flatten_to_rgb(img: Image.Image) -> Image.Image:
    """Преобразует любое изображение в RGB на белом фоне (без чёрной прозрачности)."""
    img = ImageOps.exif_transpose(img)
    if img.mode == "RGB":
        return img
    if img.mode in ("RGBA", "LA") or (img.mode == "P" and "transparency" in img.info):
        rgba = img.convert("RGBA")
        bg = Image.new("RGB", rgba.size, (255, 255, 255))
        bg.paste(rgba, mask=rgba.split()[3])
        return bg
    return img.convert("RGB")


def parse_page_range(text: str, total_pages: int) -> list[int]:
    """Разбирает строку вида '1-3, 5' в 0-индексный список страниц."""
    raw = (text or "").strip().lower()
    if not raw or raw in ("все", "all", "*"):
        return list(range(total_pages))

    pages: list[int] = []
    for part in raw.replace(";", ",").split(","):
        part = part.strip()
        if not part:
            continue
        if "-" in part:
            bounds = part.split("-")
            if len(bounds) != 2:
                raise ValueError(f"Некорректный диапазон: '{part}'")
            start = int(bounds[0].strip())
            end = int(bounds[1].strip())
            if start < 1 or end > total_pages or start > end:
                raise ValueError(f"Страницы '{part}' вне диапазона 1..{total_pages}")
            pages.extend(range(start - 1, end))
        else:
            p = int(part)
            if p < 1 or p > total_pages:
                raise ValueError(f"Страница {p} вне диапазона 1..{total_pages}")
            pages.append(p - 1)

    if not pages:
        raise ValueError("Не выбрано ни одной страницы.")
    return pages


def find_hp_toolbox_executable() -> str | None:
    """Ищет локальную утилиту HP Toolbox / Printer Assistant, если она есть на ПК."""
    candidates = [
        Path(os.environ.get("ProgramFiles", r"C:\Program Files")) / "HP",
        Path(os.environ.get("ProgramFiles(x86)", r"C:\Program Files (x86)")) / "HP",
    ]
    keywords = ("2300", "2320", "toolbox", "assistant")
    for base in candidates:
        if not base.exists():
            continue
        for root, _dirs, files in os.walk(base):
            if "smart" in root.lower():
                continue
            for fname in files:
                low = fname.lower()
                if low.endswith(".exe") and any(k in low or k in root.lower() for k in keywords):
                    if "uninstall" not in low and "setup" not in low and "update" not in low:
                        return str(Path(root) / fname)
    return None


def generate_purge_sheet() -> Image.Image:
    """Создаёт лист проверки дюз и бережной прочистки каналов (Black + CMY) A4 300 DPI."""
    w, h = 2480, 3508
    img = Image.new("RGB", (w, h), (255, 255, 255))
    draw = ImageDraw.Draw(img)

    try:
        font_title = ImageFont.truetype("segoeui.ttf", 52)
        font_sub = ImageFont.truetype("segoeui.ttf", 32)
        font_small = ImageFont.truetype("segoeui.ttf", 24)
    except Exception:
        font_title = ImageFont.load_default()
        font_sub = font_title
        font_small = font_title

    now_str = datetime.now().strftime("%d.%m.%Y %H:%M")
    draw.text((140, 120), "HP DeskJet 2320 — Тест дюз и мягкая прочистка", fill=(20, 20, 20), font=font_title)
    draw.text((140, 195), f"Сформировано локально: {now_str} | Проверьте сплошность линий и отсутствие белых полос", fill=(80, 80, 80), font=font_sub)
    draw.line([(140, 255), (w - 140, 255)], fill=(180, 180, 180), width=3)

    # 1. Сетки проверки сопел (ступенчатые лесенки как в заводских тестах)
    channels = [
        ("Чёрный (Black / PGBK)", (0, 0, 0), 320),
        ("Голубой (Cyan)", (0, 174, 239), 670),
        ("Пурпурный (Magenta)", (236, 0, 140), 1020),
        ("Жёлтый (Yellow)", (255, 220, 0), 1370),
    ]

    for label, color, top_y in channels:
        draw.text((140, top_y), label, fill=(30, 30, 30), font=font_sub)
        # Плотная полоса для прокачки дюз
        draw.rectangle([140, top_y + 50, 940, top_y + 230], fill=color, outline=(200, 200, 200))
        # Градиент плотности 75%, 50%, 25%
        for i, ratio in enumerate((0.75, 0.5, 0.25)):
            c_mix = tuple(int(c * ratio + 255 * (1 - ratio)) for c in color)
            x0 = 980 + i * 240
            draw.rectangle([x0, top_y + 50, x0 + 210, top_y + 230], fill=c_mix)
        # Мелкая сетка дюз
        grid_x0 = 1720
        for row in range(6):
            for col in range(18):
                lx = grid_x0 + col * 34
                ly = top_y + 55 + row * 28
                draw.line([(lx, ly), (lx + 24, ly)], fill=color, width=3)
                if col < 17:
                    draw.line([(lx + 24, ly), (lx + 34, ly + 8)], fill=color, width=2)

    # 2. Составные цвета (RGB) + Текст разного кегля
    draw.text((140, 1760), "Проверка смешения цветов (RGB) и чёткости текста:", fill=(30, 30, 30), font=font_sub)
    rgb_bars = [
        ("Красный (M+Y)", (230, 30, 30)),
        ("Зелёный (C+Y)", (20, 170, 60)),
        ("Синий (C+M)", (30, 60, 220)),
        ("Серый 50%", (128, 128, 128)),
    ]
    for idx, (name, col) in enumerate(rgb_bars):
        x0 = 140 + idx * 560
        draw.rectangle([x0, 1830, x0 + 510, 2040], fill=col)
        draw.text((x0, 2060), name, fill=(40, 40, 40), font=font_small)

    # Тест мелкого текста
    y_txt = 2180
    sample = "Быстрая локальная печать HP DeskJet 2320 — 0123456789 — АаБбВвГгДд ABCabc"
    for pt in (18, 24, 32, 42, 54):
        try:
            f = ImageFont.truetype("segoeui.ttf", pt)
        except Exception:
            f = font_small
        draw.text((140, y_txt), f"[{pt}px] {sample}", fill=(0, 0, 0), font=f)
        y_txt += pt + 28

    # Границы области печати
    draw.rectangle([100, 80, w - 100, h - 80], outline=(160, 160, 160), width=2)
    return img


# ============================================================================
# ПРЯМОЙ ОПРОС USBPRINT (IEEE 1284 ID И СТАТУС ПОРТА БЕЗ ДОП. ДРАЙВЕРОВ)
# ============================================================================

class GUID(ctypes.Structure):
    _fields_ = [
        ("Data1", wintypes.DWORD),
        ("Data2", wintypes.WORD),
        ("Data3", wintypes.WORD),
        ("Data4", ctypes.c_ubyte * 8),
    ]


class SP_DEVICE_INTERFACE_DATA(ctypes.Structure):
    _fields_ = [
        ("cbSize", wintypes.DWORD),
        ("InterfaceClassGuid", GUID),
        ("Flags", wintypes.DWORD),
        ("Reserved", ctypes.c_size_t),
    ]


class USBPrinterProbe:
    GUID_DEVINTERFACE_USBPRINT = GUID(
        0x28D78FAD, 0x5A12, 0x11D1,
        (ctypes.c_ubyte * 8)(0xAE, 0x5B, 0x00, 0x00, 0xF8, 0x03, 0xA8, 0xC2),
    )
    DIGCF_PRESENT = 0x00000002
    DIGCF_DEVICEINTERFACE = 0x00000010
    IOCTL_USBPRINT_GET_LPT_STATUS = 0x00220030
    IOCTL_USBPRINT_GET_1284_ID = 0x00220034

    @classmethod
    def query_usb_printers(cls) -> list[dict]:
        results = []
        try:
            setupapi = ctypes.WinDLL("setupapi", use_last_error=True)
            kernel32 = ctypes.WinDLL("kernel32", use_last_error=True)

            setupapi.SetupDiGetClassDevsW.argtypes = [
                ctypes.POINTER(GUID), wintypes.LPCWSTR, wintypes.HWND, wintypes.DWORD
            ]
            setupapi.SetupDiGetClassDevsW.restype = ctypes.c_void_p

            setupapi.SetupDiEnumDeviceInterfaces.argtypes = [
                ctypes.c_void_p, ctypes.c_void_p, ctypes.POINTER(GUID),
                wintypes.DWORD, ctypes.POINTER(SP_DEVICE_INTERFACE_DATA)
            ]
            setupapi.SetupDiEnumDeviceInterfaces.restype = wintypes.BOOL

            setupapi.SetupDiGetDeviceInterfaceDetailW.argtypes = [
                ctypes.c_void_p, ctypes.POINTER(SP_DEVICE_INTERFACE_DATA),
                ctypes.c_void_p, wintypes.DWORD,
                ctypes.POINTER(wintypes.DWORD), ctypes.c_void_p
            ]
            setupapi.SetupDiGetDeviceInterfaceDetailW.restype = wintypes.BOOL

            setupapi.SetupDiDestroyDeviceInfoList.argtypes = [ctypes.c_void_p]
            setupapi.SetupDiDestroyDeviceInfoList.restype = wintypes.BOOL

            kernel32.CreateFileW.argtypes = [
                wintypes.LPCWSTR, wintypes.DWORD, wintypes.DWORD,
                ctypes.c_void_p, wintypes.DWORD, wintypes.DWORD, ctypes.c_void_p
            ]
            kernel32.CreateFileW.restype = ctypes.c_void_p

            kernel32.DeviceIoControl.argtypes = [
                ctypes.c_void_p, wintypes.DWORD, ctypes.c_void_p, wintypes.DWORD,
                ctypes.c_void_p, wintypes.DWORD, ctypes.POINTER(wintypes.DWORD), ctypes.c_void_p
            ]
            kernel32.DeviceIoControl.restype = wintypes.BOOL

            kernel32.CloseHandle.argtypes = [ctypes.c_void_p]
            kernel32.CloseHandle.restype = wintypes.BOOL

            invalid_handle = ctypes.c_void_p(-1).value
            guid = cls.GUID_DEVINTERFACE_USBPRINT
            hdev = setupapi.SetupDiGetClassDevsW(
                ctypes.byref(guid), None, None, cls.DIGCF_PRESENT | cls.DIGCF_DEVICEINTERFACE
            )
            if not hdev or hdev == invalid_handle:
                return results

            try:
                idx = 0
                while True:
                    iface = SP_DEVICE_INTERFACE_DATA()
                    iface.cbSize = ctypes.sizeof(SP_DEVICE_INTERFACE_DATA)
                    if not setupapi.SetupDiEnumDeviceInterfaces(
                        hdev, None, ctypes.byref(guid), idx, ctypes.byref(iface)
                    ):
                        break
                    idx += 1

                    need = wintypes.DWORD(0)
                    setupapi.SetupDiGetDeviceInterfaceDetailW(
                        hdev, ctypes.byref(iface), None, 0, ctypes.byref(need), None
                    )
                    if need.value <= 4:
                        continue

                    buf = ctypes.create_string_buffer(need.value)
                    cb_size = 8 if ctypes.sizeof(ctypes.c_void_p) == 8 else 6
                    ctypes.cast(buf, ctypes.POINTER(wintypes.DWORD))[0] = cb_size

                    if not setupapi.SetupDiGetDeviceInterfaceDetailW(
                        hdev, ctypes.byref(iface), buf, need.value, None, None
                    ):
                        continue

                    dev_path = ctypes.wstring_at(ctypes.addressof(buf) + 4)
                    info = {"path": dev_path, "fields": {}, "raw_id": "", "lpt_status": None}

                    handle = kernel32.CreateFileW(
                        dev_path, 0x80000000 | 0x40000000, 1 | 2, None, 3, 0, None
                    )
                    if not handle or handle == invalid_handle:
                        handle = kernel32.CreateFileW(dev_path, 0x80000000, 1 | 2, None, 3, 0, None)

                    if handle and handle != invalid_handle:
                        try:
                            id_buf = ctypes.create_string_buffer(1024)
                            ret = wintypes.DWORD(0)
                            if kernel32.DeviceIoControl(
                                handle, cls.IOCTL_USBPRINT_GET_1284_ID, None, 0,
                                id_buf, 1024, ctypes.byref(ret), None
                            ) and ret.value > 0:
                                raw = id_buf.raw[:ret.value]
                                if len(raw) >= 2 and int.from_bytes(raw[:2], "big") in (len(raw) - 2, len(raw)):
                                    raw = raw[2:]
                                raw_str = raw.split(b"\x00", 1)[0].decode("ascii", errors="ignore").strip()
                                info["raw_id"] = raw_str
                                for pair in raw_str.split(";"):
                                    if ":" in pair:
                                        k, v = pair.split(":", 1)
                                        info["fields"][k.strip().upper()] = v.strip()

                            st_buf = (ctypes.c_ubyte * 4)()
                            ret_st = wintypes.DWORD(0)
                            if kernel32.DeviceIoControl(
                                handle, cls.IOCTL_USBPRINT_GET_LPT_STATUS, None, 0,
                                st_buf, 4, ctypes.byref(ret_st), None
                            ) and ret_st.value >= 1:
                                b = st_buf[0]
                                info["lpt_status"] = {
                                    "byte": b,
                                    "paper_empty": bool(b & 0x20),
                                    "online": bool(b & 0x10),
                                    "no_error": bool(b & 0x08),
                                }
                        finally:
                            kernel32.CloseHandle(handle)

                    results.append(info)
            finally:
                setupapi.SetupDiDestroyDeviceInfoList(hdev)
        except Exception:
            pass
        return results


# ============================================================================
# МОДУЛЬ ПЕЧАТИ WINDOWS (GDI + SPOOLER + PYMUPDF)
# ============================================================================

class PrintEngine:
    @staticmethod
    def list_printers() -> list[str]:
        try:
            flags = win32print.PRINTER_ENUM_LOCAL | win32print.PRINTER_ENUM_CONNECTIONS
            printers = win32print.EnumPrinters(flags)
            return [p[2] for p in printers]
        except Exception:
            return []

    @staticmethod
    def pick_best_printer(printers: list[str]) -> str:
        for p in printers:
            low = p.lower()
            if "2320" in low or "2300" in low:
                return p
        for p in printers:
            if "deskjet" in p.lower() or "hp" in p.lower():
                return p
        try:
            default_p = win32print.GetDefaultPrinter()
            if default_p in printers:
                return default_p
        except Exception:
            pass
        return printers[0] if printers else ""

    @staticmethod
    def get_printer_status(printer_name: str) -> dict:
        info = {
            "ok": False,
            "status_text": "Принтер не найден",
            "port": "-",
            "driver": "-",
            "jobs": [],
            "offline": True,
        }
        if not printer_name:
            return info
        try:
            hprinter = win32print.OpenPrinter(printer_name)
            try:
                p2 = win32print.GetPrinter(hprinter, 2)
                jobs = win32print.EnumJobs(hprinter, 0, 50, 1)
                status_val = p2.get("Status", 0)
                attrs = p2.get("Attributes", 0)
                offline = bool(attrs & PRINTER_ATTRIBUTE_WORK_OFFLINE) or bool(status_val & 0x00000080)

                labels = []
                for mask, text in PRINTER_STATUS_MAP:
                    if status_val & mask:
                        labels.append(text)
                if offline and "Не в сети (Offline)" not in labels:
                    labels.append("Отключён / Не в сети (USB или питание)")

                info["ok"] = True
                info["status_text"] = ", ".join(labels) if labels else "Готов к работе"
                info["port"] = p2.get("pPortName", "-")
                info["driver"] = p2.get("pDriverName", "-")
                info["offline"] = offline
                info["jobs"] = [
                    {
                        "id": j.get("JobId"),
                        "doc": j.get("pDocument", "Документ"),
                        "status": j.get("pStatus") or "В очереди",
                        "pages": j.get("TotalPages", 0),
                    }
                    for j in jobs
                ]
            finally:
                win32print.ClosePrinter(hprinter)
        except Exception as exc:
            info["status_text"] = f"Ошибка опроса: {exc}"
        return info

    @staticmethod
    def purge_queue(printer_name: str):
        hprinter = win32print.OpenPrinter(printer_name, {"DesiredAccess": win32print.PRINTER_ALL_ACCESS})
        try:
            win32print.SetPrinter(hprinter, 0, None, win32print.PRINTER_CONTROL_PURGE)
        finally:
            win32print.ClosePrinter(hprinter)

    @staticmethod
    def open_driver_preferences(hwnd: int, printer_name: str, base_devmode=None):
        hprinter = win32print.OpenPrinter(printer_name)
        try:
            dm = base_devmode or win32print.GetPrinter(hprinter, 2).get("pDevMode")
            if dm is None:
                return None
            res = win32print.DocumentProperties(
                hwnd, hprinter, printer_name, dm, dm,
                DM_IN_BUFFER | DM_OUT_BUFFER | DM_IN_PROMPT
            )
            if res == 1:  # IDOK
                return dm
            return None
        finally:
            win32print.ClosePrinter(hprinter)

    @staticmethod
    def _find_paper(printer_name: str, port: str, paper_label: str) -> tuple[int | None, str | None]:
        label_low = paper_label.lower()
        try:
            paper_ids = win32print.DeviceCapabilities(printer_name, port, DC_PAPERS)
            paper_names = win32print.DeviceCapabilities(printer_name, port, DC_PAPERNAMES)
            if paper_ids and paper_names:
                for pid, pname in zip(paper_ids, paper_names):
                    n = pname.strip("\x00 ").lower()
                    if "a4" in label_low and (n == "a4" or n.startswith("a4 ")):
                        return pid, pname.strip("\x00 ")
                    if "a5" in label_low and (n == "a5" or n.startswith("a5 ")):
                        return pid, pname.strip("\x00 ")
                    if "letter" in label_low and "letter" in n and "small" not in n:
                        return pid, pname.strip("\x00 ")
                    if "10x15" in label_low and ("4x6" in n or "10x15" in n or "10 x 15" in n):
                        return pid, pname.strip("\x00 ")
        except Exception:
            pass

        if "a4" in label_low:
            return DMPAPER_A4, "A4"
        if "a5" in label_low:
            return DMPAPER_A5, "A5"
        if "letter" in label_low:
            return DMPAPER_LETTER, "Letter"
        return None, None

    @classmethod
    def print_images(
        cls,
        printer_name: str,
        image_supplier,
        total_pages: int,
        doc_name: str,
        paper_label: str = "A4",
        orientation_mode: str = "Авто",
        color_mode: str = "Цветная",
        quality_mode: str = "Обычное",
        fit_mode: str = "Вписать целиком",
        copies: int = 1,
        margin_mm: float = 0.0,
        custom_devmode=None,
        progress_cb=None,
    ):
        if not printer_name:
            raise RuntimeError("Не выбран принтер для печати.")

        copies = max(1, int(copies))
        hprinter = win32print.OpenPrinter(printer_name)
        port = ""
        devmode = None
        max_driver_copies = 1
        try:
            p2 = win32print.GetPrinter(hprinter, 2)
            port = p2.get("pPortName", "")
            devmode = custom_devmode if custom_devmode is not None else p2.get("pDevMode")

            try:
                max_driver_copies = win32print.DeviceCapabilities(printer_name, port, DC_COPIES) or 1
            except Exception:
                max_driver_copies = 1

            if devmode is not None:
                pid, pname = cls._find_paper(printer_name, port, paper_label)
                if pid is not None:
                    devmode.PaperSize = pid
                    devmode.Fields |= DM_PAPERSIZE
                if pname:
                    devmode.FormName = pname[:31]
                    devmode.Fields |= DM_FORMNAME

                if orientation_mode == "Книжная":
                    devmode.Orientation = DMORIENT_PORTRAIT
                    devmode.Fields |= DM_ORIENTATION
                elif orientation_mode == "Альбомная":
                    devmode.Orientation = DMORIENT_LANDSCAPE
                    devmode.Fields |= DM_ORIENTATION
                else:
                    devmode.Orientation = DMORIENT_PORTRAIT
                    devmode.Fields |= DM_ORIENTATION

                if color_mode == "Чёрно-белая":
                    devmode.Color = DMCOLOR_MONOCHROME
                else:
                    devmode.Color = DMCOLOR_COLOR
                devmode.Fields |= DM_COLOR

                q_map = {
                    "Черновик": DMRES_DRAFT,
                    "Обычное": DMRES_MEDIUM,
                    "Высокое (Фото)": DMRES_HIGH,
                }
                if quality_mode in q_map:
                    devmode.PrintQuality = q_map[quality_mode]
                    devmode.Fields |= DM_PRINTQUALITY

                use_driver_copies = copies if max_driver_copies >= copies else 1
                devmode.Copies = use_driver_copies
                devmode.Fields |= DM_COPIES

                win32print.DocumentProperties(
                    0, hprinter, printer_name, devmode, devmode, DM_IN_BUFFER | DM_OUT_BUFFER
                )
        finally:
            win32print.ClosePrinter(hprinter)

        python_copy_loops = 1 if (devmode is not None and max_driver_copies >= copies) else copies

        if devmode is not None:
            hdc_handle = win32gui.CreateDC("WINSPOOL", printer_name, devmode)
            dc = win32ui.CreateDCFromHandle(hdc_handle)
        else:
            dc = win32ui.CreateDC()
            dc.CreatePrinterDC(printer_name)

        doc_started = False
        try:
            printable_w = dc.GetDeviceCaps(HORZRES)
            printable_h = dc.GetDeviceCaps(VERTRES)
            dpi_x = dc.GetDeviceCaps(LOGPIXELSX) or 300
            dpi_y = dc.GetDeviceCaps(LOGPIXELSY) or 300

            extra_x = int((margin_mm / 25.4) * dpi_x)
            extra_y = int((margin_mm / 25.4) * dpi_y)
            area_x0 = min(extra_x, printable_w // 4)
            area_y0 = min(extra_y, printable_h // 4)
            area_w = max(10, printable_w - 2 * area_x0)
            area_h = max(10, printable_h - 2 * area_y0)

            dc.StartDoc(doc_name)
            doc_started = True

            total_steps = total_pages * python_copy_loops
            step = 0

            for _copy_idx in range(python_copy_loops):
                for page_idx in range(total_pages):
                    if progress_cb:
                        progress_cb(step, total_steps, f"Печать страницы {page_idx + 1} из {total_pages}...")

                    raw_img, src_dpi = image_supplier(page_idx)
                    img = flatten_to_rgb(raw_img)

                    if color_mode == "Чёрно-белая":
                        img = img.convert("L").convert("RGB")

                    # Автоповорот альбомных страниц при портретном листе
                    if orientation_mode == "Авто":
                        page_is_landscape = area_w > area_h
                        img_is_landscape = img.width > img.height
                        if page_is_landscape != img_is_landscape:
                            img = img.rotate(90, expand=True)

                    if fit_mode == "Заполнить лист":
                        rendered = ImageOps.fit(img, (area_w, area_h), method=Image.Resampling.LANCZOS)
                        x1, y1, x2, y2 = area_x0, area_y0, area_x0 + area_w, area_y0 + area_h
                    elif fit_mode == "Реальный размер (1:1)":
                        sx_dpi, sy_dpi = src_dpi if src_dpi else (300, 300)
                        target_w = max(1, int(img.width * dpi_x / sx_dpi))
                        target_h = max(1, int(img.height * dpi_y / sy_dpi))
                        if target_w > area_w or target_h > area_h:
                            scale = min(area_w / target_w, area_h / target_h)
                            target_w = max(1, int(target_w * scale))
                            target_h = max(1, int(target_h * scale))
                        rendered = img.resize((target_w, target_h), Image.Resampling.LANCZOS)
                        x1 = area_x0 + (area_w - target_w) // 2
                        y1 = area_y0 + (area_h - target_h) // 2
                        x2 = x1 + target_w
                        y2 = y1 + target_h
                    else:  # Вписать целиком
                        scale = min(area_w / img.width, area_h / img.height)
                        target_w = max(1, int(img.width * scale))
                        target_h = max(1, int(img.height * scale))
                        rendered = img.resize((target_w, target_h), Image.Resampling.LANCZOS)
                        x1 = area_x0 + (area_w - target_w) // 2
                        y1 = area_y0 + (area_h - target_h) // 2
                        x2 = x1 + target_w
                        y2 = y1 + target_h

                    dc.StartPage()
                    dib = ImageWin.Dib(rendered)
                    dib.draw(dc.GetHandleOutput(), (x1, y1, x2, y2))
                    dc.EndPage()

                    step += 1
                    if progress_cb:
                        progress_cb(step, total_steps, f"Отправлена страница {page_idx + 1} из {total_pages}")

            dc.EndDoc()
            doc_started = False
        except Exception:
            if doc_started:
                try:
                    dc.AbortDoc()
                except Exception:
                    pass
            raise
        finally:
            try:
                dc.DeleteDC()
            except Exception:
                pass


# ============================================================================
# МОДУЛЬ СКАНИРОВАНИЯ WINDOWS (WIA COM API)
# ============================================================================

class ScannerEngine:
    PAPER_SIZES_INCHES = {
        "A4 (210×297 мм)": (8.27, 11.69),
        "A5 (148×210 мм)": (5.83, 8.27),
        "Фото 10×15 см": (4.00, 6.00),
        "Максимум стекла": None,
    }

    @staticmethod
    def list_scanners() -> list[tuple[str, str]]:
        pythoncom.CoInitialize()
        scanners = []
        try:
            dm = win32com.client.Dispatch("WIA.DeviceManager")
            for dev_info in dm.DeviceInfos:
                if dev_info.Type == WIA_DEVICE_TYPE_SCANNER:
                    name = "WIA Сканер"
                    try:
                        name = str(dev_info.Properties("Name").Value)
                    except Exception:
                        pass
                    scanners.append((str(dev_info.DeviceID), name))
        except Exception:
            pass
        finally:
            pythoncom.CoUninitialize()
        return scanners

    @staticmethod
    def _find_prop(item, prop_id: int):
        for prop in item.Properties:
            if prop.PropertyID == prop_id:
                return prop
        return None

    @classmethod
    def _set_prop_safe(cls, item, prop_id: int, value):
        prop = cls._find_prop(item, prop_id)
        if prop is None or prop.IsReadOnly:
            return
        try:
            sub_type = prop.SubType
            if sub_type == 1:  # Range
                vmin = int(prop.SubTypeMin)
                vmax = int(prop.SubTypeMax)
                step = int(prop.SubTypeStep) if prop.SubTypeStep else 1
                v = max(vmin, min(vmax, int(value)))
                if step > 1:
                    v = vmin + ((v - vmin) // step) * step
                prop.Value = v
            elif sub_type == 2:  # List
                allowed = [int(x) for x in prop.SubTypeValues]
                if allowed:
                    closest = min(allowed, key=lambda x: abs(x - int(value)))
                    prop.Value = closest
            else:
                prop.Value = value
        except Exception:
            pass

    @classmethod
    def _set_percent_prop(cls, item, prop_id: int, pct_value: int):
        """Преобразует значение -100..+100 в реальный диапазон драйвера (часто -1000..1000)."""
        prop = cls._find_prop(item, prop_id)
        if prop is None or prop.IsReadOnly:
            return
        try:
            if prop.SubType == 1:
                vmin = int(prop.SubTypeMin)
                vmax = int(prop.SubTypeMax)
                mid = (vmin + vmax) / 2.0
                half = (vmax - vmin) / 2.0
                target = int(round(mid + (pct_value / 100.0) * half))
                prop.Value = max(vmin, min(vmax, target))
            else:
                prop.Value = int(pct_value)
        except Exception:
            pass

    @classmethod
    def scan_page(
        cls,
        device_id: str,
        dpi: int = 300,
        color_mode: str = "Цветной",
        area_label: str = "A4 (210×297 мм)",
        brightness: int = 0,
        contrast: int = 0,
    ) -> Image.Image:
        pythoncom.CoInitialize()
        try:
            dm = win32com.client.Dispatch("WIA.DeviceManager")
            target_info = None
            for info in dm.DeviceInfos:
                if info.Type == WIA_DEVICE_TYPE_SCANNER:
                    if not device_id or str(info.DeviceID) == device_id:
                        target_info = info
                        break
            if target_info is None:
                raise RuntimeError("Сканер WIA не найден. Проверьте USB-подключение и драйвер сканера.")

            device = target_info.Connect()
            item = device.Items.Item(1)

            # 1. Режим цвета (6146 = Intent, 4104 = DataType)
            if color_mode == "Чёрно-белый (Текст)":
                cls._set_prop_safe(item, 6146, 4)
                cls._set_prop_safe(item, 4104, 0)
            elif color_mode == "Оттенки серого":
                cls._set_prop_safe(item, 6146, 2)
                cls._set_prop_safe(item, 4104, 2)
            else:
                cls._set_prop_safe(item, 6146, 1)
                cls._set_prop_safe(item, 4104, 3)

            # 2. Сброс позиции перед сменой DPI и размера области
            cls._set_prop_safe(item, 6149, 0)  # XPOS
            cls._set_prop_safe(item, 6150, 0)  # YPOS
            cls._set_prop_safe(item, 6147, dpi)  # XRES
            cls._set_prop_safe(item, 6148, dpi)  # YRES

            # Читаем реальное установленное DPI
            xres_prop = cls._find_prop(item, 6147)
            actual_dpi = int(xres_prop.Value) if xres_prop else dpi

            # 3. Размер области сканирования
            xext_prop = cls._find_prop(item, 6151)
            yext_prop = cls._find_prop(item, 6152)
            inches = cls.PAPER_SIZES_INCHES.get(area_label)
            if inches is None:
                if xext_prop and xext_prop.SubType == 1:
                    cls._set_prop_safe(item, 6151, xext_prop.SubTypeMax)
                if yext_prop and yext_prop.SubType == 1:
                    cls._set_prop_safe(item, 6152, yext_prop.SubTypeMax)
            else:
                w_px = int(round(inches[0] * actual_dpi))
                h_px = int(round(inches[1] * actual_dpi))
                cls._set_prop_safe(item, 6151, w_px)
                cls._set_prop_safe(item, 6152, h_px)

            # 4. Яркость и контрастность
            cls._set_percent_prop(item, 6154, brightness)
            cls._set_percent_prop(item, 6155, contrast)

            # 5. Передача изображения
            try:
                img_file = item.Transfer(WIA_FORMAT_BMP)
            except Exception:
                img_file = item.Transfer()

            with tempfile.TemporaryDirectory() as tmpdir:
                tmp_path = os.path.join(tmpdir, "scan_out.bmp")
                img_file.SaveFile(tmp_path)
                with Image.open(tmp_path) as im:
                    im.load()
                    result = im.copy()
            result.info["dpi"] = (actual_dpi, actual_dpi)
            return result
        finally:
            pythoncom.CoUninitialize()

    @staticmethod
    def scan_via_native_dialog() -> Image.Image | None:
        pythoncom.CoInitialize()
        try:
            dlg = win32com.client.Dispatch("WIA.CommonDialog")
            try:
                img_file = dlg.ShowAcquireImage(
                    WIA_DEVICE_TYPE_SCANNER, 0, 65536, WIA_FORMAT_BMP, False, True, False
                )
            except pywintypes.com_error:
                return None
            if img_file is None:
                return None
            with tempfile.TemporaryDirectory() as tmpdir:
                tmp_path = os.path.join(tmpdir, "scan_dlg.bmp")
                img_file.SaveFile(tmp_path)
                with Image.open(tmp_path) as im:
                    im.load()
                    return im.copy()
        finally:
            pythoncom.CoUninitialize()


# ============================================================================
# ГЛАВНОЕ ПРИЛОЖЕНИЕ (CUSTOMTKINTER)
# ============================================================================

class HP2320App(ctk.CTk):
    def __init__(self):
        super().__init__()
        self.title(APP_TITLE)
        self.geometry("1160x760")
        self.minsize(960, 660)

        self.config_data = self._load_config()
        ctk.set_appearance_mode(self.config_data.get("theme", "Dark"))
        ctk.set_default_color_theme("blue")

        # Состояние модулей
        self.printers: list[str] = []
        self.scanners: list[tuple[str, str]] = []
        self.custom_devmodes: dict[str, object] = {}
        self.busy = False

        # Состояние печати
        self.print_file_path: str | None = None
        self.print_file_type: str | None = None  # "pdf" | "image"
        self.pdf_doc = None
        self.pdf_total_pages = 0
        self.pdf_preview_idx = 0
        self.print_preview_pil: Image.Image | None = None
        self._print_ctk_img = None

        # Состояние сканера
        self.scanned_pages: list[Image.Image] = []
        self.selected_scan_idx = -1
        self._scan_ctk_img = None

        # Состояние копира
        self.last_copy_img: Image.Image | None = None
        self._copy_ctk_img = None

        self._build_ui()
        self.refresh_devices()
        self.select_tab("print")

    def _load_config(self) -> dict:
        try:
            if CONFIG_PATH.exists():
                return json.loads(CONFIG_PATH.read_text(encoding="utf-8"))
        except Exception:
            pass
        return {"theme": "Dark", "last_dir": str(Path.home() / "Documents")}

    def _save_config(self):
        try:
            CONFIG_PATH.write_text(json.dumps(self.config_data, ensure_ascii=False, indent=2), encoding="utf-8")
        except Exception:
            pass

    # ------------------------------------------------------------------------
    # ПОСТРОЕНИЕ ИНТЕРФЕЙСА
    # ------------------------------------------------------------------------
    def _build_ui(self):
        self.grid_columnconfigure(1, weight=1)
        self.grid_rowconfigure(0, weight=1)

        # --- Боковая панель ---
        self.sidebar = ctk.CTkFrame(self, width=230, corner_radius=0)
        self.sidebar.grid(row=0, column=0, sticky="nsew")
        self.sidebar.grid_rowconfigure(8, weight=1)

        ctk.CTkLabel(
            self.sidebar, text="HP DeskJet 2320", font=ctk.CTkFont(size=20, weight="bold")
        ).grid(row=0, column=0, padx=20, pady=(22, 2), sticky="w")
        ctk.CTkLabel(
            self.sidebar, text="Локальный центр • Без VPN", font=ctk.CTkFont(size=12), text_color="gray"
        ).grid(row=1, column=0, padx=20, pady=(0, 20), sticky="w")

        self.nav_buttons = {}
        nav_items = [
            ("print", "🖨️  Печать файлов"),
            ("scan", "📷  Сканирование"),
            ("copy", "📋  Быстрый копир"),
            ("tools", "🛠️  Статус и уход"),
            ("help", "ℹ️  Драйвер без VPN"),
        ]
        for idx, (key, title) in enumerate(nav_items, start=2):
            btn = ctk.CTkButton(
                self.sidebar, text=title, anchor="w", height=42, corner_radius=8,
                font=ctk.CTkFont(size=14),
                command=lambda k=key: self.select_tab(k),
            )
            btn.grid(row=idx, column=0, padx=14, pady=5, sticky="ew")
            self.nav_buttons[key] = btn

        # Выбор активного принтера и темы внизу сайдбара
        ctk.CTkLabel(self.sidebar, text="Активный принтер:", font=ctk.CTkFont(size=12)).grid(
            row=9, column=0, padx=16, pady=(10, 2), sticky="w"
        )
        self.printer_var = ctk.StringVar(value="")
        self.printer_menu = ctk.CTkOptionMenu(
            self.sidebar, variable=self.printer_var, values=["Поиск..."], width=198,
            command=lambda _v: self.refresh_status_only()
        )
        self.printer_menu.grid(row=10, column=0, padx=14, pady=(0, 8), sticky="ew")

        ctk.CTkButton(
            self.sidebar, text="🔄 Обновить устройства", height=32, fg_color="transparent", border_width=1,
            command=self.refresh_devices
        ).grid(row=11, column=0, padx=14, pady=(0, 10), sticky="ew")

        self.theme_switch = ctk.CTkSwitch(
            self.sidebar, text="Тёмная тема", command=self._toggle_theme
        )
        if self.config_data.get("theme", "Dark") == "Dark":
            self.theme_switch.select()
        self.theme_switch.grid(row=12, column=0, padx=16, pady=(4, 18), sticky="w")

        # --- Основная область (контейнер вкладок + строка состояния) ---
        self.main_area = ctk.CTkFrame(self, fg_color="transparent")
        self.main_area.grid(row=0, column=1, sticky="nsew", padx=14, pady=14)
        self.main_area.grid_rowconfigure(0, weight=1)
        self.main_area.grid_columnconfigure(0, weight=1)

        self.tabs = {}
        self.tabs["print"] = self._build_print_tab(self.main_area)
        self.tabs["scan"] = self._build_scan_tab(self.main_area)
        self.tabs["copy"] = self._build_copy_tab(self.main_area)
        self.tabs["tools"] = self._build_tools_tab(self.main_area)
        self.tabs["help"] = self._build_help_tab(self.main_area)

        # Нижний статус-бар
        self.status_bar = ctk.CTkFrame(self.main_area, height=40)
        self.status_bar.grid(row=1, column=0, sticky="ew", pady=(10, 0))
        self.status_bar.grid_columnconfigure(0, weight=1)

        self.status_lbl = ctk.CTkLabel(self.status_bar, text="Готово к работе", anchor="w")
        self.status_lbl.grid(row=0, column=0, padx=12, pady=6, sticky="ew")

        self.progress_bar = ctk.CTkProgressBar(self.status_bar, width=220)
        self.progress_bar.set(0)
        self.progress_bar.grid(row=0, column=1, padx=12, pady=6)

    def select_tab(self, key: str):
        for k, frame in self.tabs.items():
            if k == key:
                frame.grid(row=0, column=0, sticky="nsew")
                self.nav_buttons[k].configure(fg_color=("#1f6aa5", "#1f6aa5"))
            else:
                frame.grid_forget()
                self.nav_buttons[k].configure(fg_color="transparent")
        if key == "tools":
            self.refresh_status_only()

    def _toggle_theme(self):
        mode = "Dark" if self.theme_switch.get() else "Light"
        ctk.set_appearance_mode(mode)
        self.config_data["theme"] = mode
        self._save_config()

    def set_status(self, text: str, progress: float | None = None):
        self.status_lbl.configure(text=text)
        if progress is not None:
            self.progress_bar.set(max(0.0, min(1.0, progress)))

    # ------------------------------------------------------------------------
    # ВКЛАДКА 1: ПЕЧАТЬ
    # ------------------------------------------------------------------------
    def _build_print_tab(self, parent):
        frame = ctk.CTkFrame(parent, fg_color="transparent")
        frame.grid_columnconfigure(0, weight=3)
        frame.grid_columnconfigure(1, weight=2)
        frame.grid_rowconfigure(1, weight=1)

        # Верхняя панель
        top = ctk.CTkFrame(frame)
        top.grid(row=0, column=0, columnspan=2, sticky="ew", pady=(0, 10))
        top.grid_columnconfigure(1, weight=1)

        ctk.CTkButton(top, text="📂 Выбрать PDF / Фото", height=36, command=self._choose_print_file).grid(
            row=0, column=0, padx=10, pady=10
        )
        self.print_file_lbl = ctk.CTkLabel(top, text="Файл не выбран (поддерживаются PDF, JPG, PNG, BMP, WEBP, TIFF)", anchor="w")
        self.print_file_lbl.grid(row=0, column=1, padx=8, pady=10, sticky="ew")

        # Левая панель — предпросмотр
        prev_box = ctk.CTkFrame(frame)
        prev_box.grid(row=1, column=0, sticky="nsew", padx=(0, 10))
        prev_box.grid_rowconfigure(0, weight=1)
        prev_box.grid_columnconfigure(0, weight=1)

        self.print_preview_lbl = ctk.CTkLabel(
            prev_box, text="Выберите документ или фотографию\nдля предпросмотра перед печатью", text_color="gray"
        )
        self.print_preview_lbl.grid(row=0, column=0, padx=12, pady=12, sticky="nsew")

        nav_pdf = ctk.CTkFrame(prev_box, fg_color="transparent")
        nav_pdf.grid(row=1, column=0, pady=(0, 10))
        self.btn_pdf_prev = ctk.CTkButton(nav_pdf, text="◀ Назад", width=90, command=lambda: self._step_pdf(-1), state="disabled")
        self.btn_pdf_prev.grid(row=0, column=0, padx=6)
        self.pdf_page_lbl = ctk.CTkLabel(nav_pdf, text="Стр. 0 / 0", width=100)
        self.pdf_page_lbl.grid(row=0, column=1, padx=6)
        self.btn_pdf_next = ctk.CTkButton(nav_pdf, text="Вперёд ▶", width=90, command=lambda: self._step_pdf(1), state="disabled")
        self.btn_pdf_next.grid(row=0, column=2, padx=6)

        # Правая панель — параметры печати
        opts = ctk.CTkScrollableFrame(frame, label_text="Параметры печати")
        opts.grid(row=1, column=1, sticky="nsew")
        opts.grid_columnconfigure(1, weight=1)

        self.pr_pages_var = ctk.StringVar(value="Все")
        self.pr_copies_var = ctk.StringVar(value="1")
        self.pr_paper_var = ctk.StringVar(value="A4")
        self.pr_orient_var = ctk.StringVar(value="Авто")
        self.pr_color_var = ctk.StringVar(value="Цветная")
        self.pr_quality_var = ctk.StringVar(value="Обычное")
        self.pr_fit_var = ctk.StringVar(value="Вписать целиком")
        self.pr_margin_var = ctk.StringVar(value="0")

        rows = [
            ("Страницы (напр. 1-3,5):", ctk.CTkEntry(opts, textvariable=self.pr_pages_var)),
            ("Копий:", ctk.CTkEntry(opts, textvariable=self.pr_copies_var)),
            ("Бумага:", ctk.CTkOptionMenu(opts, variable=self.pr_paper_var, values=["A4", "10x15 см (Фото)", "Letter", "A5"])),
            ("Ориентация:", ctk.CTkOptionMenu(opts, variable=self.pr_orient_var, values=["Авто", "Книжная", "Альбомная"])),
            ("Цветность:", ctk.CTkOptionMenu(opts, variable=self.pr_color_var, values=["Цветная", "Чёрно-белая"])),
            ("Качество:", ctk.CTkOptionMenu(opts, variable=self.pr_quality_var, values=["Черновик", "Обычное", "Высокое (Фото)"])),
            ("Масштаб:", ctk.CTkOptionMenu(opts, variable=self.pr_fit_var, values=["Вписать целиком", "Заполнить лист", "Реальный размер (1:1)"])),
            ("Отступ (мм):", ctk.CTkOptionMenu(opts, variable=self.pr_margin_var, values=["0", "3", "5", "10", "15"])),
        ]
        for r_idx, (lbl, widget) in enumerate(rows):
            ctk.CTkLabel(opts, text=lbl, anchor="w").grid(row=r_idx, column=0, padx=10, pady=7, sticky="w")
            widget.grid(row=r_idx, column=1, padx=10, pady=7, sticky="ew")

        ctk.CTkButton(
            opts, text="⚙️ Доп. свойства драйвера (тип бумаги...)", height=34,
            fg_color="transparent", border_width=1, command=self._open_driver_prefs
        ).grid(row=len(rows), column=0, columnspan=2, padx=10, pady=(12, 6), sticky="ew")

        self.btn_start_print = ctk.CTkButton(
            opts, text="🖨️  ПЕЧАТАТЬ", height=48, font=ctk.CTkFont(size=16, weight="bold"),
            fg_color="#198754", hover_color="#146c43", command=self._start_print_job
        )
        self.btn_start_print.grid(row=len(rows) + 1, column=0, columnspan=2, padx=10, pady=(12, 10), sticky="ew")

        return frame

    def _choose_print_file(self):
        path = filedialog.askopenfilename(
            title="Выберите документ или изображение",
            initialdir=self.config_data.get("last_dir", str(Path.home())),
            filetypes=[
                ("Документы и фото", "*.pdf;*.png;*.jpg;*.jpeg;*.bmp;*.webp;*.tif;*.tiff"),
                ("PDF документы", "*.pdf"),
                ("Изображения", "*.png;*.jpg;*.jpeg;*.bmp;*.webp;*.tif;*.tiff"),
            ],
        )
        if not path:
            return
        self.config_data["last_dir"] = str(Path(path).parent)
        self._save_config()

        try:
            if self.pdf_doc is not None:
                self.pdf_doc.close()
                self.pdf_doc = None
            self.print_file_path = path
            self.print_file_lbl.configure(text=Path(path).name)

            if path.lower().endswith(".pdf"):
                self.pdf_doc = fitz.open(path)
                self.pdf_total_pages = len(self.pdf_doc)
                if self.pdf_total_pages == 0:
                    raise ValueError("PDF файл пуст.")
                self.print_file_type = "pdf"
                self.pdf_preview_idx = 0
                self.pr_pages_var.set("Все")
                self._render_pdf_preview()
            else:
                with Image.open(path) as im:
                    im.load()
                    self.print_preview_pil = flatten_to_rgb(im)
                self.print_file_type = "image"
                self.pdf_total_pages = 1
                self.pr_pages_var.set("Все")
                self.btn_pdf_prev.configure(state="disabled")
                self.btn_pdf_next.configure(state="disabled")
                self.pdf_page_lbl.configure(text="Изображение")
                self._show_pil_in_label(self.print_preview_pil, self.print_preview_lbl, "_print_ctk_img")
            self.set_status(f"Загружен файл: {Path(path).name}")
        except Exception as exc:
            messagebox.showerror("Ошибка открытия файла", str(exc))

    def _render_pdf_preview(self):
        if not self.pdf_doc:
            return
        page = self.pdf_doc[self.pdf_preview_idx]
        pix = page.get_pixmap(dpi=130, alpha=False)
        img = Image.frombytes("RGB", (pix.width, pix.height), pix.samples)
        self.print_preview_pil = img
        self._show_pil_in_label(img, self.print_preview_lbl, "_print_ctk_img")
        self.pdf_page_lbl.configure(text=f"Стр. {self.pdf_preview_idx + 1} / {self.pdf_total_pages}")
        self.btn_pdf_prev.configure(state="normal" if self.pdf_preview_idx > 0 else "disabled")
        self.btn_pdf_next.configure(state="normal" if self.pdf_preview_idx < self.pdf_total_pages - 1 else "disabled")

    def _step_pdf(self, delta: int):
        if not self.pdf_doc:
            return
        nxt = self.pdf_preview_idx + delta
        if 0 <= nxt < self.pdf_total_pages:
            self.pdf_preview_idx = nxt
            self._render_pdf_preview()

    def _open_driver_prefs(self):
        printer = self.printer_var.get()
        if not printer:
            messagebox.showwarning("Нет принтера", "Сначала выберите принтер.")
            return
        try:
            dm = PrintEngine.open_driver_prefs if hasattr(PrintEngine, "open_driver_prefs") else PrintEngine.open_driver_preferences(
                self.winfo_id(), printer, self.custom_devmodes.get(printer)
            )
            if dm is not None:
                self.custom_devmodes[printer] = dm
                self.set_status("Расширенные настройки драйвера сохранены для текущей сессии.")
        except Exception as exc:
            messagebox.showerror("Ошибка драйвера", str(exc))

    def _start_print_job(self):
        if self.busy:
            return
        if not self.print_file_path:
            messagebox.showwarning("Нет файла", "Сначала выберите PDF или изображение для печати.")
            return
        printer = self.printer_var.get()
        if not printer:
            messagebox.showwarning("Нет принтера", "Принтер не найден.")
            return

        try:
            copies = int(self.pr_copies_var.get().strip())
            if copies < 1 or copies > 99:
                raise ValueError("Количество копий должно быть от 1 до 99.")
            pages = parse_page_range(self.pr_pages_var.get(), self.pdf_total_pages)
            margin_mm = float(self.pr_margin_var.get())
        except Exception as exc:
            messagebox.showerror("Неверные параметры", str(exc))
            return

        file_path = self.print_file_path
        file_type = self.print_file_type
        quality = self.pr_quality_var.get()
        render_dpi = 600 if quality == "Высокое (Фото)" else (300 if quality == "Обычное" else 150)

        self._set_busy(True, "Подготовка задания печати...")

        def worker():
            pdf_worker_doc = None
            try:
                if file_type == "pdf":
                    pdf_worker_doc = fitz.open(file_path)

                    def supplier(idx: int):
                        pg = pdf_worker_doc[pages[idx]]
                        px = pg.get_pixmap(dpi=render_dpi, alpha=False)
                        return Image.frombytes("RGB", (px.width, px.height), px.samples), (render_dpi, render_dpi)
                else:
                    with Image.open(file_path) as im:
                        im.load()
                        base_img = flatten_to_rgb(im)
                        src_dpi = im.info.get("dpi", (300, 300))

                    def supplier(_idx: int):
                        return base_img.copy(), src_dpi

                PrintEngine.print_images(
                    printer_name=printer,
                    image_supplier=supplier,
                    total_pages=len(pages),
                    doc_name=Path(file_path).name,
                    paper_label=self.pr_paper_var.get(),
                    orientation_mode=self.pr_orient_var.get(),
                    color_mode=self.pr_color_var.get(),
                    quality_mode=quality,
                    fit_mode=self.pr_fit_var.get(),
                    copies=copies,
                    margin_mm=margin_mm,
                    custom_devmode=self.custom_devmodes.get(printer),
                    progress_cb=lambda cur, tot, msg: self.after(
                        0, lambda: self.set_status(msg, cur / max(1, tot))
                    ),
                )
                self.after(0, lambda: self.set_status(f"Отправлено на печать: {Path(file_path).name}", 1.0))
            except Exception as exc:
                self.after(0, lambda e=exc: messagebox.showerror("Ошибка печати", str(e)))
                self.after(0, lambda: self.set_status("Ошибка при отправке на печать", 0))
            finally:
                if pdf_worker_doc is not None:
                    pdf_worker_doc.close()
                self.after(0, lambda: self._set_busy(False))

        threading.Thread(target=worker, daemon=True).start()

    # ------------------------------------------------------------------------
    # ВКЛАДКА 2: СКАНИРОВАНИЕ (WIA)
    # ------------------------------------------------------------------------
    def _build_scan_tab(self, parent):
        frame = ctk.CTkFrame(parent, fg_color="transparent")
        frame.grid_columnconfigure(0, weight=3)
        frame.grid_columnconfigure(1, weight=2)
        frame.grid_rowconfigure(0, weight=1)

        # Левая часть — предпросмотр + лента страниц
        left = ctk.CTkFrame(frame)
        left.grid(row=0, column=0, sticky="nsew", padx=(0, 10))
        left.grid_rowconfigure(0, weight=1)
        left.grid_columnconfigure(0, weight=1)

        self.scan_preview_lbl = ctk.CTkLabel(
            left, text="Положите документ на стекло сканера\nи нажмите «Сканировать страницу»", text_color="gray"
        )
        self.scan_preview_lbl.grid(row=0, column=0, padx=12, pady=12, sticky="nsew")

        page_bar = ctk.CTkFrame(left, fg_color="transparent")
        page_bar.grid(row=1, column=0, pady=(0, 10))
        ctk.CTkButton(page_bar, text="◀", width=40, command=lambda: self._select_scan(self.selected_scan_idx - 1)).grid(row=0, column=0, padx=4)
        self.scan_pages_lbl = ctk.CTkLabel(page_bar, text="Страниц: 0", width=110)
        self.scan_pages_lbl.grid(row=0, column=1, padx=4)
        ctk.CTkButton(page_bar, text="▶", width=40, command=lambda: self._select_scan(self.selected_scan_idx + 1)).grid(row=0, column=2, padx=4)
        ctk.CTkButton(page_bar, text="↻ Повернуть 90°", width=120, command=self._rotate_current_scan).grid(row=0, column=3, padx=6)
        ctk.CTkButton(page_bar, text="🗑️ Удалить", width=95, fg_color="#a93226", hover_color="#922b21", command=self._delete_current_scan).grid(row=0, column=4, padx=4)

        # Правая часть — настройки сканера и сохранение
        opts = ctk.CTkScrollableFrame(frame, label_text="Настройки сканера (WIA)")
        opts.grid(row=0, column=1, sticky="nsew")
        opts.grid_columnconfigure(1, weight=1)

        self.scanner_var = ctk.StringVar(value="")
        self.sc_dpi_var = ctk.StringVar(value="300")
        self.sc_color_var = ctk.StringVar(value="Цветной")
        self.sc_area_var = ctk.StringVar(value="A4 (210×297 мм)")

        ctk.CTkLabel(opts, text="Сканер:", anchor="w").grid(row=0, column=0, padx=10, pady=6, sticky="w")
        self.scanner_menu = ctk.CTkOptionMenu(opts, variable=self.scanner_var, values=["Поиск..."])
        self.scanner_menu.grid(row=0, column=1, padx=10, pady=6, sticky="ew")

        ctk.CTkLabel(opts, text="Качество (DPI):", anchor="w").grid(row=1, column=0, padx=10, pady=6, sticky="w")
        ctk.CTkOptionMenu(opts, variable=self.sc_dpi_var, values=["75", "150", "300", "600", "1200"]).grid(row=1, column=1, padx=10, pady=6, sticky="ew")

        ctk.CTkLabel(opts, text="Режим:", anchor="w").grid(row=2, column=0, padx=10, pady=6, sticky="w")
        ctk.CTkOptionMenu(opts, variable=self.sc_color_var, values=["Цветной", "Оттенки серого", "Чёрно-белый (Текст)"]).grid(row=2, column=1, padx=10, pady=6, sticky="ew")

        ctk.CTkLabel(opts, text="Область:", anchor="w").grid(row=3, column=0, padx=10, pady=6, sticky="w")
        ctk.CTkOptionMenu(opts, variable=self.sc_area_var, values=list(ScannerEngine.PAPER_SIZES_INCHES.keys())).grid(row=3, column=1, padx=10, pady=6, sticky="ew")

        ctk.CTkLabel(opts, text="Яркость:", anchor="w").grid(row=4, column=0, padx=10, pady=6, sticky="w")
        self.sc_bright_slider = ctk.CTkSlider(opts, from_=-100, to=100, number_of_steps=40)
        self.sc_bright_slider.set(0)
        self.sc_bright_slider.grid(row=4, column=1, padx=10, pady=6, sticky="ew")

        ctk.CTkLabel(opts, text="Контраст:", anchor="w").grid(row=5, column=0, padx=10, pady=6, sticky="w")
        self.sc_contrast_slider = ctk.CTkSlider(opts, from_=-100, to=100, number_of_steps=40)
        self.sc_contrast_slider.set(0)
        self.sc_contrast_slider.grid(row=5, column=1, padx=10, pady=6, sticky="ew")

        ctk.CTkButton(
            opts, text="📷  Сканировать страницу (+ в пачку)", height=46,
            font=ctk.CTkFont(size=15, weight="bold"), command=self._start_scan
        ).grid(row=6, column=0, columnspan=2, padx=10, pady=(14, 6), sticky="ew")

        ctk.CTkButton(
            opts, text="🪟 Системный диалог WIA (запасной)", height=32,
            fg_color="transparent", border_width=1, command=self._start_scan_native_dialog
        ).grid(row=7, column=0, columnspan=2, padx=10, pady=4, sticky="ew")

        ctk.CTkLabel(opts, text="Сохранение и печать сканов:", font=ctk.CTkFont(weight="bold")).grid(
            row=8, column=0, columnspan=2, padx=10, pady=(14, 4), sticky="w"
        )

        ctk.CTkButton(
            opts, text="💾 Сохранить ВСЕ страницы в один PDF", height=38,
            fg_color="#198754", hover_color="#146c43", command=self._save_scans_pdf
        ).grid(row=9, column=0, columnspan=2, padx=10, pady=5, sticky="ew")

        ctk.CTkButton(
            opts, text="🖼️ Сохранить текущую как JPG / PNG", height=36,
            command=self._save_current_scan_image
        ).grid(row=10, column=0, columnspan=2, padx=10, pady=5, sticky="ew")

        ctk.CTkButton(
            opts, text="🖨️ Распечатать текущую страницу", height=36,
            command=self._print_current_scan
        ).grid(row=11, column=0, columnspan=2, padx=10, pady=5, sticky="ew")

        ctk.CTkButton(
            opts, text="Очистить список страниц", height=30, fg_color="transparent", border_width=1,
            command=self._clear_scans
        ).grid(row=12, column=0, columnspan=2, padx=10, pady=(8, 10), sticky="ew")

        return frame

    def _get_selected_scanner_id(self) -> str:
        chosen = self.scanner_var.get()
        for dev_id, name in self.scanners:
            if name == chosen:
                return dev_id
        return self.scanners[0][0] if self.scanners else ""

    def _start_scan(self):
        if self.busy:
            return
        dev_id = self._get_selected_scanner_id()
        dpi = int(self.sc_dpi_var.get())
        color = self.sc_color_var.get()
        area = self.sc_area_var.get()
        bright = int(self.sc_bright_slider.get())
        contrast = int(self.sc_contrast_slider.get())

        self._set_busy(True, f"Сканирование ({dpi} DPI, {color})... Подождите")
        self.progress_bar.configure(mode="indeterminate")
        self.progress_bar.start()

        def worker():
            try:
                img = ScannerEngine.scan_page(dev_id, dpi, color, area, bright, contrast)

                def done():
                    self.scanned_pages.append(img)
                    self._select_scan(len(self.scanned_pages) - 1)
                    self.set_status(f"Отсканирована страница {len(self.scanned_pages)} ({img.width}×{img.height} px)", 1.0)

                self.after(0, done)
            except Exception as exc:
                self.after(0, lambda e=exc: messagebox.showerror("Ошибка сканирования", str(e)))
                self.after(0, lambda: self.set_status("Ошибка сканирования", 0))
            finally:
                def finish():
                    self.progress_bar.stop()
                    self.progress_bar.configure(mode="determinate")
                    self._set_busy(False)

                self.after(0, finish)

        threading.Thread(target=worker, daemon=True).start()

    def _start_scan_native_dialog(self):
        if self.busy:
            return
        self._set_busy(True, "Ожидание системного диалога сканирования WIA...")

        def worker():
            try:
                img = ScannerEngine.scan_via_native_dialog()
                if img is not None:
                    def add_img():
                        self.scanned_pages.append(img)
                        self._select_scan(len(self.scanned_pages) - 1)
                        self.set_status("Скан добавлен через диалог WIA", 1.0)
                    self.after(0, add_img)
                else:
                    self.after(0, lambda: self.set_status("Сканирование отменено", 0))
            except Exception as exc:
                self.after(0, lambda e=exc: messagebox.showerror("Ошибка WIA", str(e)))
            finally:
                self.after(0, lambda: self._set_busy(False))

        threading.Thread(target=worker, daemon=True).start()

    def _select_scan(self, idx: int):
        if not self.scanned_pages:
            self.selected_scan_idx = -1
            self.scan_pages_lbl.configure(text="Страниц: 0")
            self.scan_preview_lbl.configure(image=None, text="Список сканов пуст")
            self._scan_ctk_img = None
            return
        idx = max(0, min(len(self.scanned_pages) - 1, idx))
        self.selected_scan_idx = idx
        self.scan_pages_lbl.configure(text=f"Стр. {idx + 1} / {len(self.scanned_pages)}")
        self._show_pil_in_label(self.scanned_pages[idx], self.scan_preview_lbl, "_scan_ctk_img")

    def _rotate_current_scan(self):
        if 0 <= self.selected_scan_idx < len(self.scanned_pages):
            self.scanned_pages[self.selected_scan_idx] = self.scanned_pages[self.selected_scan_idx].rotate(-90, expand=True)
            self._select_scan(self.selected_scan_idx)

    def _delete_current_scan(self):
        if 0 <= self.selected_scan_idx < len(self.scanned_pages):
            self.scanned_pages.pop(self.selected_scan_idx)
            self._select_scan(min(self.selected_scan_idx, len(self.scanned_pages) - 1))

    def _clear_scans(self):
        self.scanned_pages.clear()
        self._select_scan(-1)

    def _save_scans_pdf(self):
        if not self.scanned_pages:
            messagebox.showwarning("Нет сканов", "Сначала отсканируйте хотя бы одну страницу.")
            return
        default_name = f"Scan_{datetime.now().strftime('%Y%m%d_%H%M%S')}.pdf"
        path = filedialog.asksaveasfilename(
            title="Сохранить PDF",
            initialdir=self.config_data.get("last_dir", str(Path.home())),
            initialfile=default_name,
            defaultextension=".pdf",
            filetypes=[("PDF документ", "*.pdf")],
        )
        if not path:
            return
        self.config_data["last_dir"] = str(Path(path).parent)
        self._save_config()

        rgb_pages = [flatten_to_rgb(im) for im in self.scanned_pages]
        first, rest = rgb_pages[0], rgb_pages[1:]
        dpi = first.info.get("dpi", (300, 300))[0]
        first.save(path, "PDF", resolution=float(dpi), save_all=True, append_images=rest)
        self.set_status(f"PDF сохранён ({len(rgb_pages)} стр.): {Path(path).name}", 1.0)
        messagebox.showinfo("Готово", f"Многостраничный PDF сохранён:\n{path}")

    def _save_current_scan_image(self):
        if not (0 <= self.selected_scan_idx < len(self.scanned_pages)):
            messagebox.showwarning("Нет скана", "Сначала отсканируйте страницу.")
            return
        default_name = f"Scan_{datetime.now().strftime('%Y%m%d_%H%M%S')}.jpg"
        path = filedialog.asksaveasfilename(
            title="Сохранить изображение",
            initialdir=self.config_data.get("last_dir", str(Path.home())),
            initialfile=default_name,
            defaultextension=".jpg",
            filetypes=[("JPEG", "*.jpg;*.jpeg"), ("PNG", "*.png")],
        )
        if not path:
            return
        img = flatten_to_rgb(self.scanned_pages[self.selected_scan_idx])
        if path.lower().endswith(".png"):
            img.save(path, "PNG")
        else:
            img.save(path, "JPEG", quality=95)
        self.set_status(f"Изображение сохранено: {Path(path).name}", 1.0)

    def _print_current_scan(self):
        if not (0 <= self.selected_scan_idx < len(self.scanned_pages)):
            messagebox.showwarning("Нет скана", "Нет выбранной страницы для печати.")
            return
        printer = self.printer_var.get()
        if not printer:
            messagebox.showwarning("Нет принтера", "Принтер не выбран.")
            return
        img = self.scanned_pages[self.selected_scan_idx].copy()
        self._set_busy(True, "Печать отсканированной страницы...")

        def worker():
            try:
                PrintEngine.print_images(
                    printer_name=printer,
                    image_supplier=lambda _i: (img, img.info.get("dpi", (300, 300))),
                    total_pages=1,
                    doc_name="Отсканированная страница",
                    paper_label="A4",
                    color_mode="Цветная" if self.sc_color_var.get() == "Цветной" else "Чёрно-белая",
                    custom_devmode=self.custom_devmodes.get(printer),
                )
                self.after(0, lambda: self.set_status("Скан отправлен на печать", 1.0))
            except Exception as exc:
                self.after(0, lambda e=exc: messagebox.showerror("Ошибка печати", str(e)))
            finally:
                self.after(0, lambda: self._set_busy(False))

        threading.Thread(target=worker, daemon=True).start()

    # ------------------------------------------------------------------------
    # ВКЛАДКА 3: БЫСТРЫЙ КОПИР (КСЕРОКС)
    # ------------------------------------------------------------------------
    def _build_copy_tab(self, parent):
        frame = ctk.CTkFrame(parent, fg_color="transparent")
        frame.grid_columnconfigure(0, weight=3)
        frame.grid_columnconfigure(1, weight=2)
        frame.grid_rowconfigure(0, weight=1)

        left = ctk.CTkFrame(frame)
        left.grid(row=0, column=0, sticky="nsew", padx=(0, 10))
        left.grid_rowconfigure(0, weight=1)
        left.grid_columnconfigure(0, weight=1)

        self.copy_preview_lbl = ctk.CTkLabel(
            left, text="Здесь появится последняя копия\n(обычная или 2 стороны на одном листе)", text_color="gray"
        )
        self.copy_preview_lbl.grid(row=0, column=0, padx=12, pady=12, sticky="nsew")

        right = ctk.CTkFrame(frame)
        right.grid(row=0, column=1, sticky="nsew")
        right.grid_columnconfigure(1, weight=1)

        ctk.CTkLabel(right, text="Быстрый ксерокс с ПК", font=ctk.CTkFont(size=18, weight="bold")).grid(
            row=0, column=0, columnspan=2, padx=14, pady=(16, 12), sticky="w"
        )

        self.cp_color_var = ctk.StringVar(value="Чёрно-белая")
        self.cp_quality_var = ctk.StringVar(value="Стандарт (300 DPI)")
        self.cp_copies_var = ctk.StringVar(value="1")
        self.cp_fit_var = ctk.StringVar(value="Вписать целиком")

        cp_rows = [
            ("Цвет:", ctk.CTkOptionMenu(right, variable=self.cp_color_var, values=["Чёрно-белая", "Цветная"])),
            ("Чёткость:", ctk.CTkOptionMenu(right, variable=self.cp_quality_var, values=["Быстрая (150 DPI)", "Стандарт (300 DPI)", "Чёткая (600 DPI)"])),
            ("Копий:", ctk.CTkEntry(right, textvariable=self.cp_copies_var)),
            ("Масштаб:", ctk.CTkOptionMenu(right, variable=self.cp_fit_var, values=["Вписать целиком", "Реальный размер (1:1)"])),
        ]
        for r_idx, (lbl, wdg) in enumerate(cp_rows, start=1):
            ctk.CTkLabel(right, text=lbl, anchor="w").grid(row=r_idx, column=0, padx=14, pady=8, sticky="w")
            wdg.grid(row=r_idx, column=1, padx=14, pady=8, sticky="ew")

        ctk.CTkButton(
            right, text="📋  СДЕЛАТЬ КОПИЮ (1 сторона)", height=52,
            font=ctk.CTkFont(size=15, weight="bold"), fg_color="#198754", hover_color="#146c43",
            command=self._run_single_copy
        ).grid(row=6, column=0, columnspan=2, padx=14, pady=(20, 8), sticky="ew")

        ctk.CTkButton(
            right, text="🪪  2 стороны на 1 лист A4 (Паспорт / Справка)", height=46,
            font=ctk.CTkFont(size=14), command=self._run_two_sided_copy
        ).grid(row=7, column=0, columnspan=2, padx=14, pady=8, sticky="ew")

        ctk.CTkLabel(
            right,
            text="Совет: в режиме «2 стороны» программа сначала\nотсканирует лицевую сторону, затем попросит\nперевернуть документ и напечатает обе на одном A4.",
            text_color="gray", justify="left"
        ).grid(row=8, column=0, columnspan=2, padx=14, pady=12, sticky="w")

        return frame

    def _get_copy_params(self):
        copies = int(self.cp_copies_var.get().strip())
        if copies < 1 or copies > 50:
            raise ValueError("Количество копий: от 1 до 50.")
        q_str = self.cp_quality_var.get()
        dpi = 150 if "150" in q_str else (600 if "600" in q_str else 300)
        color = self.cp_color_var.get()
        scan_color = "Цветной" if color == "Цветная" else "Оттенки серого"
        return copies, dpi, color, scan_color, self.cp_fit_var.get()

    def _run_single_copy(self):
        if self.busy:
            return
        printer = self.printer_var.get()
        if not printer:
            messagebox.showwarning("Нет принтера", "Принтер не выбран.")
            return
        try:
            copies, dpi, print_color, scan_color, fit_mode = self._get_copy_params()
        except Exception as exc:
            messagebox.showerror("Ошибка параметров", str(exc))
            return

        dev_id = self._get_selected_scanner_id()
        self._set_busy(True, "Копирование: сканирование листа...")
        self.progress_bar.configure(mode="indeterminate")
        self.progress_bar.start()

        def worker():
            try:
                img = ScannerEngine.scan_page(dev_id, dpi, scan_color, "A4 (210×297 мм)", 0, 0)
                self.after(0, lambda: self._show_pil_in_label(img, self.copy_preview_lbl, "_copy_ctk_img"))
                self.after(0, lambda: self.set_status("Копирование: отправка на печать..."))
                PrintEngine.print_images(
                    printer_name=printer,
                    image_supplier=lambda _i: (img, (dpi, dpi)),
                    total_pages=1,
                    doc_name="Быстрая копия",
                    paper_label="A4",
                    color_mode=print_color,
                    quality_mode="Обычное" if dpi <= 300 else "Высокое (Фото)",
                    fit_mode=fit_mode,
                    copies=copies,
                    custom_devmode=self.custom_devmodes.get(printer),
                )
                self.after(0, lambda: self.set_status(f"Копия готова ({copies} шт.)", 1.0))
            except Exception as exc:
                self.after(0, lambda e=exc: messagebox.showerror("Ошибка копирования", str(e)))
                self.after(0, lambda: self.set_status("Ошибка копирования", 0))
            finally:
                def finish():
                    self.progress_bar.stop()
                    self.progress_bar.configure(mode="determinate")
                    self._set_busy(False)

                self.after(0, finish)

        threading.Thread(target=worker, daemon=True).start()

    def _run_two_sided_copy(self):
        if self.busy:
            return
        printer = self.printer_var.get()
        if not printer:
            messagebox.showwarning("Нет принтера", "Принтер не выбран.")
            return
        try:
            copies, dpi, print_color, scan_color, _ = self._get_copy_params()
        except Exception as exc:
            messagebox.showerror("Ошибка параметров", str(exc))
            return

        dev_id = self._get_selected_scanner_id()
        self._set_busy(True, "Двухсторонняя копия: сканирование стороны 1...")
        self.progress_bar.configure(mode="indeterminate")
        self.progress_bar.start()

        def step1():
            try:
                # Сканируем верхнюю половину стекла (примерно A5/пол-A4) или A5 в альбомной области
                side1 = ScannerEngine.scan_page(dev_id, dpi, scan_color, "A5 (148×210 мм)", 0, 0)

                def ask_side2():
                    self.progress_bar.stop()
                    self.progress_bar.configure(mode="determinate")
                    ok = messagebox.askokcancel(
                        "Сторона 2",
                        "Первая сторона отсканирована!\n\n"
                        "Переверните документ на ту же область стекла сканера "
                        "и нажмите «ОК» для сканирования второй стороны."
                    )
                    if not ok:
                        self.set_status("Двухсторонняя копия отменена", 0)
                        self._set_busy(False)
                        return

                    self.set_status("Двухсторонняя копия: сканирование стороны 2...")
                    self.progress_bar.configure(mode="indeterminate")
                    self.progress_bar.start()
                    threading.Thread(target=lambda: step2(side1), daemon=True).start()

                self.after(0, ask_side2)
            except Exception as exc:
                self.after(0, lambda e=exc: messagebox.showerror("Ошибка сканирования (ст. 1)", str(e)))
                self.after(0, lambda: (self.progress_bar.stop(), self.progress_bar.configure(mode="determinate"), self._set_busy(False)))

        def step2(side1: Image.Image):
            try:
                side2 = ScannerEngine.scan_page(dev_id, dpi, scan_color, "A5 (148×210 мм)", 0, 0)

                # Собираем единый лист A4 при 300 DPI (2480 x 3508)
                a4_w, a4_h = 2480, 3508
                sheet = Image.new("RGB", (a4_w, a4_h), (255, 255, 255))
                draw = ImageDraw.Draw(sheet)

                half_h = a4_h // 2 - 120
                max_w = a4_w - 200

                for idx, s_img in enumerate((side1, side2)):
                    s_rgb = flatten_to_rgb(s_img)
                    if s_rgb.height > s_rgb.width:
                        s_rgb = s_rgb.rotate(90, expand=True)
                    fitted = ImageOps.contain(s_rgb, (max_w, half_h), method=Image.Resampling.LANCZOS)
                    x = (a4_w - fitted.width) // 2
                    y = 80 if idx == 0 else (a4_h // 2 + 60)
                    sheet.paste(fitted, (x, y))

                # Тонкая линия-разделитель посередине
                draw.line([(160, a4_h // 2), (a4_w - 160, a4_h // 2)], fill=(190, 190, 190), width=2)

                self.after(0, lambda: self._show_pil_in_label(sheet, self.copy_preview_lbl, "_copy_ctk_img"))
                self.after(0, lambda: self.set_status("Отправка совмещённого листа на печать..."))

                PrintEngine.print_images(
                    printer_name=printer,
                    image_supplier=lambda _i: (sheet, (300, 300)),
                    total_pages=1,
                    doc_name="Копия 2 стороны на A4",
                    paper_label="A4",
                    color_mode=print_color,
                    fit_mode="Вписать целиком",
                    copies=copies,
                    custom_devmode=self.custom_devmodes.get(printer),
                )
                self.after(0, lambda: self.set_status("Двухсторонняя копия распечатана!", 1.0))
            except Exception as exc:
                self.after(0, lambda e=exc: messagebox.showerror("Ошибка (ст. 2)", str(e)))
            finally:
                def finish():
                    self.progress_bar.stop()
                    self.progress_bar.configure(mode="determinate")
                    self._set_busy(False)

                self.after(0, finish)

        threading.Thread(target=step1, daemon=True).start()

    # ------------------------------------------------------------------------
    # ВКЛАДКА 4: СТАТУС И ОБСЛУЖИВАНИЕ
    # ------------------------------------------------------------------------
    def _build_tools_tab(self, parent):
        frame = ctk.CTkFrame(parent, fg_color="transparent")
        frame.grid_columnconfigure(0, weight=1)
        frame.grid_columnconfigure(1, weight=1)
        frame.grid_rowconfigure(1, weight=1)

        # Статус
        st_box = ctk.CTkFrame(frame)
        st_box.grid(row=0, column=0, columnspan=2, sticky="ew", pady=(0, 12))
        st_box.grid_columnconfigure(0, weight=1)

        ctk.CTkLabel(st_box, text="Состояние принтера и USB-диагностика", font=ctk.CTkFont(size=17, weight="bold")).grid(
            row=0, column=0, padx=14, pady=(12, 6), sticky="w"
        )
        ctk.CTkButton(st_box, text="🔄 Проверить статус", width=160, command=self.refresh_status_only).grid(
            row=0, column=1, padx=14, pady=(12, 6)
        )

        self.diag_textbox = ctk.CTkTextbox(st_box, height=190, font=ctk.CTkFont(family="Consolas", size=12))
        self.diag_textbox.grid(row=1, column=0, columnspan=2, padx=14, pady=(4, 14), sticky="ew")

        # Левая карточка — Обслуживание картриджей
        maint = ctk.CTkFrame(frame)
        maint.grid(row=1, column=0, sticky="nsew", padx=(0, 8))

        ctk.CTkLabel(maint, text="Уход за картриджами (HP 305)", font=ctk.CTkFont(size=16, weight="bold")).pack(
            padx=14, pady=(14, 10), anchor="w"
        )
        ctk.CTkButton(
            maint, text="🧪 Распечатать тест дюз и лист прочистки CMYK", height=42,
            fg_color="#198754", hover_color="#146c43", command=self._print_purge_page
        ).pack(fill="x", padx=14, pady=6)

        ctk.CTkButton(
            maint, text="📄 Печать стандартной пробной страницы Windows", height=38,
            command=self._print_windows_test_page
        ).pack(fill="x", padx=14, pady=6)

        ctk.CTkButton(
            maint, text="🛠️ Открыть свойства принтера (вкладка Обслуживание)", height=38,
            command=self._open_printer_properties
        ).pack(fill="x", padx=14, pady=6)

        ctk.CTkButton(
            maint, text="🧰 Найти штатный HP Toolbox / Assistant (если установлен)", height=38,
            fg_color="transparent", border_width=1, command=self._launch_hp_toolbox
        ).pack(fill="x", padx=14, pady=6)

        # Правая карточка — Очередь печати
        q_box = ctk.CTkFrame(frame)
        q_box.grid(row=1, column=1, sticky="nsew", padx=(8, 0))

        ctk.CTkLabel(q_box, text="Управление очередью печати", font=ctk.CTkFont(size=16, weight="bold")).pack(
            padx=14, pady=(14, 10), anchor="w"
        )
        self.queue_textbox = ctk.CTkTextbox(q_box, height=160, font=ctk.CTkFont(family="Consolas", size=12))
        self.queue_textbox.pack(fill="both", expand=True, padx=14, pady=6)

        ctk.CTkButton(
            q_box, text="🧹 Очистить всю очередь печати (если зависла)", height=40,
            fg_color="#a93226", hover_color="#922b21", command=self._purge_print_queue
        ).pack(fill="x", padx=14, pady=(6, 14))

        return frame

    def refresh_status_only(self):
        printer = self.printer_var.get()
        st = PrintEngine.get_printer_status(printer)
        usb_list = USBPrinterProbe.query_usb_printers()

        lines = [
            f"Выбранный принтер : {printer or 'Не выбран'}",
            f"Статус Windows    : {st['status_text']}",
            f"Порт / Драйвер    : {st['port']}  |  {st['driver']}",
            f"Сканеров WIA      : {len(self.scanners)} ({', '.join(n for _, n in self.scanners) or 'не найдены'})",
            "-" * 64,
        ]
        if usb_list:
            for i, u in enumerate(usb_list, start=1):
                f = u["fields"]
                mdl = f.get("MDL", "Неизвестно")
                ser = f.get("SERN", f.get("SN", "-"))
                lpt = u["lpt_status"]
                lpt_txt = (
                    f"бумага={'НЕТ' if lpt['paper_empty'] else 'ОК'}, "
                    f"онлайн={'ДА' if lpt['online'] else 'НЕТ'}, "
                    f"ошибки={'НЕТ' if lpt['no_error'] else 'ЕСТЬ'}"
                ) if lpt else "занят или недоступен"
                lines.append(f"USB #{i}: {mdl} (S/N: {ser}) | Датчики: {lpt_txt}")
                if f.get("VSTATUS"):
                    lines.append(f"   VSTATUS: {f['VSTATUS']}")
        else:
            lines.append("USBPRINT напрямую не обнаружен (проверьте кабель и питание принтера).")

        self.diag_textbox.configure(state="normal")
        self.diag_textbox.delete("1.0", "end")
        self.diag_textbox.insert("1.0", "\n".join(lines))
        self.diag_textbox.configure(state="disabled")

        q_lines = []
        if st["jobs"]:
            for j in st["jobs"]:
                q_lines.append(f"[ID {j['id']}] {j['doc']} — {j['status']} (стр: {j['pages']})")
        else:
            q_lines.append("Очередь печати пуста.")
        self.queue_textbox.configure(state="normal")
        self.queue_textbox.delete("1.0", "end")
        self.queue_textbox.insert("1.0", "\n".join(q_lines))
        self.queue_textbox.configure(state="disabled")

    def _print_purge_page(self):
        printer = self.printer_var.get()
        if not printer:
            messagebox.showwarning("Нет принтера", "Принтер не выбран.")
            return
        self._set_busy(True, "Генерация и печать листа прочистки дюз...")

        def worker():
            try:
                sheet = generate_purge_sheet()
                PrintEngine.print_images(
                    printer_name=printer,
                    image_supplier=lambda _i: (sheet, (300, 300)),
                    total_pages=1,
                    doc_name="HP2320_Test_Purge_Sheet",
                    paper_label="A4",
                    color_mode="Цветная",
                    quality_mode="Высокое (Фото)",
                    fit_mode="Вписать целиком",
                    custom_devmode=self.custom_devmodes.get(printer),
                )
                self.after(0, lambda: self.set_status("Лист проверки дюз отправлен на печать", 1.0))
            except Exception as exc:
                self.after(0, lambda e=exc: messagebox.showerror("Ошибка", str(e)))
            finally:
                self.after(0, lambda: self._set_busy(False))

        threading.Thread(target=worker, daemon=True).start()

    def _print_windows_test_page(self):
        printer = self.printer_var.get()
        if not printer:
            return
        subprocess.Popen(["rundll32", "printui.dll,PrintUIEntry", "/k", "/n", printer])
        self.set_status("Отправлена пробная страница Windows")

    def _open_printer_properties(self):
        printer = self.printer_var.get()
        if not printer:
            return
        subprocess.Popen(["rundll32", "printui.dll,PrintUIEntry", "/p", "/n", printer])

    def _launch_hp_toolbox(self):
        exe = find_hp_toolbox_executable()
        if exe:
            subprocess.Popen([exe])
            self.set_status(f"Запущен: {Path(exe).name}")
        else:
            messagebox.showinfo(
                "Не найдено",
                "Локальный HP Toolbox на ПК не установлен — это нормально, "
                "если стоит чистый базовый драйвер Windows. Используйте наш встроенный тест дюз и свойства принтера!"
            )

    def _purge_print_queue(self):
        printer = self.printer_var.get()
        if not printer:
            return
        try:
            PrintEngine.purge_queue(printer)
            self.refresh_status_only()
            self.set_status("Очередь печати очищена")
        except Exception as exc:
            messagebox.showerror(
                "Не удалось очистить очередь",
                f"{exc}\n\nПодсказка: если Windows запретила очистку чужих заданий, "
                "запустите программу от имени Администратора."
            )

    # ------------------------------------------------------------------------
    # ВКЛАДКА 5: СПРАВКА ПО ДРАЙВЕРУ БЕЗ VPN
    # ------------------------------------------------------------------------
    def _build_help_tab(self, parent):
        box = ctk.CTkFrame(parent)
        box.grid_rowconfigure(0, weight=1)
        box.grid_columnconfigure(0, weight=1)

        txt = ctk.CTkTextbox(box, font=ctk.CTkFont(size=14), wrap="word")
        txt.grid(row=0, column=0, padx=16, pady=16, sticky="nsew")
        txt.insert(
            "1.0",
            "КАК ПОЛЬЗОВАТЬСЯ HP DESKJET 2320 ПОЛНОСТЬЮ БЕЗ VPN И HP SMART\n"
            "=================================================================\n\n"
            "1. Сам принтер HP DeskJet 2320 — чисто локальное USB-устройство.\n"
            "   Ему НЕ нужен интернет, облако или учётная запись HP.\n\n"
            "2. Если у вас стоял HP Smart — его можно смело удалить через\n"
            "   «Параметры → Приложения → Установленные приложения».\n\n"
            "3. Что нужно для работы этой программы:\n"
            "   • Подключите принтер USB-кабелем и включите питание.\n"
            "   • В Windows должен быть установлен обычный базовый драйвер\n"
            "     (Windows 10/11 почти всегда ставит его сама через Центр обновлений,\n"
            "      либо используется «Базовый драйвер HP DeskJet 2300 series»).\n"
            "   • Проверка: внизу слева в нашей программе в списке «Активный принтер»\n"
            "     должен отображаться ваш HP DeskJet 2300/2320 series, а во вкладке\n"
            "     «Сканирование» — сканер WIA.\n\n"
            "4. Про уровень чернил:\n"
            "   • Базовый драйвер Windows не всегда отдаёт проценты чернил по USB,\n"
            "     но о проблемах с картриджем сообщает мигание индикатора на самом\n"
            "     принтере и строка статуса во вкладке «Статус и уход».\n"
            "   • Для проверки качества печати и прочистки подсохших сопел\n"
            "     используйте кнопку «Распечатать тест дюз и лист прочистки CMYK».\n"
        )
        txt.configure(state="disabled")
        return box

    # ------------------------------------------------------------------------
    # ОБЩИЕ СЕРВИСНЫЕ МЕТОДЫ
    # ------------------------------------------------------------------------
    def refresh_devices(self):
        self.printers = PrintEngine.list_printers()
        if self.printers:
            self.printer_menu.configure(values=self.printers)
            current = self.printer_var.get()
            if current not in self.printers:
                self.printer_var.set(PrintEngine.pick_best_printer(self.printers))
        else:
            self.printer_menu.configure(values=["Нет принтеров"])
            self.printer_var.set("")

        self.scanners = ScannerEngine.list_scanners()
        if self.scanners:
            names = [n for _, n in self.scanners]
            self.scanner_menu.configure(values=names)
            if self.scanner_var.get() not in names:
                best = next((n for n in names if "2300" in n or "2320" in n or "hp" in n.lower()), names[0])
                self.scanner_var.set(best)
        else:
            self.scanner_menu.configure(values=["Сканер не найден"])
            self.scanner_var.set("Сканер не найден")

        self.refresh_status_only()
        self.set_status(
            f"Найдено принтеров: {len(self.printers)} | сканеров WIA: {len(self.scanners)}"
        )

    def _show_pil_in_label(self, pil_img: Image.Image, label: ctk.CTkLabel, attr_name: str):
        rgb = flatten_to_rgb(pil_img)
        max_w, max_h = 560, 560
        scale = min(max_w / rgb.width, max_h / rgb.height, 1.0)
        disp_w = max(1, int(rgb.width * scale))
        disp_h = max(1, int(rgb.height * scale))
        ctk_img = ctk.CTkImage(light_image=rgb, dark_image=rgb, size=(disp_w, disp_h))
        setattr(self, attr_name, ctk_img)
        label.configure(image=ctk_img, text="")

    def _set_busy(self, is_busy: bool, msg: str | None = None):
        self.busy = is_busy
        if msg:
            self.set_status(msg)


if __name__ == "__main__":
    app = HP2320App()
    app.mainloop()
