import os
import sys
import json
import time
import queue
import logging
import threading
import subprocess
import shutil
import tempfile
import re
import traceback
import shlex
import uuid
from datetime import datetime
from pathlib import Path
from dataclasses import dataclass
from typing import List, Dict, Optional, Tuple, Set
import logging.handlers
import tkinter as tk
from tkinter import ttk, filedialog, messagebox, simpledialog

CREATE_NO_WINDOW = 0x08000000 if sys.platform == "win32" else 0

try:
    import win32com.client
    import pythoncom
    HAS_PYWIN32 = True
except ImportError:
    HAS_PYWIN32 = False
    pythoncom = None


def resolve_android_base_path(folder_obj) -> str:
    if not folder_obj:
        return "/storage/emulated/0/Music"

    try:
        path_parts = extract_mtp_hierarchy_names(folder_obj)
        full_mtp_path = "/".join(path_parts)

        keywords = [
            "Dahili olarak paylaşılan depolama alanı", "Dahili paylaşılan depolama alanı",
            "Internal shared storage", "Dahili depolama", "Dahili Depolama", 
            "Internal storage", "Phone", "Telefon", "Internal Storage", "Dahili"
        ]
        
        relative_part = ""
        matched_kw = None
        for kw in keywords:
            if kw in full_mtp_path:
                matched_kw = kw
                relative_part = full_mtp_path.split(kw)[-1]
                break
        
        if not relative_part and len(path_parts) > 1:
            relative_part = "/".join(path_parts[-2:])
        
        if relative_part:
            clean_rel = relative_part.strip("/").strip("\\")
            if clean_rel:
                android_path = f"/storage/emulated/0/{clean_rel}"
                
                # ADB yolu ile MTP yolu uyumluluk uyarısı kontrolü
                if matched_kw and matched_kw in path_parts:
                    mtp_tail = "/".join(path_parts[path_parts.index(matched_kw) + 1:])
                else:
                    mtp_tail = "/".join(path_parts[-2:])
                    
                if mtp_tail and not android_path.endswith(mtp_tail):
                    logger.warning(f"MTP-ADB Yol Uyumsuzluk Uyarısı: MTP Sonu='{mtp_tail}', ADB Yolu='{android_path}'")
                
                return android_path

    except Exception as e:
        log_error_with_context("Android yol çözme uyarısı", {"error": str(e)})

    return "/storage/emulated/0/Music"

def extract_mtp_hierarchy_names(folder_obj) -> List[str]:
    """
    Seçilen MTP klasörünün sanal klasörler (Masaüstü, Bu Bilgisayar vb.) hariç
    gerçek cihaz ve alt dizin yol zincirini çıkarır.
    """
    path_list = []
    curr = folder_obj
    while curr is not None:
        title = ""
        if hasattr(curr, 'Title') and curr.Title:
            title = curr.Title
        elif hasattr(curr, 'Name') and curr.Name:
            title = curr.Name
        elif hasattr(curr, 'Self') and hasattr(curr.Self, 'Name'):
            title = curr.Self.Name

        if title:
            path_list.insert(0, title)

        parent = None
        if hasattr(curr, 'ParentFolder'):
            parent = curr.ParentFolder
        elif hasattr(curr, 'Parent'):
            parent = curr.Parent

        if parent == curr:
            break
        curr = parent

    # Windows Sanal Klasörlerini temizle (Masaüstü, Bu Bilgisayar vb.)
    virtual_folders = {
        "Masaüstü", "Desktop",
        "Bu Bilgisayar", "Bu bilgisayar", "Computer", "My Computer", "This PC"
    }
    filtered_path = [item for item in path_list if item not in virtual_folders]
    return filtered_path


def get_shell_item_size(item) -> int:
    """Shell/MTP FolderItem boyutunu mümkün olduğunca güvenilir okur."""
    if item is None:
        return -1

    def _positive_int(val) -> int:
        try:
            if val is None:
                return -1
            n = int(val)
            return n if n > 0 else -1
        except Exception:
            try:
                n = int(float(val))
                return n if n > 0 else -1
            except Exception:
                return -1

    try:
        n = _positive_int(item.Size)
        if n > 0:
            return n
    except Exception:
        pass

    for prop in (
        "System.Size",
        "Size",
        "size",
        "FileSize",
        "System.TotalFileSize",
    ):
        try:
            n = _positive_int(item.ExtendedProperty(prop))
            if n > 0:
                return n
        except Exception:
            continue

    try:
        parent = getattr(item, "Parent", None)
        if parent is not None:
            for col in (1, 2, 3, 4):
                try:
                    detail = parent.GetDetailsOf(item, col)
                    if not detail:
                        continue
                    t = str(detail).strip().replace("\u00a0", " ")
                    cleaned = t.replace(" ", "").replace(".", "").replace(",", "")
                    if cleaned.isdigit():
                        n = _positive_int(cleaned)
                        if n > 0:
                            return n
                    m = re.search(
                        r"([\d]+(?:[.,][\d]+)?)\s*(bayt|bytes?|KB|MB|GB|KiB|MiB|GiB)?",
                        t,
                        re.IGNORECASE,
                    )
                    if not m:
                        continue
                    num_s = m.group(1).replace(",", ".")
                    unit = (m.group(2) or "bytes").lower()
                    num = float(num_s)
                    mult = 1.0
                    if unit in ("kb", "kib"):
                        mult = 1024.0
                    elif unit in ("mb", "mib"):
                        mult = 1024.0 ** 2
                    elif unit in ("gb", "gib"):
                        mult = 1024.0 ** 3
                    n = _positive_int(num * mult)
                    if n > 0:
                        return n
                except Exception:
                    continue
    except Exception:
        pass

    return -1


class WindowsTaskbarProgress:
    """Windows görev çubuğu ilerleme göstergesi (ITaskbarList3)."""

    TBPF_NOPROGRESS = 0
    TBPF_INDETERMINATE = 1
    TBPF_NORMAL = 2
    TBPF_ERROR = 4
    TBPF_PAUSED = 8

    def __init__(self):
        self._hwnd = 0
        self._obj = None
        self._set_value = None
        self._set_state = None
        self.enabled = False

    @staticmethod
    def _make_guid(guid_str: str):
        import uuid
        from ctypes import Structure, c_ubyte
        from ctypes.wintypes import DWORD, WORD

        class GUID(Structure):
            _fields_ = [
                ("Data1", DWORD),
                ("Data2", WORD),
                ("Data3", WORD),
                ("Data4", c_ubyte * 8),
            ]

        u = uuid.UUID(guid_str)
        g = GUID()
        g.Data1 = u.time_low
        g.Data2 = u.time_mid
        g.Data3 = u.time_hi_version
        for i, b in enumerate(u.bytes[8:]):
            g.Data4[i] = b
        return g

    def bind(self, root: tk.Tk) -> None:
        if sys.platform != "win32":
            return
        try:
            import ctypes
            from ctypes import (
                POINTER, c_void_p, c_int, c_ulonglong, byref, cast, CFUNCTYPE, HRESULT
            )
            from ctypes.wintypes import HWND

            root.update_idletasks()
            hwnd = int(root.winfo_id())
            # Tk alt penceresinden üst düzey HWND'ye çık
            user32 = ctypes.windll.user32
            ancestor = user32.GetAncestor(hwnd, 2)  # GA_ROOT
            if ancestor:
                hwnd = int(ancestor)

            ole32 = ctypes.windll.ole32
            try:
                ole32.CoInitialize(None)
            except Exception:
                pass

            clsid = self._make_guid("56FDF344-FD6D-11d0-958A-006097C9A090")
            iid = self._make_guid("EA1AFB91-9E28-4B86-90E9-9E9F8A5EEFAF")
            ptr = c_void_p()
            hr = ole32.CoCreateInstance(
                byref(clsid), None, 1, byref(iid), byref(ptr)
            )
            if hr != 0 or not ptr:
                return

            self._obj = ptr
            vtbl_ptr = cast(ptr, POINTER(c_void_p))[0]
            vtbl = cast(vtbl_ptr, POINTER(c_void_p * 16))[0]

            HrInit = CFUNCTYPE(HRESULT, c_void_p)(vtbl[3])
            HrInit(ptr)

            self._set_value = CFUNCTYPE(
                HRESULT, c_void_p, HWND, c_ulonglong, c_ulonglong
            )(vtbl[9])
            self._set_state = CFUNCTYPE(
                HRESULT, c_void_p, HWND, c_int
            )(vtbl[10])
            self._hwnd = hwnd
            self.enabled = True
            logger.debug("Windows görev çubuğu ilerleme aktif")
        except Exception as e:
            logger.debug(f"Görev çubuğu ilerleme kullanılamıyor: {e}")
            self.enabled = False

    def set_progress(self, value: float, maximum: float = 100.0) -> None:
        if not self.enabled or not self._set_value or not self._set_state:
            return
        try:
            total = max(1, int(round(maximum)))
            completed = max(0, min(int(round(value)), total))
            self._set_state(self._obj, self._hwnd, self.TBPF_NORMAL)
            self._set_value(self._obj, self._hwnd, completed, total)
        except Exception:
            pass

    def set_error(self) -> None:
        if not self.enabled or not self._set_state:
            return
        try:
            self._set_state(self._obj, self._hwnd, self.TBPF_ERROR)
        except Exception:
            pass

    def clear(self) -> None:
        if not self.enabled or not self._set_state:
            return
        try:
            self._set_state(self._obj, self._hwnd, self.TBPF_NOPROGRESS)
        except Exception:
            pass

APP_NAME = "MusicArchiveSync"

# Windows MTP: ADB ile telefon FS değişince Explorer ilk erişimde ~2–3 dk sürebilir
# messagebox satır kırmayı zayıf yapar; dialog içinde Text widget kullanılır.
MTP_EXPLORER_NOTE = (
    "📌 WINDOWS EXPLORER NOTU:\n"
    "Telefonda MTP (Dosya aktarımı) açık olarak bilgisayara bağlıyken, ADB (USB hata ayıklaması açık) bağlantısı kullanılarak telefondaki dosyaların "
    "üzerine yazma veya dosya silme işlemi yapılırsa, Windows Explorer'da "
    "«Bilgisayarım → Telefon» yolunun yeniden açılması ilk seferde yaklaşık 2–5 dakika sürebilir.\n"
    "Bu gecikmenin yaşanmaması için ADB ile işlem yapılacaksa telefonda MTP (Dosya aktarımı) kapalı olması önerilir.\n"
    "Bu durum, Windows'un MTP cihazındaki dosya ve klasör yapısını yeniden taramasından kaynaklanır"
    " ve genellikle aynı USB bağlantısında ilk erişimde görülür.\n"
    "İlk tarama tamamlandıktan sonra aynı bağlantı üzerinden yapılan sonraki erişimler "
    "genellikle normal hızda gerçekleşir.\n"
    "Beklemek istemezseniz USB kablosunu bir kez çıkarıp yeniden takınız, "
    "MTP bağlantısının Windows tarafından yeniden oluşturulmasını sağlayabilir."
)

MTP_EXPLORER_NOTE_SHORT = (
    "📌 Not: Telefonda silme/üzerine yazma sonrası Explorer'da "
    "«Bilgisayarım → Telefon» erişim ~2–5 dk sürebilir (aynı bağlantıda "
    "genelde ilk erişimde). İsterseniz USB'yi bir kez söküp takın."
)


def quote_path(path: str) -> str:
    """Shell'de güvenli kullanım için path'i quote eder"""
    return shlex.quote(path) if hasattr(shlex, 'quote') else f'"{path}"'


def get_base_dir() -> Path:
    if getattr(sys, 'frozen', False):
        return Path(sys.executable).parent
    else:
        return Path(__file__).resolve().parent


def get_app_dir() -> Path:
    local_app_data = os.environ.get('LOCALAPPDATA')
    if not local_app_data:
        local_app_data = os.path.expanduser('~\\AppData\\Local')
    
    app_dir = Path(local_app_data) / APP_NAME
    app_dir.mkdir(parents=True, exist_ok=True)
    return app_dir


BASE_DIR = get_base_dir()
APP_DIR = get_app_dir()
CONFIG_FILE = APP_DIR / "app_config.json"
LOG_FILE = APP_DIR / "music_archive_sync.log"


def setup_logger() -> logging.Logger:
    logger = logging.getLogger("MusicArchiveSync")
    logger.setLevel(logging.WARNING)
    logger.propagate = False
    
    if not logger.handlers:
        formatter = logging.Formatter('%(asctime)s - %(levelname)s - %(message)s')
        
        file_handler = logging.handlers.RotatingFileHandler(
            LOG_FILE, 
            maxBytes=5 * 1024 * 1024, 
            backupCount=5, 
            encoding="utf-8"
        )
        file_handler.setFormatter(formatter)
        logger.addHandler(file_handler)
        
        if not getattr(sys, 'frozen', False):
            console_handler = logging.StreamHandler(sys.stdout)
            console_handler.setFormatter(formatter)
            logger.addHandler(console_handler)
            
    return logger


logger = setup_logger()


def set_logger_level(verbose: bool):
    """Logger seviyesini ayarlar"""
    if verbose:
        logger.setLevel(logging.DEBUG)
        logger.info("🔍 Detaylı loglama modu aktif")
    else:
        logger.setLevel(logging.WARNING)
        logger.info("🔍 Normal loglama modu aktif")


def log_error_with_context(error_msg: str, context: dict = None, log_level: str = "error"):
    """
    Hata mesajını context ile birlikte loglar
    
    Args:
        error_msg: Hata mesajı
        context: Context bilgileri (dict)
        log_level: "error", "warning", "info", "debug"
    """
    if context:
        context_str = " - Context: " + ", ".join(f"{k}={v}" for k, v in context.items())
    else:
        context_str = ""
    
    full_msg = f"{error_msg}{context_str}"
    
    if log_level == "error":
        logger.error(full_msg)
        logger.error(traceback.format_exc())
    elif log_level == "warning":
        logger.warning(full_msg)
        if context and context.get("include_traceback", False):
            logger.warning(traceback.format_exc())
    elif log_level == "info":
        logger.info(full_msg)
    elif log_level == "debug":
        logger.debug(full_msg)
    else:
        logger.error(full_msg)


class SyncReportManager:
    def __init__(self):
        # Geriye uyumluluk: transfers = kopya + güncelleme birleşik görünüm istemeyen yerler için
        self.transfers = []
        self.copies = []       # yeni / numaralı kopya
        self.updates = []      # aynı ad, üzerine yazma (güncelle)
        self.deletions = []
        self.skipped_count = 0
        self.total_bytes = 0.0

    def _entry(self, target_name: str, file_name: str, file_size_bytes: int = 0) -> str:
        if file_size_bytes and file_size_bytes > 0:
            size_mb = file_size_bytes / (1024 * 1024)
            return f"• [{target_name}] : {file_name} ({size_mb:.2f} MB)"
        return f"• [{target_name}] : {file_name}"

    def log_transfer(self, target_name: str, file_name: str, file_size_bytes: int, action: str = "yeni"):
        """
        action: 'yeni' | 'numaralı' | 'güncelle'
        Güncelleme ayrı listede; yeni/numaralı kopya listesinde.
        """
        entry = self._entry(target_name, file_name, file_size_bytes)
        size_mb = max(0.0, file_size_bytes / (1024 * 1024)) if file_size_bytes else 0.0
        self.total_bytes += size_mb
        self.transfers.append(entry)
        if action == "güncelle":
            self.updates.append(entry)
        else:
            # yeni veya numaralı → kopyalama
            self.copies.append(entry)

    def log_skip(self):
        self.skipped_count += 1

    def log_delete(self, target_name: str, file_name: str):
        entry = f"• [{target_name}] : {file_name}"
        self.deletions.append(entry)

    @staticmethod
    def _cleanup_old_sync_reports(keep_path: Optional[str] = None):
        """
        Temp klasöründeki eski MusicSync_*_SyncRaporu.txt dosyalarını siler.
        Yalnızca son oluşturulan rapor kalsın diye yeni rapordan önce çağrılır.
        keep_path verilirse o dosya silinmez (yeni rapor).
        """
        try:
            temp_dir = Path(tempfile.gettempdir())
            for old in temp_dir.glob("MusicSync_*_SyncRaporu.txt"):
                try:
                    if keep_path and Path(old).resolve() == Path(keep_path).resolve():
                        continue
                    old.unlink(missing_ok=True)
                    logger.debug(f"🧹 Eski sync raporu silindi: {old}")
                except Exception as e:
                    logger.debug(f"Eski rapor silinemedi ({old}): {e}")
        except Exception as e:
            logger.debug(f"Sync rapor temizliği atlandı: {e}")

    def open_temp_report(self, success_count: int, error_count: int, was_cancelled: bool):
        now = datetime.now().strftime("%d.%m.%Y - %H:%M:%S")

        report_content = "==================================================\n"
        report_content += "        MÜZİK ARŞİV SENKRONİZASYON RAPORU\n"
        report_content += f"Tarih: {now}\n"
        report_content += "==================================================\n"

        if was_cancelled:
            report_content += "⚠️ İŞLEM KULLANICI TARAFINDAN İPTAL EDİLDİ!\n"

        report_content += "ÖZET BİLGİ:\n"
        report_content += f"- Kopyalanan : {len(self.copies)}\n"
        report_content += f"- Güncellenen : {len(self.updates)}\n"
        report_content += f"- Silinen : {len(self.deletions)}\n"
        report_content += f"- Başarısız / Hatalı : {error_count}\n"
        report_content += f"- Toplam Aktarılan Veri: {self.total_bytes:.2f} MB\n"
        report_content += "==================================================\n"

        report_content += "[KOPYALANAN DOSYALAR] (yeni / numaralı)\n"
        if self.copies:
            for item in self.copies:
                report_content += f"{item}\n"
        else:
            report_content += "Kopyalanan dosya olmadı.\n"

        report_content += "[GÜNCELLENEN DOSYALAR] (aynı ad, üzerine yazıldı)\n"
        if self.updates:
            for item in self.updates:
                report_content += f"{item}\n"
        else:
            report_content += "Güncellenen dosya olmadı.\n"

        report_content += "[SİLİNEN DOSYALAR]\n"
        if self.deletions:
            for item in self.deletions:
                report_content += f"{item}\n"
        else:
            report_content += "Silinen dosya olmadı.\n"

        report_content += "==================================================\n"

        try:
            # Önce eski raporları temizle (yalnızca son rapor kalsın)
            self._cleanup_old_sync_reports()

            with tempfile.NamedTemporaryFile(
                mode="w",
                delete=False,
                suffix="_SyncRaporu.txt",
                encoding="utf-8",
                prefix="MusicSync_"
            ) as temp_file:
                temp_file.write(report_content)
                temp_path = temp_file.name

            if sys.platform == "win32":
                os.startfile(temp_path)
            elif sys.platform == "darwin":
                subprocess.run(["open", temp_path])
            else:
                subprocess.run(["xdg-open", temp_path])
        except Exception as e:
            log_error_with_context("Rapor dosyası açılırken hata oluştu", {"error": str(e)})


_CACHED_ADB_PATH = None
_TEMP_ADB_DIR = None

def find_adb() -> Optional[str]:
    global _CACHED_ADB_PATH, _TEMP_ADB_DIR
    
    if _CACHED_ADB_PATH and Path(_CACHED_ADB_PATH).is_file():
        return _CACHED_ADB_PATH

    if getattr(sys, 'frozen', False):
        import atexit
        
        _TEMP_ADB_DIR = Path(tempfile.gettempdir()) / "MusicArchiveSync_ADB"
        _TEMP_ADB_DIR.mkdir(parents=True, exist_ok=True)
        
        adb_files = ['adb.exe', 'AdbWinApi.dll', 'AdbWinUsbApi.dll']
        all_extracted = True
        
        for filename in adb_files:
            source_path = Path(sys._MEIPASS) / 'tools' / filename
            target_path = _TEMP_ADB_DIR / filename
            
            if source_path.exists():
                try:
                    if not target_path.exists():
                        shutil.copy2(source_path, target_path)
                        logger.info(f"✅ ADB dosyası çıkarıldı: {filename}")
                except Exception as e:
                    logger.error(f"❌ ADB dosyası çıkarılamadı: {filename} - {e}")
                    all_extracted = False
            else:
                logger.error(f"❌ ADB dosyası EXE içinde bulunamadı: {filename}")
                all_extracted = False
        
        def cleanup_temp_adb():
            try:
                if _TEMP_ADB_DIR and _TEMP_ADB_DIR.exists():
                    shutil.rmtree(_TEMP_ADB_DIR, ignore_errors=True)
                    logger.info("🧹 Geçici ADB klasörü temizlendi")
            except Exception as e:
                logger.warning(f"Temizlik hatası: {e}")
        
        atexit.register(cleanup_temp_adb)
        
        adb_path = _TEMP_ADB_DIR / 'adb.exe'
        if all_extracted and adb_path.is_file():
            _CACHED_ADB_PATH = str(adb_path)
            logger.info(f"📁 ADB yolu: {_CACHED_ADB_PATH}")
            return _CACHED_ADB_PATH
        else:
            logger.error("❌ ADB dosyaları başarıyla çıkarılamadı!")
            return None
    
    possible_paths = [
        BASE_DIR / "tools" / "adb.exe",
        BASE_DIR / "tools" / "platform-tools" / "adb.exe",
        BASE_DIR / "adb.exe"
    ]

    for path in possible_paths:
        if path.is_file():
            _CACHED_ADB_PATH = str(path)
            logger.info(f"📁 Geliştirme ortamı ADB yolu: {_CACHED_ADB_PATH}")
            return _CACHED_ADB_PATH

    system_adb = shutil.which("adb")
    if system_adb and Path(system_adb).is_file():
        _CACHED_ADB_PATH = system_adb
        logger.info(f"📁 Sistem ADB yolu: {_CACHED_ADB_PATH}")
        return _CACHED_ADB_PATH

    return None


def get_adb_device() -> Optional[str]:
    adb_path = find_adb()
    if not adb_path:
        return None
    
    try:
        result = subprocess.run(
            [adb_path, 'devices'], 
            capture_output=True, 
            text=True, 
            encoding='utf-8',
            timeout=8,
            creationflags=CREATE_NO_WINDOW
        )
        if result.returncode != 0:
            return None

        lines = result.stdout.strip().splitlines()
        if len(lines) <= 1:
            return None

        for line in lines[1:]:
            parts = line.strip().split()
            if len(parts) >= 2 and parts[1] == "device":
                return parts[0]
        return None
    except subprocess.TimeoutExpired:
        logger.warning("ADB devices komutu zaman aşımına uğradı")
        return None
    except Exception as e:
        log_error_with_context("get_adb_device hatası", {"error": str(e)})
        return None


def wait_for_adb_device(timeout: int = 15) -> Optional[str]:
    """ADB cihazının bağlanmasını bekler"""
    start_time = time.time()
    while time.time() - start_time < timeout:
        device = get_adb_device()
        if device:
            logger.info(f"✅ ADB cihazı bağlandı: {device}")
            return device
        time.sleep(1.0)
    logger.warning(f"⚠️ {timeout} saniye beklenmesine rağmen ADB cihazı bağlanmadı!")
    return None


def restart_adb_server_smart() -> bool:
    adb_path = find_adb()
    if not adb_path:
        return False

    try:
        subprocess.run([adb_path, "kill-server"], capture_output=True, text=True, encoding='utf-8', timeout=10, creationflags=CREATE_NO_WINDOW)
        time.sleep(2.0)
        subprocess.run([adb_path, "start-server"], capture_output=True, text=True, encoding='utf-8', timeout=10, creationflags=CREATE_NO_WINDOW)
        time.sleep(2.0)

        if get_adb_device():
            return True

        time.sleep(5.0)
        return get_adb_device() is not None

    except Exception as e:
        log_error_with_context("restart_adb_server_smart hatası", {"error": str(e)})
        return False


def start_adb_server() -> bool:
    adb_path = find_adb()
    if not adb_path:
        return False
    try:
        subprocess.run([adb_path, "start-server"], capture_output=True, text=True, encoding='utf-8', timeout=15, creationflags=CREATE_NO_WINDOW)
        time.sleep(2)
        res = subprocess.run([adb_path, "version"], capture_output=True, text=True, encoding='utf-8', timeout=5, creationflags=CREATE_NO_WINDOW)
        return res.returncode == 0
    except subprocess.TimeoutExpired:
        logger.error("ADB start-server zaman aşımına uğradı!")
        return False
    except Exception as e:
        log_error_with_context("start_adb_server hatası", {"error": str(e)})
        return False


def check_adb() -> Tuple[bool, str]:
    adb_path = find_adb()
    if not adb_path:
        return False, f"ADB bulunamadı! Lütfen adb.exe dosyasını '{BASE_DIR}\\tools\\' klasörüne koyun."
    
    try:
        start_adb_server()
        result = subprocess.run(
            [adb_path, 'devices'], 
            capture_output=True, 
            text=True, 
            encoding='utf-8',
            timeout=8,
            creationflags=CREATE_NO_WINDOW
        )
        if result.returncode != 0:
            return False, "ADB cihaz listesi alınamadı."

        lines = [line.strip() for line in result.stdout.strip().splitlines() if line.strip()]
        for line in lines[1:]:
            parts = line.split()
            if len(parts) >= 2:
                if parts[1] == "device":
                    return True, f"ADB Hazır: {parts[0]}"
                elif parts[1] == "unauthorized":
                    return False, "Cihaz yetkisiz (Telefon ekranından ADB izni verin)!"
        
        return False, "Bağlı ADB cihazı bulunamadı veya cihaz hazır değil!"
    except subprocess.TimeoutExpired:
        logger.warning("ADB devices kontrolü zaman aşımına uğradı")
        return False, "ADB zaman aşımı! Lütfen telefonu kontrol edin."
    except Exception as e:
        log_error_with_context("check_adb hatası", {"error": str(e)})
        return False, f"ADB Hatası: {str(e)}"


def is_critical_adb_error(err_msg: str) -> bool:
    err_lower = str(err_msg).lower()
    critical_keywords = [
        "device offline", "device not found", "no devices/emulators found",
        "closed", "unauthorized", "transport", "connection reset", "dondu"
    ]
    return any(kw in err_lower for kw in critical_keywords)


def get_android_file_size(adb_path: str, remote_file_path: str, serial: Optional[str] = None, fast_mode: bool = False) -> int:
    """
    Android dosya boyutunu alır - GELİŞTİRİLDİ
    1. stat -c %s (en güvenilir)
    2. stat -c %s (busybox)
    3. ls -l (dikkatli parse)
    """
    try:
        cmd_base = [adb_path]
        if serial:
            cmd_base.extend(["-s", serial])

        # 1. stat -c %s (en güvenilir)
        cmd_stat = cmd_base + ['shell', f'stat -c %s {quote_path(remote_file_path)} 2>/dev/null']
        result_stat = subprocess.run(cmd_stat, capture_output=True, text=True, encoding='utf-8', timeout=3, creationflags=CREATE_NO_WINDOW)
        if result_stat.returncode == 0 and result_stat.stdout.strip().isdigit():
            return int(result_stat.stdout.strip())

        # 2. stat -c %s (busybox versiyonu)
        cmd_stat_busybox = cmd_base + ['shell', f'stat -c %s {quote_path(remote_file_path)} 2>/dev/null || stat -c %s {quote_path(remote_file_path)}']
        result_stat_busybox = subprocess.run(cmd_stat_busybox, capture_output=True, text=True, encoding='utf-8', timeout=3, creationflags=CREATE_NO_WINDOW)
        if result_stat_busybox.returncode == 0 and result_stat_busybox.stdout.strip().isdigit():
            return int(result_stat_busybox.stdout.strip())

        # 3. ls -l (dikkatli parse)
        if not fast_mode:
            cmd_ls = cmd_base + ['shell', f'ls -l {quote_path(remote_file_path)} 2>/dev/null']
            result_ls = subprocess.run(cmd_ls, capture_output=True, text=True, encoding='utf-8', timeout=3, creationflags=CREATE_NO_WINDOW)
            if result_ls.returncode == 0 and result_ls.stdout.strip():
                parts = result_ls.stdout.strip().split()
                # ls -l: -rw-rw---- 1 root sdcard_rw 127000000 2024-01-01 12:00 filename
                if len(parts) >= 5:
                    size_str = parts[4]  # 5. sütun
                    if size_str.isdigit() and int(size_str) > 0:
                        return int(size_str)

    except Exception as e:
        logger.warning(f"Android dosya boyutu sorgulanamadı ({remote_file_path}): {e}")
    
    return -1


def format_file_size(size_bytes: int) -> str:
    """Dosya boyutunu okunabilir formata çevirir"""
    if size_bytes <= 0:
        return ""
    
    if size_bytes >= 1024 * 1024 * 1024:
        return f"{size_bytes / (1024 * 1024 * 1024):.2f} GB"
    elif size_bytes >= 1024 * 1024:
        return f"{size_bytes / (1024 * 1024):.2f} MB"
    elif size_bytes >= 1024:
        return f"{size_bytes / 1024:.2f} KB"
    else:
        return f"{size_bytes} B"


def calculate_tolerance(expected_size: int) -> int:
    """
    Dosya boyutuna göre dinamik tolerans hesaplar
    
    Args:
        expected_size: Beklenen dosya boyutu (byte)
    
    Returns:
        Tolerans değeri (byte)
    """
    if expected_size <= 0:
        return 1
    
    MIN_TOLERANCE = 1024
    
    if expected_size < 100 * 1024 * 1024:  # 100 MB
        return max(MIN_TOLERANCE, int(expected_size * 0.001))
    elif expected_size < 1024 * 1024 * 1024:  # 1 GB
        return max(MIN_TOLERANCE, int(expected_size * 0.0005))
    else:
        return max(MIN_TOLERANCE, int(expected_size * 0.0001))


def calculate_stall_timeout(expected_size: int, current_progress: float = 0.0) -> int:
    """
    Dosya boyutuna ve ilerleme durumuna göre dinamik donma kontrolü süresi hesaplar
    
    Args:
        expected_size: Beklenen dosya boyutu (byte)
        current_progress: Mevcut ilerleme (0-1 arası)
    
    Returns:
        Bekleme süresi (saniye)
    """
    if expected_size <= 0:
        return 15
    
    size_mb = expected_size / (1024 * 1024)
    
    if size_mb < 10:
        base_timeout = 8
    elif size_mb < 50:
        base_timeout = 12
    elif size_mb < 100:
        base_timeout = 15
    elif size_mb < 500:
        base_timeout = 20
    elif size_mb < 1024:
        base_timeout = 30
    else:
        base_timeout = 45
    
    if current_progress > 0.9:
        return max(10, base_timeout // 2)
    elif current_progress > 0.5:
        return base_timeout
    else:
        return base_timeout + 10


def refresh_media_store(adb_path: str, file_path: str, serial: Optional[str] = None) -> bool:
    """Telefonun medya veritabanını güncellemek için ADB broadcast gönderir"""
    try:
        cmd_base = [adb_path]
        if serial:
            cmd_base.extend(["-s", serial])
        
        cmd = cmd_base + ['shell', 'am', 'broadcast', '-a', 'android.intent.action.MEDIA_SCANNER_SCAN_FILE', '-d', f'file://{file_path}']
        result = subprocess.run(cmd, capture_output=True, text=True, encoding='utf-8', timeout=15, creationflags=CREATE_NO_WINDOW)
        
        if result.returncode == 0:
            logger.info(f"Medya veritabanı güncellendi: {file_path}")
            return True
        
        content_cmd = cmd_base + ['shell', f'content insert --uri content://media/external/file --bind _data:s:{quote_path(file_path)} 2>/dev/null || echo "error"']
        content_result = subprocess.run(content_cmd, capture_output=True, text=True, encoding='utf-8', timeout=15, creationflags=CREATE_NO_WINDOW)
        
        if content_result.returncode == 0 and "error" not in content_result.stdout:
            logger.info(f"Content insert başarılı: {file_path}")
            return True
        
        try:
            insert_cmd = cmd_base + ['shell', 
                f'content insert --uri content://media/external/files/media --bind _data:s:{quote_path(file_path)} 2>/dev/null || echo "error"']
            insert_result = subprocess.run(insert_cmd, capture_output=True, text=True, encoding='utf-8', timeout=10, creationflags=CREATE_NO_WINDOW)
            if insert_result.returncode == 0 and "error" not in insert_result.stdout:
                logger.info(f"MediaProvider insert başarılı: {file_path}")
                return True
        except:
            pass
        
        logger.debug(f"Medya güncelleme alternatifleri deneniyor...")
        return False
        
    except subprocess.TimeoutExpired:
        logger.warning(f"Medya taraması zaman aşımı: {file_path}")
        return False
    except Exception as e:
        log_error_with_context("Medya veritabanı güncellenirken hata", {"error": str(e)})
        return False


def refresh_media_store_directory(adb_path: str, directory_path: str, serial: Optional[str] = None) -> bool:
    """Telefonun medya veritabanında bir dizini taratır"""
    try:
        cmd_base = [adb_path]
        if serial:
            cmd_base.extend(["-s", serial])
        
        cmd = cmd_base + ['shell', 'am', 'broadcast', '-a', 'android.intent.action.MEDIA_SCANNER_SCAN_DIR', '-d', f'file://{directory_path}']
        result = subprocess.run(cmd, capture_output=True, text=True, encoding='utf-8', timeout=30, creationflags=CREATE_NO_WINDOW)
        
        if result.returncode == 0:
            logger.info(f"Medya veritabanı dizini güncellendi: {directory_path}")
            return True
        
        logger.info(f"Dizin taranıyor (alternatif - modern Android): {directory_path}")
        
        find_cmd = cmd_base + ['shell', f'find {quote_path(directory_path)} -maxdepth 2 -type f \\( -name "*.mp3" -o -name "*.flac" -o -name "*.wav" -o -name "*.m4a" \\) 2>/dev/null | head -3']
        result = subprocess.run(find_cmd, capture_output=True, text=True, encoding='utf-8', timeout=15, creationflags=CREATE_NO_WINDOW)
        
        if result.returncode == 0 and result.stdout.strip():
            count = 0
            for file_path in result.stdout.strip().splitlines():
                file_path = file_path.strip()
                if file_path:
                    refresh_media_store(adb_path, file_path, serial)
                    count += 1
                    time.sleep(0.3)
            logger.info(f"Alternatif medya taraması: {count} dosya güncellendi")
            return True
        
        logger.warning(f"Dizin medya taraması başarısız: {directory_path}")
        return False
        
    except subprocess.TimeoutExpired:
        logger.warning(f"Dizin medya taraması zaman aşımı: {directory_path}")
        return False
    except Exception as e:
        log_error_with_context("Dizin medya taraması hatası", {"error": str(e)})
        return False


def get_android_base_path() -> str:
    """ADB ile telefonun depolama yolunu bulur"""
    adb_path = find_adb()
    if not adb_path:
        return "/storage/emulated/0"
    
    serial = get_adb_device()
    if not serial:
        return "/storage/emulated/0"
    
    try:
        cmd_base = [adb_path, "-s", serial]
        
        cmd = cmd_base + ['shell', 'ls', '/storage/emulated/0']
        result = subprocess.run(cmd, capture_output=True, text=True, encoding='utf-8', timeout=5, creationflags=CREATE_NO_WINDOW)
        if result.returncode == 0 and result.stdout.strip():
            return "/storage/emulated/0"
        
        cmd = cmd_base + ['shell', 'ls', '/sdcard']
        result = subprocess.run(cmd, capture_output=True, text=True, encoding='utf-8', timeout=5, creationflags=CREATE_NO_WINDOW)
        if result.returncode == 0 and result.stdout.strip():
            return "/sdcard"
        
        cmd = cmd_base + ['shell', 'ls', '/storage/self/primary']
        result = subprocess.run(cmd, capture_output=True, text=True, encoding='utf-8', timeout=5, creationflags=CREATE_NO_WINDOW)
        if result.returncode == 0 and result.stdout.strip():
            return "/storage/self/primary"
            
    except Exception as e:
        log_error_with_context("Android depolama yolu bulunamadı", {"error": str(e)})
    
    return "/storage/emulated/0"


def get_android_directories_with_adb(base_path: str) -> List[str]:
    """ADB ile Android cihazdaki alt dizinleri listeler"""
    adb_path = find_adb()
    if not adb_path:
        return []
    
    serial = get_adb_device()
    if not serial:
        return []
    
    try:
        cmd_base = [adb_path, "-s", serial]
        
        test_cmd = cmd_base + ['shell', f'test -d {quote_path(base_path)} && echo "exists" || echo "notexists"']
        test_result = subprocess.run(test_cmd, capture_output=True, text=True, encoding='utf-8', timeout=5, creationflags=CREATE_NO_WINDOW)
        
        if "notexists" in test_result.stdout:
            logger.warning(f"⚠️ Klasör mevcut değil: {base_path}")
            return []
        
        ls_cmd = cmd_base + ['shell', f'ls -F {quote_path(base_path)} 2>/dev/null || echo ""']
        result = subprocess.run(ls_cmd, capture_output=True, text=True, encoding='utf-8', errors='replace', timeout=10, creationflags=CREATE_NO_WINDOW)
        
        if result.returncode == 0 and result.stdout.strip():
            directories = []
            for line in result.stdout.strip().splitlines():
                line = line.strip()
                if not line:
                    continue
                if line.endswith('/'):
                    dir_name = line[:-1]
                    if dir_name and dir_name not in ('.', '..') and not dir_name.startswith('.'):
                        directories.append(dir_name)
            
            if directories:
                directories.sort(key=lambda x: x.lower())
                logger.info(f"📁 {len(directories)} klasör bulundu: {directories}")
                return directories
        
        find_cmd = cmd_base + ['shell', f'find {quote_path(base_path)} -maxdepth 1 -type d 2>/dev/null | tail -n +2 || echo ""']
        result = subprocess.run(find_cmd, capture_output=True, text=True, encoding='utf-8', errors='replace', timeout=10, creationflags=CREATE_NO_WINDOW)
        
        if result.returncode == 0 and result.stdout.strip():
            directories = []
            for line in result.stdout.strip().splitlines():
                line = line.strip()
                if not line:
                    continue
                dir_name = os.path.basename(line)
                if dir_name and dir_name not in ('.', '..'):
                    directories.append(dir_name)
            
            if directories:
                directories.sort(key=lambda x: x.lower())
                logger.info(f"📁 find ile {len(directories)} klasör bulundu")
                return directories
        
        logger.warning(f"⚠️ {base_path} klasöründe hiç klasör bulunamadı!")
        return []
        
    except subprocess.TimeoutExpired:
        log_error_with_context(f"Dizin listeleme zaman aşımı: {base_path}")
        return []
    except Exception as e:
        log_error_with_context(f"Dizin listeleme hatası: {base_path}", {"error": str(e)})
        return []


def list_android_directories(base_path: str) -> List[Tuple[str, bool]]:
    """ADB ile Android cihazdaki alt dizinleri listeler"""
    directories = get_android_directories_with_adb(base_path)
    return [(name, True) for name in directories]


def test_android_path(path: str) -> bool:
    """Android cihazda bir yolun var olup olmadığını kontrol eder"""
    adb_path = find_adb()
    if not adb_path:
        return False
    
    serial = get_adb_device()
    if not serial:
        return False
    
    try:
        cmd_base = [adb_path, "-s", serial]
        cmd = cmd_base + ['shell', f'test -d {quote_path(path)} && echo "exists" || echo "notexists"']
        result = subprocess.run(cmd, capture_output=True, text=True, encoding='utf-8', timeout=5, creationflags=CREATE_NO_WINDOW)
        return "exists" in result.stdout
    except Exception:
        return False


def find_android_music_path() -> str:
    """Android cihazda Music klasörünü bulmaya çalışır"""
    base_path = get_android_base_path()
    
    possible_paths = [
        f"{base_path}/Music",
        f"{base_path}/Download/Music",
        f"{base_path}/media/Music",
        f"{base_path}/Music/Download",
        f"{base_path}/Müzik",
        "/storage/emulated/0/Music",
        "/storage/emulated/0/Download/Music",
        "/sdcard/Music",
        "/sdcard/Download/Music",
    ]
    
    for path in possible_paths:
        if test_android_path(path):
            logger.info(f"Müzik klasörü bulundu: {path}")
            return path
    
    logger.warning(f"Müzik klasörü bulunamadı, varsayılan: {base_path}")
    return base_path


def is_android_path(path: str) -> bool:
    """Bir yolun Android telefon yolu olup olmadığını kontrol eder"""
    if not path:
        return False
    if path.startswith('/'):
        return True
    if '/storage/' in path:
        return True
    if '/sdcard/' in path:
        return True
    return False


def is_special_source_path(path: str) -> bool:
    """ADB / MTP gibi özel etiketli yollar (yerel FS kontrolü yapılmaz)."""
    if not path:
        return False
    p = path.strip()
    if p.startswith("[ADB]") or p.startswith("[MTP]"):
        return True
    if p.startswith("📱"):
        return True
    return False


def is_local_path_available(path: str) -> bool:
    """
    Yerel/USB klasör yolu gerçekten erişilebilir mi?
    Takılı olmayan USB, silinmiş klasör vb. için False döner.
    ADB/MTP etiketleri için True (ayrı mekanizma).
    """
    if not path or not str(path).strip():
        return False
    p = str(path).strip()
    if is_special_source_path(p) or is_android_path(p):
        return True
    try:
        return Path(p).exists()
    except Exception:
        return False


def is_adb_device_available() -> bool:
    """Bağlı ve yetkili ADB cihazı var mı? (sessiz kontrol)"""
    try:
        return get_adb_device() is not None
    except Exception:
        return False


def is_mtp_path_available(path_list: List[str]) -> bool:
    """
    Kayıtlı MTP klasör zinciri şu an çözülebiliyor mu?
    Telefon USB'de yoksa veya MTP değilse False.
    """
    if not path_list or not HAS_PYWIN32:
        return False
    try:
        try:
            pythoncom.CoInitialize()
        except Exception:
            pass
        try:
            folder = MTPFolderOps.resolve_folder(path_list, None)
            return folder is not None
        finally:
            try:
                pythoncom.CoUninitialize()
            except Exception:
                pass
    except Exception as e:
        logger.debug(f"MTP varlık kontrolü: {e}")
        return False


def is_mtp_device_present_on_pc() -> bool:
    """
    Windows Explorer'da (Bu Bilgisayar) şu an görünür bir MTP / taşınabilir
    cihaz var mı?

    ADB ile telefon FS'i değiştirildiğinde Explorer gecikmesi yalnızca
    MTP (Dosya aktarımı) de açıkken oluşur. Bu fonksiyon o koşulu tespit eder.
    """
    if not HAS_PYWIN32:
        return False
    try:
        try:
            pythoncom.CoInitialize()
        except Exception:
            pass
        try:
            shell = win32com.client.Dispatch("Shell.Application")
            drives = shell.NameSpace(17)  # ssfDRIVES = Bu Bilgisayar
            if not drives:
                return False
            items = drives.Items()
            count = int(items.Count)
            skip_exact = {
                "masaüstü", "desktop", "bu bilgisayar", "this pc", "computer",
                "my computer", "network", "ağ", "libraries", "kitaplıklar",
            }
            for i in range(count):
                try:
                    item = items.Item(i)
                    name = (item.Name or "").strip()
                    if not name:
                        continue
                    name_l = name.lower()
                    if name_l in skip_exact:
                        continue
                    # C:\, D:\ gibi sürücü harfleri
                    if len(name) >= 2 and name[1] == ":" and name[0].isalpha():
                        continue
                    path = ""
                    try:
                        path = str(item.Path or "")
                    except Exception:
                        path = ""
                    is_folder = False
                    try:
                        is_folder = bool(item.IsFolder)
                    except Exception:
                        is_folder = True
                    if not is_folder:
                        continue
                    if (
                        "phone" in name_l
                        or "telefon" in name_l
                        or "android" in name_l
                        or "mtp" in name_l
                        or "portable" in name_l
                        or "taşınabilir" in name_l
                        or path.startswith("::")
                        or (path and ":" not in path[:3] and not path.startswith("\\\\"))
                    ):
                        logger.debug(f"MTP cihazı tespit edildi: name={name!r} path={path!r}")
                        return True
                    try:
                        folder = item.GetFolder
                        if folder is not None:
                            if not path or (len(path) < 2 or path[1] != ":"):
                                logger.debug(f"Olası MTP/taşınabilir cihaz: {name!r}")
                                return True
                    except Exception:
                        continue
                except Exception:
                    continue
            return False
        finally:
            try:
                pythoncom.CoUninitialize()
            except Exception:
                pass
    except Exception as e:
        logger.debug(f"MTP cihaz varlık kontrolü: {e}")
        return False


def should_show_mtp_explorer_note(
    adb_phone_fs_modified: bool,
    mtp_path_lists: Optional[List[List[str]]] = None,
) -> bool:
    """
    Explorer gecikme uyarısını göster:
    - Yalnızca ADB ile telefonda dosya yazma/silme yapıldıysa VE
    - Aynı anda Windows'ta MTP cihazı görünür durumdaysa.

    Saf MTP işlemleri veya MTP kapalıyken yapılan ADB işlemleri için False.
    """
    if not adb_phone_fs_modified:
        return False
    if mtp_path_lists:
        for pl in mtp_path_lists:
            if pl and is_mtp_path_available(pl):
                return True
    return is_mtp_device_present_on_pc()


def safely_terminate_process(proc: subprocess.Popen):
    if proc.poll() is not None:
        return
    try:
        proc.terminate()
        for _ in range(20):
            if proc.poll() is not None:
                return
            time.sleep(0.1)
        proc.kill()
        proc.wait(timeout=1)
    except Exception as e:
        logger.warning(f"Süreç kapatılırken istisna oluştu: {e}")


def copy_with_adb(source_path: str, target_folder: str, expected_size: int, timeout_sec: float, 
                  check_size: bool = True, serial: Optional[str] = None, 
                  stop_event: threading.Event = None, progress_callback=None, 
                  sync_mode: bool = False, sync_keep_existing: bool = False) -> Tuple[bool, str]:
    """
    ADB ile dosya kopyalar - TEMP+MV kaldırıldı (MTP kilidi testi).
    Doğrudan hedefe push; canlı stat, medya tarama, eşitleme mantığı aynı.
    """
    try:
        adb_path = find_adb()
        if not adb_path:
            return False, "ADB bulunamadı!"
        
        source_path = os.path.normpath(source_path)
        file_name = os.path.basename(source_path)
        target_folder = target_folder.rstrip('/')
        remote_file_path = f"{target_folder}/{file_name}"
        
        cmd_base = [adb_path]
        if serial:
            cmd_base.extend(["-s", serial])

        # Önce hedefte dosya var mı kontrol et
        existing_size = get_android_file_size(adb_path, remote_file_path, serial=serial, fast_mode=False)
        
        if existing_size > 0:
            if check_size and existing_size == expected_size:
                logger.info(f"⏭️ Dosya zaten var ve boyut aynı (atlandı): {remote_file_path}")
                if progress_callback:
                    progress_callback(expected_size, 0.0)
                return True, f"Dosya mevcut (atlandı): {file_name}"
            
            if sync_mode and sync_keep_existing:
                name_without_ext, ext = os.path.splitext(file_name)
                counter = 1
                while True:
                    new_name = f"{name_without_ext} ({counter}){ext}"
                    new_remote_path = f"{target_folder}/{new_name}"
                    test_size = get_android_file_size(adb_path, new_remote_path, serial=serial, fast_mode=False)
                    if test_size <= 0:
                        remote_file_path = new_remote_path
                        file_name = new_name
                        logger.info(f"📝 Koruma modu: boyut farkı nedeniyle yeni isim: {new_name}")
                        break
                    counter += 1
                    if counter > 50:
                        return False, "Benzersiz dosya adı bulunamadı"
            elif sync_mode:
                # Eşitleme: eskiyi sil, üzerine yazılacak
                logger.info(f"🔄 Eşitleme: eski dosya silinecek: {remote_file_path}")
                try:
                    subprocess.run(
                        cmd_base + ['shell', f'rm -f {quote_path(remote_file_path)}'],
                        capture_output=True, timeout=5, creationflags=CREATE_NO_WINDOW
                    )
                except Exception:
                    pass
            else:
                name_without_ext, ext = os.path.splitext(file_name)
                counter = 1
                while True:
                    new_name = f"{name_without_ext} ({counter}){ext}"
                    new_remote_path = f"{target_folder}/{new_name}"
                    test_size = get_android_file_size(adb_path, new_remote_path, serial=serial, fast_mode=False)
                    if test_size <= 0:
                        remote_file_path = new_remote_path
                        file_name = new_name
                        logger.info(f"📝 Boyut farkı nedeniyle yeni isim: {new_name}")
                        break
                    counter += 1
                    if counter > 50:
                        return False, "Benzersiz dosya adı bulunamadı"

        # Klasör oluştur
        mkdir_cmd = cmd_base + ['shell', f'mkdir -p {quote_path(target_folder)}']
        mkdir_res = subprocess.run(mkdir_cmd, capture_output=True, text=True, encoding='utf-8',
                                   timeout=10, creationflags=CREATE_NO_WINDOW)
        if mkdir_res.returncode != 0:
            err_msg = mkdir_res.stderr.strip() or "adb shell mkdir başarısız oldu."
            return False, f"Klasör oluşturulamadı: {err_msg}"
        
        # DOĞRUDAN HEDEFE PUSH (temp + mv YOK)
        if file_name != os.path.basename(source_path):
            push_cmd = cmd_base + ['push', source_path, remote_file_path]
        else:
            push_cmd = cmd_base + ['push', source_path, f"{target_folder}/"]

        proc = subprocess.Popen(
            push_cmd,
            stdout=subprocess.DEVNULL,
            stderr=subprocess.PIPE,
            text=True,
            encoding='utf-8',
            creationflags=CREATE_NO_WINDOW
        )
        
        stall_timeout = calculate_stall_timeout(expected_size)
        logger.info(f"⏱️ Push donma kontrolü: {stall_timeout} saniye (doğrudan hedef, temp yok)")
        
        start_time = time.time()
        last_growth_time = start_time
        last_stat_time = 0.0
        last_sz = 0
        last_t = start_time

        while proc.poll() is None:
            now = time.time()
            if now - start_time > timeout_sec:
                safely_terminate_process(proc)
                return False, "ADB Push Zaman Aşımı!"

            if stop_event and stop_event.is_set():
                safely_terminate_process(proc)
                return False, "Kullanıcı İptali"
            
            if now - last_stat_time >= 1.0:
                last_stat_time = now
                cur_sz = get_android_file_size(adb_path, remote_file_path, serial=serial, fast_mode=True)
                dt = now - last_t
                
                if cur_sz > last_sz:
                    last_growth_time = now
                    progress = cur_sz / expected_size if expected_size > 0 else 0
                    stall_timeout = calculate_stall_timeout(expected_size, progress)
                    
                    delta = cur_sz - last_sz
                    spd_mbps = ((delta / (1024 * 1024)) / dt) if dt > 0.001 else 0.0
                    if progress_callback:
                        progress_callback(delta, spd_mbps)
                    last_sz = cur_sz
                    last_t = now
                else:
                    if now - last_growth_time > stall_timeout:
                        safely_terminate_process(proc)
                        return False, f"Kopyalama dondu! ({stall_timeout} saniye boyunca ilerleme yok)"

                    if dt >= 1.0 and progress_callback:
                        progress_callback(0, 0.0)

            time.sleep(0.1)

        stdout, stderr = proc.communicate()
        
        if proc.returncode != 0:
            err_output = (stderr or "").strip() or (stdout or "").strip()
            return False, f"ADB Push Hatası: {err_output}"

        if check_size and expected_size > 0:
            remote_size = get_android_file_size(adb_path, remote_file_path, serial=serial, fast_mode=False)
            if remote_size > 0:
                tolerance = calculate_tolerance(expected_size)
                if abs(remote_size - expected_size) > tolerance:
                    return False, (
                        f"ADB Boyut Doğrulama Hatası! Kaynak: {expected_size} B, "
                        f"Telefondaki: {remote_size} B, Tolerans: {tolerance} B"
                    )

        if expected_size > last_sz and progress_callback:
            progress_callback(expected_size - last_sz, 0.0)

        if serial:
            refresh_media_store(adb_path, remote_file_path, serial)

        return True, f"ADB ile Başarıyla Kopyalandı ve Doğrulandı: {file_name}"
            
    except Exception as e:
        log_error_with_context("copy_with_adb hatası", {"error": str(e)})
        return False, str(e)


def pull_with_adb(remote_file_path: str, local_target_path: str, expected_size: int, 
                  timeout_sec: float, check_size: bool = True, serial: Optional[str] = None, 
                  stop_event: threading.Event = None, progress_callback=None) -> Tuple[bool, str]:
    """
    ADB pull ile telefondan bilgisayara dosya çeker - STALL KONTROLÜ EKLENDİ
    """
    proc = None
    temp_file = None
    
    try:
        adb_path = find_adb()
        if not adb_path:
            return False, "ADB bulunamadı!"
        
        local_target_obj = Path(local_target_path)
        local_target_obj.parent.mkdir(parents=True, exist_ok=True)
        
        # Benzersiz temp dosya adı (UUID)
        temp_file = local_target_obj.with_suffix(
            local_target_obj.suffix + f'.tmp_{uuid.uuid4().hex[:8]}'
        )
        
        cmd_base = [adb_path]
        if serial:
            cmd_base.extend(["-s", serial])

        pull_cmd = cmd_base + ['pull', remote_file_path, str(temp_file)]
        logger.info(f"ADB Pull başlıyor: {remote_file_path} -> {temp_file}")
        
        proc = subprocess.Popen(
            pull_cmd, 
            stdout=subprocess.DEVNULL, 
            stderr=subprocess.PIPE, 
            text=True, 
            encoding='utf-8', 
            creationflags=CREATE_NO_WINDOW
        )
        
        # Stall kontrolü için dinamik timeout
        stall_timeout = calculate_stall_timeout(expected_size)
        logger.info(f"⏱️ Pull donma kontrolü: {stall_timeout} saniye")
        
        start_time = time.time()
        last_growth_time = start_time
        last_stat_time = 0.0
        last_sz = 0
        last_t = start_time
        last_progress_update = start_time

        while proc.poll() is None:
            now = time.time()
            if now - start_time > timeout_sec:
                safely_terminate_process(proc)
                if temp_file.exists():
                    try: temp_file.unlink()
                    except: pass
                return False, f"ADB Pull Zaman Aşımı! ({timeout_sec:.0f}s)"

            if stop_event and stop_event.is_set():
                safely_terminate_process(proc)
                if temp_file.exists():
                    try: temp_file.unlink()
                    except: pass
                return False, "Kullanıcı İptali"
            
            if now - last_stat_time >= 0.5:
                last_stat_time = now
                cur_sz = temp_file.stat().st_size if temp_file.exists() else 0
                dt = now - last_t
                
                if cur_sz > last_sz:
                    last_growth_time = now
                    progress = cur_sz / expected_size if expected_size > 0 else 0
                    stall_timeout = calculate_stall_timeout(expected_size, progress)
                    
                    delta = cur_sz - last_sz
                    spd_mbps = ((delta / (1024 * 1024)) / dt) if dt > 0.001 else 0.0
                    if progress_callback and (now - last_progress_update >= 0.5):
                        progress_callback(delta, spd_mbps)
                        last_progress_update = now
                    last_sz = cur_sz
                    last_t = now
                else:
                    # Stall kontrolü
                    if now - last_growth_time > stall_timeout:
                        safely_terminate_process(proc)
                        if temp_file.exists():
                            try: temp_file.unlink()
                            except: pass
                        return False, f"ADB Pull dondu! ({stall_timeout} saniye boyunca ilerleme yok)"

            time.sleep(0.1)

        stdout, stderr = proc.communicate()
        
        if proc.returncode != 0:
            err_output = stderr.strip() or stdout.strip()
            if temp_file.exists():
                try: temp_file.unlink()
                except: pass
            return False, f"ADB Pull Hatası: {err_output}"

        if not temp_file.exists():
            return False, "ADB Pull başarısız: Dosya oluşturulamadı"

        # Boyut kontrolü
        temp_size = temp_file.stat().st_size if temp_file.exists() else 0
        
        if check_size and expected_size > 0:
            tolerance = calculate_tolerance(expected_size)
            size_diff = abs(temp_size - expected_size)
            if size_diff > tolerance:
                try:
                    temp_file.unlink()
                    logger.warning(f"🗑️ Boyut hatası nedeniyle geçici dosya silindi: {temp_file}")
                except Exception as e:
                    logger.warning(f"Geçici dosya silinemedi: {e}")
                return False, f"ADB Boyut Doğrulama Hatası! Telefondaki: {expected_size} B, Bilgisayardaki: {temp_size} B, Tolerans: {tolerance} B"

        if local_target_obj.exists():
            try:
                local_target_obj.unlink()
                logger.info(f"🗑️ Eski dosya silindi: {local_target_obj}")
            except Exception as e:
                logger.warning(f"Eski dosya silinemedi: {e}")
        
        temp_file.rename(local_target_obj)
        logger.info(f"✅ ADB Pull başarılı: {local_target_obj.name} ({local_target_obj.stat().st_size} B)")
        
        return True, f"Telefondan PC'ye Başarıyla Çekildi: {local_target_obj.name}"
            
    except subprocess.TimeoutExpired:
        if proc:
            safely_terminate_process(proc)
        if temp_file and temp_file.exists():
            try: temp_file.unlink()
            except: pass
        return False, "ADB Pull zaman aşımına uğradı"
    except Exception as e:
        log_error_with_context("pull_with_adb hatası", {"error": str(e)})
        if temp_file and temp_file.exists():
            try: temp_file.unlink()
            except: pass
        return False, str(e)


@dataclass(slots=True)
class FileItem:
    relative_path: str
    name: str
    size: int
    full_source_path: str
    is_mtp: bool = False
    mtp_item_obj: Optional[object] = None


class BaseScanner:
    def scan(self, base_path: str, valid_extensions: Set[str], check_size: bool = True, mtp_folder_obj=None, status_callback=None, stop_event=None) -> Dict[str, FileItem]:
        raise NotImplementedError()


class LocalScanner(BaseScanner):
    def scan(self, base_path: str, valid_extensions: Set[str], check_size: bool = True, mtp_folder_obj=None, status_callback=None, stop_event=None) -> Dict[str, FileItem]:
        results: Dict[str, FileItem] = {}
        base_path_obj = Path(base_path)

        if not base_path_obj.exists():
            return results

        count = 0
        for root, _, files in os.walk(base_path):
            if stop_event and stop_event.is_set():
                break
            for file_name in files:
                if stop_event and stop_event.is_set():
                    break
                ext = Path(file_name).suffix.lower()
                if ext in valid_extensions:
                    full_path = os.path.join(root, file_name)
                    try:
                        file_size = os.path.getsize(full_path) if check_size else -1
                        rel_path = os.path.relpath(full_path, base_path).replace("\\", "/")
                        
                        results[rel_path] = FileItem(
                            relative_path=rel_path,
                            name=file_name,
                            size=file_size,
                            full_source_path=full_path,
                            is_mtp=False
                        )
                        count += 1
                        if status_callback and count % 100 == 0:
                            status_callback(f"Taranıyor (Yerel): {count} dosya bulundu...")
                    except Exception as e:
                        log_error_with_context(f"Dosya okuma hatası", {"file": full_path, "error": str(e)})

        return results


class MTPScanner(BaseScanner):
    """Windows Shell/COM üzerinden seçilmiş MTP klasörünü tarar."""

    def scan(self, mtp_device_path: str, valid_extensions: Set[str], check_size: bool = True,
             mtp_folder_obj=None, mtp_folder_path_list=None, status_callback=None,
             stop_event=None) -> Dict[str, FileItem]:
        results: Dict[str, FileItem] = {}
        if not HAS_PYWIN32:
            return results

        pythoncom.CoInitialize()
        try:
            # COM nesneleri thread/apartment bağımlı olabildiğinden tarama thread'inde
            # seçilen yol zincirinden yeni bir Shell nesnesi oluşturmayı tercih ediyoruz.
            folder = self._resolve_folder(
                mtp_folder_path_list or [],
                fallback_folder=mtp_folder_obj
            )
            if not folder:
                return results

            self._recursive_scan(
                folder, "", valid_extensions, check_size, results,
                status_callback, stop_event, [0]
            )
        except Exception as e:
            log_error_with_context("MTP Taraması sırasında hata", {"error": str(e)})
        finally:
            pythoncom.CoUninitialize()

        return results

    @staticmethod
    def _resolve_folder(path_list: List[str], fallback_folder=None):
        if not path_list:
            return fallback_folder

        shell = win32com.client.Dispatch("Shell.Application")
        curr_folder = shell.NameSpace(17)  # ssfDRIVES = Bu Bilgisayar
        if not curr_folder:
            return None

        for name_to_find in path_list:
            found = False
            items = curr_folder.Items()
            for i in range(items.Count):
                item = items.Item(i)
                if item.Name == name_to_find and item.IsFolder:
                    curr_folder = item.GetFolder
                    found = True
                    break
            if not found:
                return None

        restored_hierarchy = extract_mtp_hierarchy_names(curr_folder)
        if restored_hierarchy != path_list:
            logger.warning(
                f"MTP yol doğrulaması başarısız: beklenen={path_list}, "
                f"elde={restored_hierarchy}"
            )
            return None

        return curr_folder

    def _recursive_scan(self, folder, current_rel_path: str, valid_extensions: Set[str],
                        check_size: bool, results: Dict[str, FileItem],
                        status_callback, stop_event, counter: List[int]):
        try:
            items = folder.Items()
            for i in range(items.Count):
                if stop_event and stop_event.is_set():
                    break

                item = items.Item(i)
                item_name = item.Name

                if item.IsFolder:
                    sub_folder = item.GetFolder
                    if sub_folder:
                        new_rel_path = (
                            f"{current_rel_path}/{item_name}"
                            if current_rel_path else item_name
                        )
                        self._recursive_scan(
                            sub_folder, new_rel_path, valid_extensions, check_size,
                            results, status_callback, stop_event, counter
                        )
                else:
                    ext = Path(item_name).suffix.lower()
                    if ext in valid_extensions:
                        file_size = get_shell_item_size(item) if check_size else -1
                        rel_file_path = (
                            f"{current_rel_path}/{item_name}"
                            if current_rel_path else item_name
                        ).replace("\\", "/")

                        results[rel_file_path] = FileItem(
                            relative_path=rel_file_path,
                            name=item_name,
                            size=file_size,
                            full_source_path=item.Path,
                            is_mtp=True,
                            mtp_item_obj=item
                        )

                        counter[0] += 1
                        if status_callback and counter[0] % 50 == 0:
                            status_callback(
                                f"Taranıyor (MTP): {counter[0]} dosya bulundu..."
                            )
        except Exception as e:
            log_error_with_context(
                "MTP Alt klasör okuma hatası", {"error": str(e)}
            )



class MTPFolderOps:
    """Windows Shell/COM üzerinden MTP klasör işlemleri (yalnızca MTP protokolü).

    Not: Shell Folder.CopyHere asenkrondur ve COM mesaj kuyruğuna bağlıdır.
    Arka plan thread'inde pythoncom.PumpWaitingMessages() çağrılmazsa kopya
    hiç ilerlemeyebilir (dosya hedefte görülmez).
    """

    # 16=YesToAll, 1024=NoConfirmMkdir. Silent (4|512) bazı MTP sürücülerinde
    # işlemi sessizce iptal edebildiği için kullanılmıyor.
    COPY_FLAGS = 16 | 1024

    @staticmethod
    def _pump():
        """COM/Shell asenkron işlemleri için mesaj pompası."""
        try:
            pythoncom.PumpWaitingMessages()
        except Exception:
            pass

    @staticmethod
    def resolve_folder(path_list: List[str], fallback_folder=None):
        if not path_list:
            return fallback_folder
        if not HAS_PYWIN32:
            return None
        try:
            shell = win32com.client.Dispatch("Shell.Application")
            curr_folder = shell.NameSpace(17)  # ssfDRIVES
            if not curr_folder:
                return None
            for name_to_find in path_list:
                found = False
                items = curr_folder.Items()
                count = int(items.Count)
                for i in range(count):
                    item = items.Item(i)
                    try:
                        if item.Name == name_to_find and item.IsFolder:
                            curr_folder = item.GetFolder
                            found = True
                            break
                    except Exception:
                        continue
                if not found:
                    logger.warning(
                        f"MTP resolve: '{name_to_find}' bulunamadı (zincir={path_list})"
                    )
                    return None
            return curr_folder
        except Exception as e:
            logger.error(f"MTP resolve_folder hata: {e}")
            return None

    @staticmethod
    def find_child_item(folder, name: str):
        if not folder or not name:
            return None
        try:
            try:
                parsed = folder.ParseName(name)
                if parsed is not None:
                    return parsed
            except Exception:
                pass
            items = folder.Items()
            for i in range(int(items.Count)):
                item = items.Item(i)
                try:
                    if item.Name == name:
                        return item
                except Exception:
                    continue
            # Büyük/küçük harf duyarsız yedek
            name_l = name.lower()
            items = folder.Items()
            for i in range(int(items.Count)):
                item = items.Item(i)
                try:
                    if str(item.Name).lower() == name_l:
                        return item
                except Exception:
                    continue
        except Exception as e:
            logger.debug(f"MTP find_child_item: {e}")
        return None

    @staticmethod
    def ensure_subfolder(base_folder, rel_parts: List[str]):
        curr = base_folder
        if not curr:
            return None
        for part in rel_parts:
            if not part or part in (".", ".."):
                continue
            existing = MTPFolderOps.find_child_item(curr, part)
            if existing is not None:
                try:
                    if existing.IsFolder:
                        curr = existing.GetFolder
                        continue
                except Exception:
                    pass
            try:
                curr.NewFolder(part)
            except Exception as e:
                logger.warning(f"MTP NewFolder başarısız ({part}): {e}")
            found_folder = None
            for _ in range(40):
                MTPFolderOps._pump()
                existing = MTPFolderOps.find_child_item(curr, part)
                if existing is not None:
                    try:
                        if existing.IsFolder:
                            found_folder = existing.GetFolder
                            break
                    except Exception:
                        pass
                time.sleep(0.15)
            if found_folder is None:
                logger.error(f"MTP alt klasör oluşturulamadı/bulunamadı: {part}")
                return None
            curr = found_folder
        return curr

    @staticmethod
    def get_item_size(item) -> int:
        return get_shell_item_size(item)

    @staticmethod
    def delete_item(item) -> bool:
        """MTP öğesini silmeyi dener. True = fiil çağrıldı (doğrulama ayrı)."""
        if item is None:
            return False
        # Önce InvokeVerbEx (daha az UI), sonra klasik fiiller
        try:
            item.InvokeVerbEx("delete", "")
            MTPFolderOps._pump()
            return True
        except Exception as e:
            logger.debug(f"InvokeVerbEx delete: {e}")
        for verb in ("delete", "Delete", "&Delete", "sil", "Sil"):
            try:
                item.InvokeVerb(verb)
                MTPFolderOps._pump()
                return True
            except Exception as e:
                logger.debug(f"InvokeVerb {verb}: {e}")
        # IFileOperation (Vista+) — UI'siz silme
        try:
            from win32com.shell import shell as win32_shell
            from win32com.shell import shellcon
            hwnd = 0
            pfo = pythoncom.CoCreateInstance(
                shellcon.CLSID_FileOperation,
                None,
                pythoncom.CLSCTX_ALL,
                shellcon.IID_IFileOperation,
            )
            # flags: no UI, allow undo off, no confirmation
            flags = (
                getattr(shellcon, "FOF_SILENT", 0x0004)
                | getattr(shellcon, "FOF_NOCONFIRMATION", 0x0010)
                | getattr(shellcon, "FOF_NOERRORUI", 0x0400)
                | getattr(shellcon, "FOFX_NO_UI", 0x00000400)
            )
            try:
                pfo.SetOperationFlags(flags)
            except Exception:
                pass
            # FolderItem -> PIDL via .Parent / parsing is fragile; use verb fallback already tried
            # Some pywin32 builds expose DeleteItem from IShellItem
            try:
                si = win32_shell.SHCreateItemFromIDList(item.AbsolutePIDL)  # type: ignore
                pfo.DeleteItem(si, None)
                pfo.PerformOperations()
                MTPFolderOps._pump()
                return True
            except Exception as e2:
                logger.debug(f"IFileOperation DeleteItem: {e2}")
        except Exception as e:
            logger.debug(f"IFileOperation yok/başarısız: {e}")
        logger.error("MTP silme: hiçbir yöntem çalışmadı")
        return False

    @classmethod
    def delete_file_by_rel(cls, path_list: List[str], rel_path: str, fallback_folder=None) -> Tuple[bool, str]:
        if not HAS_PYWIN32:
            return False, "pywin32 yok"
        try:
            pythoncom.CoInitializeEx(pythoncom.COINIT_APARTMENTTHREADED)
        except Exception:
            try:
                pythoncom.CoInitialize()
            except Exception:
                pass
        try:
            if not path_list:
                return False, "MTP path_list boş — telefonu MTP ile yeniden seçin"
            logger.info(f"MTP silme başlıyor: {rel_path} (zincir={path_list})")
            base = cls.resolve_folder(path_list, None)
            if not base:
                base = cls.resolve_folder(path_list, fallback_folder)
            if not base:
                return False, f"MTP klasörü çözülemedi (zincir={path_list})"
            parts = [p for p in Path(rel_path).parts if p]
            if not parts:
                return False, "Geçersiz göreli yol"
            file_name = parts[-1]
            folder_parts = list(parts[:-1])
            folder = cls.ensure_subfolder(base, folder_parts) if folder_parts else base
            if not folder:
                return False, f"MTP alt klasör yok: {'/'.join(folder_parts)}"
            item = cls.find_child_item(folder, file_name)
            if item is None:
                logger.info(f"MTP silme: dosya zaten yok: {file_name}")
                return True, f"Zaten yok: {file_name}"

            if not cls.delete_item(item):
                return False, f"MTP silinemedi (fiil hatası): {file_name}"

            # Silme asenkron — pompa + yeniden çöz
            for i in range(60):
                cls._pump()
                time.sleep(0.2)
                base2 = cls.resolve_folder(path_list, None)
                if base2 is None:
                    continue
                sub = cls.ensure_subfolder(base2, folder_parts) if folder_parts else base2
                if sub is None:
                    continue
                if cls.find_child_item(sub, file_name) is None:
                    logger.info(f"MTP silindi: {file_name} (t={i * 0.2:.1f}s)")
                    return True, f"MTP silindi: {file_name}"

            # Hâlâ görünüyorsa ikinci deneme
            logger.warning(f"MTP silme doğrulanamadı, ikinci deneme: {file_name}")
            base3 = cls.resolve_folder(path_list, None)
            if base3:
                sub3 = cls.ensure_subfolder(base3, folder_parts) if folder_parts else base3
                item2 = cls.find_child_item(sub3, file_name) if sub3 else None
                if item2 is not None:
                    cls.delete_item(item2)
                    for i in range(40):
                        cls._pump()
                        time.sleep(0.2)
                        base4 = cls.resolve_folder(path_list, None)
                        if not base4:
                            continue
                        sub4 = cls.ensure_subfolder(base4, folder_parts) if folder_parts else base4
                        if sub4 and cls.find_child_item(sub4, file_name) is None:
                            logger.info(f"MTP silindi (2. deneme): {file_name}")
                            return True, f"MTP silindi: {file_name}"
                elif item2 is None:
                    return True, f"MTP silindi: {file_name}"

            return False, f"MTP silme doğrulanamadı: {file_name}"
        except Exception as e:
            log_error_with_context("MTP silme hatası", {"rel": rel_path, "error": str(e)})
            return False, str(e)
        finally:
            try:
                pythoncom.CoUninitialize()
            except Exception:
                pass

    @classmethod
    def _mtp_timeout(cls, expected_size: int, base_timeout: float) -> float:
        size_mb = max(0.0, (expected_size or 0) / (1024 * 1024))
        by_size = size_mb / 1.0 + 60.0  # ~1 MB/s + 60s pay
        return max(120.0, float(base_timeout or 20.0), by_size)

    @classmethod
    def _get_source_shell_item(cls, local_source_path: str):
        """Yerel dosya için Shell FolderItem döndürür."""
        local_source_path = os.path.normpath(local_source_path)
        if not os.path.isfile(local_source_path):
            return None, f"Kaynak dosya yok: {local_source_path}"
        shell = win32com.client.Dispatch("Shell.Application")
        parent = os.path.dirname(local_source_path)
        base_name = os.path.basename(local_source_path)
        src_ns = shell.NameSpace(parent)
        if src_ns is None:
            return None, f"Kaynak klasör açılamadı: {parent}"
        src_item = src_ns.ParseName(base_name)
        if src_item is None:
            # Items üzerinden ara
            try:
                for i in range(int(src_ns.Items().Count)):
                    it = src_ns.Items().Item(i)
                    if it.Name == base_name:
                        src_item = it
                        break
            except Exception:
                pass
        if src_item is None:
            return None, f"Kaynak Shell öğesi bulunamadı: {base_name}"
        return src_item, None

    @classmethod
    def copy_local_to_mtp(
        cls,
        local_source_path: str,
        path_list: List[str],
        rel_path: str,
        expected_size: int,
        timeout_sec: float,
        check_size: bool,
        stop_event: threading.Event = None,
        progress_callback=None,
        sync_mode: bool = False,
        sync_keep_existing: bool = False,
        fallback_folder=None,
        source_mtp_item=None,
    ) -> Tuple[bool, str]:
        if not HAS_PYWIN32:
            return False, "MTP için pywin32 gereklidir"
        if not local_source_path and source_mtp_item is None:
            return False, "Kaynak dosya yok"

        # STA apartment — Shell CopyHere için gerekli
        try:
            pythoncom.CoInitializeEx(pythoncom.COINIT_APARTMENTTHREADED)
        except Exception:
            try:
                pythoncom.CoInitialize()
            except Exception:
                pass

        try:
            if not path_list:
                return False, "MTP klasör yolu (path_list) boş"

            base = cls.resolve_folder(path_list, None)
            if not base:
                # fallback_folder thread-safe olmayabilir; yine dene
                base = cls.resolve_folder(path_list, fallback_folder)
            if not base:
                return False, f"MTP hedef klasörü çözülemedi (zincir={path_list})"

            parts = [p for p in Path(rel_path).parts if p]
            if not parts:
                return False, "Geçersiz göreli yol"
            file_name = parts[-1]
            folder_parts = list(parts[:-1])

            dest_folder = cls.ensure_subfolder(base, folder_parts) if folder_parts else base
            if not dest_folder:
                return False, f"MTP hedef alt klasör oluşturulamadı: {'/'.join(folder_parts)}"

            existing = cls.find_child_item(dest_folder, file_name)
            existing_size = cls.get_item_size(existing) if existing is not None else -1

            if existing is not None and existing_size > 0:
                if check_size and expected_size > 0 and existing_size == expected_size:
                    if progress_callback:
                        progress_callback(expected_size, 0.0)
                    return True, f"Dosya mevcut (atlandı): {file_name}"

                if sync_mode and sync_keep_existing:
                    stem, ext = os.path.splitext(file_name)
                    counter = 1
                    while True:
                        new_name = f"{stem} ({counter}){ext}"
                        if cls.find_child_item(dest_folder, new_name) is None:
                            file_name = new_name
                            existing = None
                            logger.info(f"📝 MTP koruma modu: yeni isim {new_name}")
                            break
                        counter += 1
                        if counter > 50:
                            return False, "Benzersiz MTP dosya adı bulunamadı"
                elif sync_mode or (check_size and expected_size > 0 and existing_size != expected_size):
                    logger.info(f"🔄 MTP üzerine yazma: eski siliniyor {file_name}")
                    if not cls.delete_item(existing):
                        return False, f"MTP eski dosya silinemedi: {file_name}"
                    for _ in range(40):
                        cls._pump()
                        time.sleep(0.2)
                        base_r = cls.resolve_folder(path_list, None) or dest_folder
                        dest_r = cls.ensure_subfolder(base_r, folder_parts) if folder_parts else base_r
                        if cls.find_child_item(dest_r or dest_folder, file_name) is None:
                            break
                    else:
                        return False, f"MTP eski dosya silinemedi (doğrulama): {file_name}"
                    # dest_folder'ı yenile
                    base = cls.resolve_folder(path_list, None) or base
                    dest_folder = cls.ensure_subfolder(base, folder_parts) if folder_parts else base
                    existing = None
                else:
                    if not check_size or expected_size <= 0 or existing_size == expected_size:
                        if progress_callback:
                            progress_callback(max(0, expected_size), 0.0)
                        return True, f"Dosya mevcut (atlandı): {file_name}"
                    stem, ext = os.path.splitext(file_name)
                    counter = 1
                    while True:
                        new_name = f"{stem} ({counter}){ext}"
                        if cls.find_child_item(dest_folder, new_name) is None:
                            file_name = new_name
                            existing = None
                            logger.info(f"📝 MTP boyut farkı: yeni isim {new_name}")
                            break
                        counter += 1
                        if counter > 50:
                            return False, "Benzersiz MTP dosya adı bulunamadı"

            # --- Kaynak öğe ---
            src_item = source_mtp_item
            copy_mode = "mtp_item"
            if src_item is None:
                src_item, err = cls._get_source_shell_item(local_source_path)
                if src_item is None:
                    return False, err or "Kaynak Shell öğesi yok"
                copy_mode = "ParseName"

            # Hedefi taze çöz (CopyHere öncesi)
            base = cls.resolve_folder(path_list, None)
            if not base:
                return False, f"MTP hedef klasörü yeniden çözülemedi (zincir={path_list})"
            dest_folder = cls.ensure_subfolder(base, folder_parts) if folder_parts else base
            if not dest_folder:
                return False, "MTP hedef klasör kayboldu"

            try:
                dest_folder.CopyHere(src_item, cls.COPY_FLAGS)
            except Exception as e:
                # Bayraksız ikinci deneme
                try:
                    dest_folder.CopyHere(src_item)
                    copy_mode = copy_mode + "+noblags"
                except Exception as e2:
                    return False, f"MTP CopyHere hatası: {e} / {e2}"

            logger.info(
                f"MTP kopya başladı ({copy_mode}): -> {file_name} "
                f"(beklenen={expected_size} B, zincir={path_list})"
            )

            # CopyHere sonrası hemen mesaj pompalamaya başla
            for _ in range(20):
                cls._pump()
                time.sleep(0.05)

            wait_sec = cls._mtp_timeout(expected_size, timeout_sec)
            start = time.time()
            last_sz = -1
            stable = 0
            seen_once = False
            last_log = 0.0
            last_resolve = 0.0
            dest_folder_live = dest_folder

            while time.time() - start < wait_sec:
                if stop_event and stop_event.is_set():
                    return False, "Kullanıcı İptali"

                # Asenkron Shell kopyasının ilerlemesi için şart
                cls._pump()

                now = time.time()
                # Birkaç saniyede bir klasörü yeniden çöz (MTP önbellek)
                if now - last_resolve >= 2.0:
                    last_resolve = now
                    base_live = cls.resolve_folder(path_list, None)
                    if base_live is not None:
                        if folder_parts:
                            sub = cls.ensure_subfolder(base_live, folder_parts)
                            if sub is not None:
                                dest_folder_live = sub
                        else:
                            dest_folder_live = base_live

                item = cls.find_child_item(dest_folder_live, file_name)
                cur_sz = cls.get_item_size(item) if item is not None else -1

                if item is not None:
                    seen_once = True
                    if cur_sz > last_sz:
                        delta = cur_sz - max(0, last_sz)
                        last_sz = cur_sz
                        stable = 0
                        if progress_callback and delta > 0:
                            progress_callback(delta, 0.0)
                    elif cur_sz == last_sz and cur_sz >= 0:
                        stable += 1
                    else:
                        stable = 0

                    if expected_size > 0 and check_size:
                        tol = calculate_tolerance(expected_size)
                        if abs(cur_sz - expected_size) <= tol and stable >= 2:
                            if progress_callback:
                                remain = max(0, expected_size - max(0, last_sz))
                                if remain:
                                    progress_callback(remain, 0.0)
                            logger.info(
                                f"MTP kopya OK (boyut eşleşti): {file_name} ({cur_sz} B)"
                            )
                            return True, f"MTP'ye kopyalandı: {file_name}"
                        # Bazı MTP sürücüleri boyutu 0 raporlar ama dosya vardır
                        if cur_sz == 0 and stable >= 8:
                            logger.warning(
                                f"MTP boyut 0 raporlandı ama dosya var, kabul: {file_name}"
                            )
                            if progress_callback and expected_size > 0:
                                progress_callback(expected_size, 0.0)
                            return True, f"MTP'ye kopyalandı: {file_name}"
                    else:
                        if stable >= 4 and cur_sz >= 0:
                            if progress_callback and expected_size > 0:
                                progress_callback(expected_size, 0.0)
                            logger.info(
                                f"MTP kopya OK (stabil): {file_name} ({cur_sz} B)"
                            )
                            return True, f"MTP'ye kopyalandı: {file_name}"

                if now - last_log >= 5.0:
                    last_log = now
                    logger.debug(
                        f"MTP bekleniyor: {file_name} seen={seen_once} sz={cur_sz} "
                        f"stable={stable} t={now - start:.1f}/{wait_sec:.0f}s"
                    )

                time.sleep(0.15)

            # Son kontrol
            base_live = cls.resolve_folder(path_list, None)
            if base_live is not None:
                dest_folder_live = (
                    cls.ensure_subfolder(base_live, folder_parts)
                    if folder_parts else base_live
                ) or dest_folder_live
            item = cls.find_child_item(dest_folder_live, file_name)
            if item is not None:
                cur_sz = cls.get_item_size(item)
                if not check_size or expected_size <= 0 or cur_sz <= 0:
                    if progress_callback and expected_size > 0:
                        progress_callback(expected_size, 0.0)
                    return True, f"MTP'ye kopyalandı: {file_name}"
                tol = calculate_tolerance(expected_size)
                if abs(cur_sz - expected_size) <= tol or cur_sz >= int(expected_size * 0.98):
                    if progress_callback:
                        progress_callback(expected_size, 0.0)
                    return True, f"MTP'ye kopyalandı: {file_name}"
                return False, (
                    f"MTP boyut doğrulama hatası! Beklenen: {expected_size} B, "
                    f"MTP: {cur_sz} B"
                )

            hint = (
                " Dosya hedefte hiç görünmedi. Olası nedenler: "
                "telefon ekranı kilitli, USB 'Dosya aktarımı (MTP)' değil, "
                "veya Shell CopyHere bu cihazda desteklenmiyor."
                if not seen_once else ""
            )
            return False, f"MTP kopyalama zaman aşımı ({wait_sec:.0f}s): {file_name}.{hint}"
        except Exception as e:
            log_error_with_context("MTP kopyalama hatası", {"error": str(e)})
            return False, str(e)
        finally:
            try:
                pythoncom.CoUninitialize()
            except Exception:
                pass



class ADBScanner(BaseScanner):
    """ADB kullanarak telefon taraması yapar - sınırsız derinlik, gelişmiş fallback"""
    
    def scan(self, base_path: str, valid_extensions: Set[str], check_size: bool = True, mtp_folder_obj=None, status_callback=None, stop_event=None) -> Dict[str, FileItem]:
        results: Dict[str, FileItem] = {}
        
        adb_path = find_adb()
        if not adb_path:
            logger.error("ADB bulunamadı!")
            return results
        
        serial = get_adb_device()
        if not serial:
            logger.error("ADB cihazı bulunamadı!")
            return results
        
        android_base = base_path if base_path and base_path.startswith('/') else get_android_base_path()
        logger.info(f"📂 ADB tarama başlıyor: {android_base}")
        
        try:
            cmd_base = [adb_path, "-s", serial]
            
            test_cmd = cmd_base + ['shell', f'test -d {quote_path(android_base)} && echo "exists" || echo "notexists"']
            test_result = subprocess.run(test_cmd, capture_output=True, text=True, encoding='utf-8', timeout=5, creationflags=CREATE_NO_WINDOW)
            
            if "notexists" in test_result.stdout:
                logger.error(f"❌ Klasör mevcut değil: {android_base}")
                return results
            
            logger.info(f"✅ Klasör mevcut: {android_base}")
            
            ext_pattern = " -o ".join([f'-name "*.{ext[1:]}"' for ext in valid_extensions])
            
            # -maxdepth SINIRLAMASI KALDIRILDI
            # Önce -printf dene
            find_cmd = cmd_base + ['shell', 
                f'find {quote_path(android_base)} -type f \\( {ext_pattern} \\) -printf "%p|%s\\n" 2>/dev/null || echo ""']
            result = subprocess.run(find_cmd, capture_output=True, text=True, encoding='utf-8', 
                                   errors='replace', timeout=120, creationflags=CREATE_NO_WINDOW)
            
            # -printf başarısız olduysa veya çıktı yoksa stat ile dene (fallback)
            if result.returncode != 0 or not result.stdout.strip():
                logger.warning("-printf başarısız veya çıktı yok, stat ile deneniyor...")
                find_cmd = cmd_base + ['shell', 
                    f'find {quote_path(android_base)} -type f \\( {ext_pattern} \\) -exec stat -c "%n|%s" {{}} \\; 2>/dev/null || echo ""']
                result = subprocess.run(find_cmd, capture_output=True, text=True, encoding='utf-8', 
                                       errors='replace', timeout=180, creationflags=CREATE_NO_WINDOW)
            
            if result.returncode != 0:
                logger.error(f"ADB find komutu başarısız: {result.stderr}")
                return results
            
            if not result.stdout or not result.stdout.strip():
                logger.warning(f"⚠️ {android_base} klasöründe dosya bulunamadı!")
                return results
            
            lines = result.stdout.strip().splitlines()
            total_files = len(lines)
            logger.info(f"📁 {total_files} dosya bulundu, işleniyor...")
            
            count = 0
            for line in lines:
                if stop_event and stop_event.is_set():
                    break
                
                line = line.strip()
                if not line:
                    continue
                
                parts = line.rsplit('|', 1)
                if len(parts) != 2:
                    continue
                
                file_path, size_str = parts[0], parts[1]
                if not file_path:
                    continue
                
                file_name = os.path.basename(file_path)
                rel_path = file_path.replace(android_base + "/", "").replace("\\", "/")
                
                file_size = -1
                if check_size and size_str.isdigit():
                    file_size = int(size_str)
                
                results[rel_path] = FileItem(
                    relative_path=rel_path,
                    name=file_name,
                    size=file_size,
                    full_source_path=file_path,
                    is_mtp=False
                )
                
                count += 1
                if status_callback and (count % max(1, total_files // 10) == 0 or count == total_files):
                    pct = (count / total_files) * 100
                    status_callback(f"Taranıyor (ADB): %{pct:.0f} - {count}/{total_files} dosya...")
            
            logger.info(f"✅ ADB taraması tamamlandı: {len(results)} dosya")
            
        except subprocess.TimeoutExpired:
            log_error_with_context("ADB tarama zaman aşımına uğradı", {"base_path": android_base})
        except Exception as e:
            log_error_with_context("ADB tarama hatası", {"base_path": android_base, "error": str(e)})
        
        return results


class SafeCopyEngine:
    @staticmethod
    def calculate_dynamic_timeout(expected_size_bytes: int, min_speed_mbps: float = 10.0) -> float:
        if expected_size_bytes <= 0:
            return 45.0
        size_mb = expected_size_bytes / (1024 * 1024)
        calculated_time = size_mb / min_speed_mbps
        return max(20.0, calculated_time + 15.0)

    @staticmethod
    def generate_unique_path(target_file_path: Path) -> Path:
        if not target_file_path.exists():
            return target_file_path

        parent = target_file_path.parent
        stem = target_file_path.stem
        suffix = target_file_path.suffix
        counter = 2
        while True:
            new_path = parent / f"{stem} ({counter}){suffix}"
            if not new_path.exists():
                return new_path
            counter += 1

    @classmethod
    def copy_file_single_attempt(cls, source_item: FileItem, target_src_dict: dict, check_size: bool, buffer_size: int, stop_event: threading.Event, progress_callback=None, sync_mode: bool = False, sync_keep_existing: bool = False) -> Tuple[bool, str]:
        """
        Tek bir dosya kopyalama denemesi
        
        Args:
            sync_mode: True ise EŞİTLEME modu, False ise GÜNCELLE modu
        """
        
        if source_item.size <= 0 and not source_item.is_mtp:
            try:
                if not is_android_path(source_item.full_source_path):
                    source_item.size = os.path.getsize(source_item.full_source_path)
                else:
                    adb_path = find_adb()
                    if adb_path:
                        serial = get_adb_device()
                        if serial:
                            source_item.size = get_android_file_size(adb_path, source_item.full_source_path, serial)
            except Exception as e:
                return False, f"Kaynak dosya boyutu okunamadı: {e}"

        expected_size = source_item.size
        dynamic_timeout = cls.calculate_dynamic_timeout(expected_size)

        target_base_dir = target_src_dict["path"]
        target_mtp_obj = target_src_dict["mtp_obj"]

        # === TELEFON HEDEF (MTP — ADB kullanılmaz) ===
        if target_src_dict.get("is_mtp_source", False):
            path_list = target_src_dict.get("mtp_folder_path_list") or []
            if not path_list and target_mtp_obj is None:
                return False, "MTP hedef klasör bilgisi yok"
            # Kaynak MTP ise Shell item ile kopyala; değilse yerel yol
            src_mtp_item = source_item.mtp_item_obj if source_item.is_mtp else None
            local_path = None if src_mtp_item is not None else source_item.full_source_path
            # MTP kaynak + MTP hedef: COM item geçerli olmalı; değilse hata
            if source_item.is_mtp and src_mtp_item is None:
                return False, "MTP kaynak öğe nesnesi yok (yeniden tarayın)"
            return MTPFolderOps.copy_local_to_mtp(
                local_source_path=local_path or "",
                path_list=path_list,
                rel_path=source_item.relative_path,
                expected_size=expected_size,
                timeout_sec=dynamic_timeout,
                check_size=check_size,
                stop_event=stop_event,
                progress_callback=progress_callback,
                sync_mode=sync_mode,
                sync_keep_existing=sync_keep_existing,
                fallback_folder=target_mtp_obj,
                source_mtp_item=src_mtp_item,
            )

        # === TELEFON HEDEF (ADB) ===
        if target_src_dict.get("is_android_target", False):
            android_base = target_src_dict.get("android_base_path", "/storage/emulated/0")
            rel_parts = Path(source_item.relative_path).parts
            if len(rel_parts) > 1:
                folder_path = android_base + "/" + "/".join(rel_parts[:-1])
            else:
                folder_path = android_base
            
            device_serial = wait_for_adb_device(timeout=5)
            if not device_serial:
                return False, "ADB cihazı bağlanamadı!"
            
            return copy_with_adb(
                source_path=source_item.full_source_path, 
                target_folder=folder_path, 
                expected_size=expected_size,
                timeout_sec=dynamic_timeout, 
                check_size=check_size,
                serial=device_serial,
                stop_event=stop_event,
                progress_callback=progress_callback,
                sync_mode=sync_mode,
                sync_keep_existing=sync_keep_existing
            )

        # === TELEFON KAYNAK (ADB Pull) ===
        if is_android_path(source_item.full_source_path):
            device_serial = wait_for_adb_device(timeout=5)
            if not device_serial:
                return False, "ADB cihazı bağlanamadı!"

            target_base = Path(target_base_dir)
            target_file_path = target_base / source_item.relative_path
            
            target_file_path.parent.mkdir(parents=True, exist_ok=True)
            
            if target_file_path.exists():
                if sync_mode:
                    # EŞİTLEME: Boyut aynıysa ATLA.
                    if check_size and target_file_path.stat().st_size == expected_size:
                        if progress_callback:
                            progress_callback(expected_size, 0.0)
                        return True, f"Dosya mevcut (atlandı): {target_file_path.name}"
                    if sync_keep_existing:
                        target_file_path = cls.generate_unique_path(target_file_path)
                        logger.info(f"📝 Koruma modu: boyut farkı nedeniyle yeni isim: {target_file_path.name}")
                    else:
                        try:
                            target_file_path.unlink()
                            logger.info(f"🗑️ Eşitleme için eski dosya silindi: {target_file_path}")
                        except Exception as e:
                            return False, f"Eski dosya silinemedi: {e}"
                else:
                    # GÜNCELLE: Boyut aynıysa ATLA, farklıysa (1) EKLE
                    if not check_size or target_file_path.stat().st_size == expected_size:
                        if progress_callback:
                            progress_callback(expected_size, 0.0)
                        return True, f"Dosya mevcut (atlandı): {target_file_path.name}"
                    else:
                        target_file_path = cls.generate_unique_path(target_file_path)
                        logger.info(f"📝 Boyut farkı nedeniyle yeni isim: {target_file_path.name}")

            return pull_with_adb(
                remote_file_path=source_item.full_source_path,
                local_target_path=str(target_file_path),
                expected_size=expected_size,
                timeout_sec=dynamic_timeout,
                check_size=check_size,
                serial=device_serial,
                stop_event=stop_event,
                progress_callback=progress_callback
            )

        # === PC/USB HEDEF (Normal) ===
        target_base = Path(target_base_dir)
        target_file_path = target_base / source_item.relative_path
        target_file_path.parent.mkdir(parents=True, exist_ok=True)
        
        # === MTP KAYNAK ===
        if source_item.is_mtp:
            if target_file_path.exists():
                if sync_mode:
                    if check_size and target_file_path.stat().st_size == expected_size:
                        if progress_callback:
                            progress_callback(expected_size, 0.0)
                        return True, f"Dosya mevcut (atlandı): {target_file_path.name}"
                    if sync_keep_existing:
                        target_file_path = cls.generate_unique_path(target_file_path)
                        logger.info(f"📝 Koruma modu: boyut farkı nedeniyle yeni isim: {target_file_path.name}")
                    else:
                        try:
                            target_file_path.unlink()
                            logger.info(f"🗑️ Eşitleme için eski dosya silindi: {target_file_path}")
                        except Exception as e:
                            return False, f"Eski dosya silinemedi: {e}"
                else:
                    if not check_size or source_item.size <= 0 or target_file_path.stat().st_size == source_item.size:
                        if progress_callback:
                            progress_callback(expected_size, 0.0)
                        return True, f"Dosya mevcut (atlandı): {target_file_path.name}"
                    else:
                        target_file_path = cls.generate_unique_path(target_file_path)
                        logger.info(f"📝 Boyut farkı nedeniyle yeni isim: {target_file_path.name}")

            if not HAS_PYWIN32:
                raise Exception("MTP kopyalama için pywin32 gereklidir.")
            
            pythoncom.CoInitialize()
            try:
                shell = win32com.client.Dispatch("Shell.Application")
                dest_folder = shell.NameSpace(str(target_file_path.parent))
                
                if not dest_folder or not source_item.mtp_item_obj:
                    raise Exception("MTP Shell nesnesine erişilemedi.")
                
                dest_folder.CopyHere(source_item.mtp_item_obj, 16 | 512)
                time.sleep(0.5)
                
                start_time = time.time()
                consecutive_matches = 0
                timeout_sec = dynamic_timeout

                while time.time() - start_time < timeout_sec:
                    if stop_event and stop_event.is_set():
                        return False, "Kullanıcı İptali"
                    
                    if target_file_path.exists():
                        current_sz = target_file_path.stat().st_size
                        if not check_size or source_item.size <= 0 or current_sz == source_item.size:
                            consecutive_matches += 1
                            if consecutive_matches >= 2:
                                return True, f"MTP'den Aktarıldı: {target_file_path.name}"
                        else:
                            consecutive_matches = 0
                    time.sleep(0.5)

                return False, f"MTP Kopyalama Zaman Aşımı ({timeout_sec:.0f}s)"
            finally:
                pythoncom.CoUninitialize()
        
        # === PC/USB KAYNAK (Normal) ===
        else:
            if target_file_path.exists():
                if sync_mode:
                    if check_size and target_file_path.stat().st_size == expected_size:
                        if progress_callback:
                            progress_callback(expected_size, 0.0)
                        return True, f"Dosya mevcut (atlandı): {target_file_path.name}"
                    if sync_keep_existing:
                        target_file_path = cls.generate_unique_path(target_file_path)
                        logger.info(f"📝 Koruma modu: boyut farkı nedeniyle yeni isim: {target_file_path.name}")
                    else:
                        try:
                            target_file_path.unlink()
                            logger.info(f"🗑️ Eşitleme için eski dosya silindi: {target_file_path}")
                        except Exception as e:
                            return False, f"Eski dosya silinemedi: {e}"
                else:
                    if not check_size or target_file_path.stat().st_size == expected_size:
                        if progress_callback:
                            progress_callback(expected_size, 0.0)
                        return True, f"Dosya mevcut (atlandı): {target_file_path.name}"
                    else:
                        target_file_path = cls.generate_unique_path(target_file_path)
                        logger.info(f"📝 Boyut farkı nedeniyle yeni isim: {target_file_path.name}")
            
            copied_bytes = 0
            start_time = time.time()
            last_calc_time = start_time
            last_copied_bytes = 0

            try:
                with open(source_item.full_source_path, 'rb') as src_f:
                    with open(target_file_path, 'wb') as dst_f:
                        while chunk := src_f.read(buffer_size):
                            if stop_event and stop_event.is_set():
                                dst_f.close()
                                if target_file_path.exists():
                                    target_file_path.unlink()
                                raise Exception("Kullanıcı İptali")
                            dst_f.write(chunk)
                            
                            chunk_len = len(chunk)
                            copied_bytes += chunk_len
                            now = time.time()
                            time_diff = now - last_calc_time
                            if time_diff >= 0.3 or copied_bytes == expected_size:
                                bytes_diff = copied_bytes - last_copied_bytes
                                speed_mbps = (bytes_diff / (1024 * 1024)) / time_diff if time_diff > 0.001 else 0.0
                                if progress_callback:
                                    progress_callback(bytes_diff, speed_mbps)
                                last_calc_time = now
                                last_copied_bytes = copied_bytes

                        dst_f.flush()
                
                actual_size = target_file_path.stat().st_size
                if check_size and expected_size > 0 and actual_size != expected_size:
                    if target_file_path.exists():
                        target_file_path.unlink()
                    raise Exception(f"Boyut Uyuşmazlığı! Beklenen: {expected_size}, Gerçekleşen: {actual_size}")
                
                return True, f"Kopyalandı: {target_file_path.name}"
            except Exception as e:
                if target_file_path.exists():
                    try: target_file_path.unlink()
                    except: pass
                raise e

    @classmethod
    def copy_file_with_retry(cls, source_item: FileItem, target_src_dict: dict, check_size: bool = True, buffer_size: int = 8 * 1024 * 1024, max_retries: int = 3, stop_event: threading.Event = None, progress_callback=None, sync_mode: bool = False, sync_keep_existing: bool = False) -> Tuple[bool, str]:
        """
        Dosyayı yeniden deneme ile kopyalar
        
        Args:
            sync_mode: True ise EŞİTLEME modu, False ise GÜNCELLE modu
        """
        last_err = ""
        for attempt in range(1, max_retries + 1):
            if stop_event and stop_event.is_set():
                return False, "Kullanıcı İptali"

            try:
                ok, msg = cls.copy_file_single_attempt(
                    source_item, target_src_dict, check_size, buffer_size, stop_event, progress_callback, sync_mode, sync_keep_existing
                )
                if ok:
                    return True, msg
                
                if "Kullanıcı İptali" in msg:
                    return False, msg
                
                last_err = msg
                if is_critical_adb_error(msg):
                    if not restart_adb_server_smart():
                        return False, f"ADB Cihazı koptu ve yeniden bağlanamadı! ({last_err})"

            except Exception as e:
                last_err = str(e)
                if "Kullanıcı İptali" in last_err or (stop_event and stop_event.is_set()):
                    return False, "Kullanıcı İptali"
                if is_critical_adb_error(last_err):
                    if not restart_adb_server_smart():
                        return False, f"ADB Cihazı koptu ve yeniden bağlanamadı! ({last_err})"
            
            if attempt < max_retries:
                time.sleep(1.0)

        return False, f"{max_retries} denemede başarısız: {last_err}"


class ConfirmDeleteDialog(tk.Toplevel):
    """Silinecek dosyaları gösteren onay dialog'u"""
    def __init__(self, parent, delete_tasks, sources):
        super().__init__(parent)
        self.title("⚠️ DOSYA SİLME ONAYI")
        self.geometry("880x620")
        self.minsize(720, 520)
        self.transient(parent)
        self.grab_set()
        
        self.result = False
        
        main_frame = ttk.Frame(self, padding=10)
        main_frame.pack(fill=tk.BOTH, expand=True)
        
        warning_frame = ttk.Frame(main_frame)
        warning_frame.pack(fill=tk.X, pady=(0, 10))
        
        ttk.Label(warning_frame, text="⚠️ AŞAĞIDAKİ DOSYALAR KALICI OLARAK SİLİNECEK!", 
                 font=("Segoe UI", 14, "bold"), foreground="red").pack()
        
        ttk.Label(warning_frame, text="Bu işlem GERİ ALINAMAZ! Devam etmeden önce çok emin olun.",
                 font=("Segoe UI", 10, "bold"), foreground="darkred").pack()
        
        has_android = any(
            sources[idx].get("is_android_target", False) or sources[idx].get("is_mtp_source", False)
            for idx, _, _ in delete_tasks
        )
        # ADB ile silme (saf MTP silme değil) — Explorer uyarısı için aday
        has_adb_delete = any(
            sources[idx].get("is_android_target", False)
            and not sources[idx].get("is_mtp_source", False)
            for idx, _, _ in delete_tasks
        )
        mtp_lists_for_note = [
            list(sources[idx].get("mtp_folder_path_list") or [])
            for idx in range(len(sources))
            if sources[idx].get("mtp_folder_path_list")
        ]
        show_mtp_explorer_note = should_show_mtp_explorer_note(
            adb_phone_fs_modified=has_adb_delete,
            mtp_path_lists=mtp_lists_for_note or None,
        )
        if has_android:
            ttk.Label(warning_frame, text="📱 TELEFONDAKİ DOSYALAR DOĞRUDAN SİLİNECEK! (Geri alınamaz)",
                     font=("Segoe UI", 10, "bold"), foreground="orange").pack(pady=(5, 0))
        
        list_frame = ttk.LabelFrame(main_frame, text=f"Toplam {len(delete_tasks)} dosya silinecek", padding=5)
        list_frame.pack(fill=tk.BOTH, expand=True, pady=5)
        
        columns = ("hedef", "dosya", "boyut", "konum")
        self.tree = ttk.Treeview(list_frame, columns=columns, show="headings", selectmode="extended")
        
        self.tree.heading("hedef", text="Hedef Klasör")
        self.tree.heading("dosya", text="Dosya Adı / Yolu")
        self.tree.heading("boyut", text="Boyut")
        self.tree.heading("konum", text="Konum")
        
        self.tree.column("hedef", width=150, anchor=tk.W)
        self.tree.column("dosya", width=350, anchor=tk.W)
        self.tree.column("boyut", width=100, anchor=tk.E)
        self.tree.column("konum", width=150, anchor=tk.W)
        
        scrollbar = ttk.Scrollbar(list_frame, orient=tk.VERTICAL, command=self.tree.yview)
        self.tree.configure(yscrollcommand=scrollbar.set)
        
        self.tree.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        scrollbar.pack(side=tk.RIGHT, fill=tk.Y)
        
        for target_idx, rel_path, item in delete_tasks:
            target_label = sources[target_idx]["label"]
            size_mb = item.size / (1024 * 1024) if item.size > 0 else 0
            size_str = f"{size_mb:.2f} MB" if size_mb > 0 else "Bilinmiyor"
            
            is_android = (
                sources[target_idx].get("is_android_target", False)
                or sources[target_idx].get("is_mtp_source", False)
            )
            location = "📱 Telefon" if is_android else "💻 PC/USB"
            
            self.tree.insert("", "end", values=(target_label, rel_path, size_str, location))
        
        summary_frame = ttk.Frame(main_frame)
        summary_frame.pack(fill=tk.X, pady=(5, 10))
        
        android_count = sum(
            1 for idx, _, _ in delete_tasks
            if sources[idx].get("is_android_target", False) or sources[idx].get("is_mtp_source", False)
        )
        pc_count = len(delete_tasks) - android_count
        
        summary_text = f"📊 Özet: {len(delete_tasks)} dosya silinecek "
        if android_count > 0:
            summary_text += f"(📱 Telefon: {android_count}, 💻 PC/USB: {pc_count})"
        
        ttk.Label(summary_frame, text=summary_text, font=("Segoe UI", 10)).pack()
        
        warning_box = ttk.Frame(main_frame, relief=tk.RIDGE, borderwidth=2)
        warning_box.pack(fill=tk.X, pady=(0, 10))
        
        ttk.Label(warning_box, text="⚠️ UYARI: Bu işlem GERİ ALINAMAZ! Silinen dosyalar kurtarılamaz.",
                 font=("Segoe UI", 10, "bold"), foreground="red").pack(pady=(6, 4))
        # Yalnızca ADB ile telefon FS değişecek VE MTP de açıksa Explorer notu
        if show_mtp_explorer_note:
            # ttk.Label uzun metinde satırları kötü kırar; Text widget düzgün sarar
            note = tk.Text(
                warning_box,
                height=7,
                wrap=tk.WORD,
                font=("Segoe UI", 9),
                foreground="#333333",
                background="#f7f7f7",
                relief=tk.FLAT,
                padx=8,
                pady=6,
                cursor="arrow"
            )
            note.insert("1.0", MTP_EXPLORER_NOTE)
            note.configure(state=tk.DISABLED)
            note.pack(fill=tk.X, padx=6, pady=(0, 8))
        
        btn_frame = ttk.Frame(main_frame)
        btn_frame.pack(fill=tk.X, pady=(10, 0))
        
        ttk.Button(btn_frame, text="✅ EVET, SİL", command=self._confirm).pack(side=tk.RIGHT, padx=5)
        ttk.Button(btn_frame, text="❌ HAYIR, İPTAL", command=self._cancel).pack(side=tk.RIGHT, padx=5)
        
        self.bind("<Return>", lambda e: self._confirm())
        self.bind("<Escape>", lambda e: self._cancel())
        self.focus_set()
        
        self.update_idletasks()
        width = self.winfo_width()
        height = self.winfo_height()
        x = (self.winfo_screenwidth() // 2) - (width // 2)
        y = (self.winfo_screenheight() // 2) - (height // 2)
        self.geometry(f"{width}x{height}+{x}+{y}")
    
    def _confirm(self):
        self.result = True
        self.destroy()
    
    def _cancel(self):
        self.result = False
        self.destroy()


class FailedFilesDialog(tk.Toplevel):
    def __init__(self, parent, failed_items: List[Tuple[str, str]]):
        super().__init__(parent)
        self.title("Başarısız / Eksik Aktarılan Dosyalar")
        self.geometry("750x420")
        self.transient(parent)
        self.grab_set()

        lbl = ttk.Label(self, text=f"Toplam {len(failed_items)} dosya aktarılamadı:", font=("Segoe UI", 10, "bold"))
        lbl.pack(anchor="w", padx=10, pady=(10, 5))

        columns = ("path", "reason")
        self.tree = ttk.Treeview(self, columns=columns, show="headings", selectmode="extended")
        self.tree.heading("path", text="Dosya Yol/Adı ve Hedef")
        self.tree.heading("reason", text="Başarısızlık Nedeni")
        
        self.tree.column("path", width=380, anchor="w")
        self.tree.column("reason", width=320, anchor="w")

        vsb = ttk.Scrollbar(self, orient="vertical", command=self.tree.yview)
        hsb = ttk.Scrollbar(self, orient="horizontal", command=self.tree.xview)
        self.tree.configure(yscrollcommand=vsb.set, xscrollcommand=hsb.set)

        self.tree.pack(fill="both", expand=True, padx=10, pady=5)
        vsb.pack(side="right", fill="y", before=self.tree)
        hsb.pack(side="bottom", fill="x")

        for path, reason in failed_items:
            self.tree.insert("", "end", values=(path, reason))

        btn_close = ttk.Button(self, text="Kapat", command=self.destroy)
        btn_close.pack(pady=10)


class PhoneFolderDialog(tk.Toplevel):
    """ADB ile Android cihazda klasör seçmek için düzenli dialog"""
    def __init__(self, parent):
        super().__init__(parent)
        self.title("📱 Telefon Klasörü Seç")
        self.geometry("700x600")
        self.transient(parent)
        self.grab_set()
        
        self.selected_path = None
        self.current_path = get_android_base_path()
        self.history = [self.current_path]
        self.history_index = 0
        
        main_frame = ttk.Frame(self)
        main_frame.pack(fill=tk.BOTH, expand=True, padx=10, pady=10)
        
        info_frame = ttk.Frame(main_frame)
        info_frame.pack(fill=tk.X, pady=(0, 10))
        
        ttk.Label(info_frame, text="📂 Mevcut Klasör:", font=("Segoe UI", 9, "bold")).pack(side=tk.LEFT)
        self.path_label = ttk.Label(info_frame, text=self.current_path, font=("Segoe UI", 9), foreground="blue")
        self.path_label.pack(side=tk.LEFT, padx=(5, 0))
        
        btn_frame = ttk.Frame(main_frame)
        btn_frame.pack(fill=tk.X, pady=(0, 10))
        
        ttk.Button(btn_frame, text="⬅ Geri", command=self._go_back).pack(side=tk.LEFT, padx=2)
        ttk.Button(btn_frame, text="⬆ Yukarı", command=self._go_up).pack(side=tk.LEFT, padx=2)
        ttk.Button(btn_frame, text="🔄 Yenile", command=self._load_folders).pack(side=tk.LEFT, padx=2)
        ttk.Button(btn_frame, text="📁 Ana Dizin", command=self._go_home).pack(side=tk.LEFT, padx=2)
        ttk.Button(btn_frame, text="🔍 Müzik Bul", command=self._find_music).pack(side=tk.LEFT, padx=2)
        
        quick_frame = ttk.Frame(main_frame)
        quick_frame.pack(fill=tk.X, pady=(0, 10))
        
        ttk.Label(quick_frame, text="Hızlı Erişim:", font=("Segoe UI", 9)).pack(side=tk.LEFT, padx=(0, 5))
        
        quick_paths = [
            ("📱 Ana Dizin", get_android_base_path()),
            ("🎵 Music", "/storage/emulated/0/Music"),
            ("📥 Download", "/storage/emulated/0/Download"),
            ("📥 Download/Music", "/storage/emulated/0/Download/Music"),
            ("🎧 Podcasts", "/storage/emulated/0/Podcasts"),
        ]
        
        for label, path in quick_paths:
            ttk.Button(quick_frame, text=label, command=lambda p=path: self._quick_go(p)).pack(side=tk.LEFT, padx=2)
        
        tree_frame = ttk.Frame(main_frame)
        tree_frame.pack(fill=tk.BOTH, expand=True)
        
        self.tree = ttk.Treeview(tree_frame, columns=("type",), show="tree", selectmode="browse")
        self.tree.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        
        scrollbar = ttk.Scrollbar(tree_frame, orient=tk.VERTICAL, command=self.tree.yview)
        scrollbar.pack(side=tk.RIGHT, fill=tk.Y)
        self.tree.configure(yscrollcommand=scrollbar.set)
        
        status_frame = ttk.Frame(main_frame)
        status_frame.pack(fill=tk.X, pady=(10, 0))
        
        self.status_label = ttk.Label(status_frame, text="Klasörler yükleniyor...", font=("Segoe UI", 9))
        self.status_label.pack(side=tk.LEFT)
        
        action_frame = ttk.Frame(main_frame)
        action_frame.pack(fill=tk.X, pady=(10, 0))
        
        ttk.Button(action_frame, text="✅ Seç", command=self._select_folder).pack(side=tk.RIGHT, padx=5)
        ttk.Button(action_frame, text="❌ İptal", command=self.destroy).pack(side=tk.RIGHT, padx=5)
        
        self._load_folders()
        self.tree.bind("<Double-1>", self._on_double_click)
        self.bind("<Return>", lambda e: self._select_folder())
        self.bind("<Escape>", lambda e: self.destroy())
        self.bind("<BackSpace>", lambda e: self._go_up())
        self.tree.focus_set()
    
    def _load_folders(self):
        for item in self.tree.get_children():
            self.tree.delete(item)
        
        self.status_label.config(text=f"📂 {self.current_path} taranıyor...")
        self.path_label.config(text=self.current_path)
        self.update()
        
        try:
            directories = get_android_directories_with_adb(self.current_path)
            
            if not directories:
                self.tree.insert("", "end", text="📁 (Klasör bulunamadı)", values=("empty",))
                self.status_label.config(text="⚠️ Klasör bulunamadı veya erişilemiyor")
                return
            
            for dir_name in directories:
                self.tree.insert("", "end", text=f"📁 {dir_name}", values=("folder", dir_name))
            
            self.status_label.config(text=f"📂 {len(directories)} klasör bulundu")
            
        except Exception as e:
            log_error_with_context("Klasör listeleme hatası", {"error": str(e)})
            self.status_label.config(text=f"❌ Hata: {str(e)[:50]}")
            self.tree.insert("", "end", text="❌ Hata oluştu", values=("error",))
    
    def _go_up(self):
        if self.current_path and self.current_path != '/':
            new_path = os.path.dirname(self.current_path)
            if new_path and new_path != self.current_path:
                self.current_path = new_path
                self._add_history()
                self._load_folders()
    
    def _go_back(self):
        if self.history_index > 0:
            self.history_index -= 1
            self.current_path = self.history[self.history_index]
            self._load_folders()
    
    def _go_home(self):
        home = get_android_base_path()
        if home != self.current_path:
            self.current_path = home
            self._add_history()
            self._load_folders()
    
    def _find_music(self):
        music_path = find_android_music_path()
        if music_path != self.current_path:
            self.current_path = music_path
            self._add_history()
            self._load_folders()
            messagebox.showinfo("🔍 Bulundu", f"Müzik klasörü:\n{music_path}")
    
    def _quick_go(self, path: str):
        if test_android_path(path):
            if path != self.current_path:
                self.current_path = path
                self._add_history()
                self._load_folders()
        else:
            messagebox.showwarning("Uyarı", f"Klasör mevcut değil:\n{path}")
    
    def _add_history(self):
        self.history = self.history[:self.history_index + 1]
        if self.current_path != self.history[-1]:
            self.history.append(self.current_path)
            self.history_index = len(self.history) - 1
    
    def _on_double_click(self, event):
        selection = self.tree.selection()
        if not selection:
            return
        
        item = selection[0]
        values = self.tree.item(item, "values")
        
        if values and len(values) > 1 and values[0] == "folder":
            folder_name = values[1]
            new_path = f"{self.current_path}/{folder_name}"
            self.current_path = new_path
            self._add_history()
            self._load_folders()
    
    def _select_folder(self):
        selection = self.tree.selection()
        if not selection:
            selection = (self.tree.focus(),)
        
        if selection and selection[0]:
            item = selection[0]
            values = self.tree.item(item, "values")
            
            if values and len(values) > 1 and values[0] == "folder":
                folder_name = values[1]
                self.selected_path = f"{self.current_path}/{folder_name}"
            else:
                self.selected_path = self.current_path
        else:
            self.selected_path = self.current_path
        
        self.destroy()


class MusicArchiveSyncApp:
    ALL_EXTENSIONS = ['.mp3', '.flac', '.wav', '.m4a', '.ogg', '.aac', '.wma', '.alac', '.mp4', '.mkv', '.gif', '.tif', '.jpg', '.pdf', '.txt']
    BUFFER_OPTIONS = {
        "1 MB": 1 * 1024 * 1024,
        "4 MB": 4 * 1024 * 1024,
        "8 MB (Önerilen)": 8 * 1024 * 1024,
        "16 MB (Hızlı)": 16 * 1024 * 1024
    }

    def __init__(self, root: tk.Tk):
        self.root = root
        self.root.title("MusicArchiveSync V-2.6 (Andorid MTP/ADB Tools Destekli)")

        logger.info(f"🚀 Uygulama başlatıldı - {APP_NAME} v1.0")
        logger.info(f"📁 Uygulama dizini: {BASE_DIR}")
        logger.info(f"📁 Log dosyası: {LOG_FILE}")

        window_width = 1280
        window_height = 620
        screen_width = self.root.winfo_screenwidth()
        screen_height = self.root.winfo_screenheight()
        center_x = int((screen_width - window_width) / 2)
        center_y = int((screen_height - window_height) / 2)

        self.root.geometry(f"{window_width}x{window_height}+{center_x}+{center_y}")
        self.root.minsize(1050, 560)

        self.gui_queue = queue.Queue()
        self.stop_event = threading.Event()
        self.last_progress_time = 0
        self.running = True
        self._after_id = None

        self.sources = [
            {"default_label": "PC Arşivi", "label": "PC Arşivi", "path": "", "mtp_obj": None, "mtp_folder_path_list": [], "android_base_path": None, "is_android_target": False, "is_mtp_source": False, "data": {}},
            {"default_label": "USB Bellek", "label": "USB Bellek", "path": "", "mtp_obj": None, "mtp_folder_path_list": [], "android_base_path": None, "is_android_target": False, "is_mtp_source": False, "data": {}},
            {"default_label": "Telefon (ADB)", "label": "Telefon (ADB)", "path": "", "mtp_obj": None, "mtp_folder_path_list": [], "android_base_path": None, "is_android_target": False, "is_mtp_source": False, "data": {}}
        ]

        self.ext_vars: Dict[str, tk.BooleanVar] = {}
        self.var_check_size = tk.BooleanVar(value=True)
        self.var_auto_recompare = tk.BooleanVar(value=True)
        self.var_verbose_logging = tk.BooleanVar(value=False)
        
        self.var_sync_mode = tk.BooleanVar(value=False)
        self.var_sync_keep_existing = tk.BooleanVar(value=False)
        self.sync_source_index = tk.IntVar(value=0)
        self.sync_radios = []
        self.radio_frame = None
        self.sync_keep_existing_cb = None
        
        self.all_rel_paths: Set[str] = set()
        self.taskbar_progress = WindowsTaskbarProgress()

        self._build_ui()
        self._load_config()
        self.root.protocol("WM_DELETE_WINDOW", self._on_close)
        # Pencere oluştuktan sonra görev çubuğu HWND bağla
        self.root.after(200, lambda: self.taskbar_progress.bind(self.root))
        
        self._process_gui_queue()
        self.lbl_status.config(text=f"Uygulama Dizini: {BASE_DIR} | Hazır.")

    def _build_ui(self):
        top_frame = ttk.LabelFrame(self.root, text=" Sürücü / Dizin Seçimleri ve Filtreler ", padding=10)
        top_frame.pack(fill=tk.X, padx=10, pady=5)

        self.label_entries = []
        self.path_entries = []

        left_sources_frame = ttk.Frame(top_frame)
        left_sources_frame.grid(row=0, column=0, sticky=tk.N)

        for idx, src in enumerate(self.sources):
            lbl_entry = ttk.Entry(left_sources_frame, width=13)
            lbl_entry.insert(0, src["default_label"])
            lbl_entry.grid(row=idx, column=0, padx=(0, 5), pady=3)
            self.label_entries.append(lbl_entry)

            path_entry = ttk.Entry(left_sources_frame, width=40)
            path_entry.grid(row=idx, column=1, padx=5, pady=3)
            self.path_entries.append(path_entry)

            if idx in (0, 1):
                ttk.Button(
                    left_sources_frame,
                    text="Klasör Seç",
                    command=lambda i=idx: self._browse_folder(i)
                ).grid(row=idx, column=2, padx=2)
            else:
                phone_button_frame = ttk.Frame(left_sources_frame)
                phone_button_frame.grid(row=idx, column=2, padx=2, sticky=tk.N)

                ttk.Button(
                    phone_button_frame,
                    text="📱 ADB ile Telefon Seç",
                    command=lambda i=idx: self._browse_phone(i)
                ).pack(fill=tk.X)

                ttk.Button(
                    phone_button_frame,
                    text="📱 MTP ile Telefon Seç",
                    command=lambda i=idx: self._browse_mtp(i)
                ).pack(fill=tk.X, pady=(2, 0))

        sync_frame = ttk.Frame(left_sources_frame)
        sync_frame.grid(row=3, column=0, columnspan=3, pady=(10, 0), sticky=tk.W)

        sync_cb = ttk.Checkbutton(
            sync_frame,
            text="EŞİTLEME / SENKRONİZASYON MODU \nSeçilen kaynaktaki verileri asıl alarak diğerlerini eşitler.",
            variable=self.var_sync_mode,
            command=self._toggle_sync_mode
        )
        sync_cb.pack(side=tk.TOP, anchor=tk.W)

        # Kaynak seçimi, eşitleme seçeneğinin hemen altında.
        self.radio_frame = ttk.Frame(sync_frame)
        self.radio_frame.pack(side=tk.TOP, fill=tk.X, anchor=tk.W, pady=(1, 0))

        self.sync_radios = []
        for i in range(3):
            rb = ttk.Radiobutton(
                self.radio_frame,
                text=f"Kaynak {i+1}",
                variable=self.sync_source_index,
                value=i,
                state=tk.DISABLED
            )
            rb.pack(side=tk.LEFT, padx=(5, 8))
            self.sync_radios.append(rb)

        # Aynı isimli farklı boyutlu dosya seçeneği, kaynak seçiminin altında.
        self.sync_keep_existing_frame = ttk.Frame(sync_frame)
        self.sync_keep_existing_frame.pack(side=tk.TOP, fill=tk.X, anchor=tk.W, pady=(2, 0))

        self.sync_keep_existing_cb = ttk.Checkbutton(
            self.sync_keep_existing_frame,
            text="Aynı isimli farklı boyutlu dosyaları yeniden adlandır (KORU) → (2), (3)...",
            variable=self.var_sync_keep_existing,
            command=self._save_config,
            state=tk.DISABLED
        )
        self.sync_keep_existing_cb.pack(side=tk.LEFT, padx=(5, 0))

        self.btn_compare = ttk.Button(top_frame, text="Kolay Mod Karşılaştır", command=self._start_comparison_thread)
        self.btn_compare.grid(row=0, column=1, padx=10, pady=3, sticky=tk.NSEW)

        right_panel = ttk.Frame(top_frame)
        right_panel.grid(row=0, column=2, padx=(5, 0), sticky=tk.NSEW)

        ext_frame = ttk.LabelFrame(right_panel, text=" Taranacak Dosya Formatları ", padding=5)
        ext_frame.pack(fill=tk.BOTH, expand=True)

        for idx, ext in enumerate(self.ALL_EXTENSIONS):
            var = tk.BooleanVar(value=True)
            self.ext_vars[ext] = var
            r = idx % 3
            c = idx // 3
            cb = ttk.Checkbutton(ext_frame, text=ext, variable=var, command=self._save_config)
            cb.grid(row=r, column=c, padx=4, pady=1, sticky=tk.W)

        settings_frame = ttk.Frame(right_panel, padding=(0, 4, 0, 0))
        settings_frame.pack(fill=tk.X)

        ttk.Label(settings_frame, text="Buffer (PC/USB):").pack(side=tk.LEFT, padx=(2, 2))
        self.combo_buffer = ttk.Combobox(settings_frame, values=list(self.BUFFER_OPTIONS.keys()), state="readonly", width=14)
        self.combo_buffer.set("8 MB (Önerilen)")
        self.combo_buffer.pack(side=tk.LEFT, padx=(0, 8))
        self.combo_buffer.bind("<<ComboboxSelected>>", lambda e: self._save_config())

        cb_size = ttk.Checkbutton(settings_frame, text="Boyut Doğrula", variable=self.var_check_size, command=self._save_config)
        cb_size.pack(side=tk.LEFT, padx=(0, 5))

        cb_auto = ttk.Checkbutton(settings_frame, text="Oto. Karşılaştır", variable=self.var_auto_recompare, command=self._save_config)
        cb_auto.pack(side=tk.LEFT, padx=(0, 5))

        cb_verbose = ttk.Checkbutton(settings_frame, text="Ayrıntılı Log (DEBUG)", variable=self.var_verbose_logging, command=self._on_verbose_log_toggle)
        cb_verbose.pack(side=tk.LEFT)

        # Alt çubuk ÖNCE pack edilir (side=BOTTOM).
        # ttk.Progressbar bazı Windows temalarında neredeyse görünmez olduğu için
        # Canvas tabanlı, her zaman görünür bir çubuk kullanılıyor.
        bottom_frame = ttk.Frame(self.root, padding=5)
        bottom_frame.pack(fill=tk.X, side=tk.BOTTOM)

        prog_row = ttk.Frame(bottom_frame)
        prog_row.pack(fill=tk.X, pady=(0, 4))

        self.progress_max = 100.0
        self.progress_value = 0.0
        self.progress_canvas = tk.Canvas(
            prog_row,
            height=18,
            highlightthickness=1,
            highlightbackground="#888888",
            bg="#e0e0e0",
            bd=0,
        )
        self.progress_canvas.pack(side=tk.LEFT, fill=tk.X, expand=True)
        self.progress_rect = self.progress_canvas.create_rectangle(
            0, 0, 0, 18, fill="#2e86de", width=0
        )
        self.lbl_progress_pct = ttk.Label(prog_row, text="0%", width=5, anchor=tk.E)
        self.lbl_progress_pct.pack(side=tk.RIGHT, padx=(6, 0))

        def _on_progress_resize(event):
            self._redraw_progress()
        self.progress_canvas.bind("<Configure>", _on_progress_resize)

        self.lbl_status = ttk.Label(bottom_frame, text="Hazır.", relief=tk.SUNKEN, anchor=tk.W)
        self.lbl_status.pack(fill=tk.X, pady=2)

        btn_frame = ttk.Frame(bottom_frame)
        btn_frame.pack(fill=tk.X, pady=3)

        mid_frame = ttk.LabelFrame(self.root, text=" Eksik Dosyalar Matrixi ", padding=5)
        mid_frame.pack(fill=tk.BOTH, expand=True, padx=10, pady=2)

        self.tree_missing = self._create_matrix_treeview(mid_frame)

        ttk.Button(btn_frame, text="Eksikleri Otomatik İşaretle", command=self._auto_select_missing).pack(side=tk.LEFT, padx=5)
        ttk.Button(btn_frame, text="LOG DOSYASINI AÇ", command=self._open_log_file).pack(side=tk.LEFT, padx=5)
        ttk.Button(btn_frame, text="Info", command=self._show_info_dialog).pack(side=tk.LEFT, padx=5)
        ttk.Button(btn_frame, text="Log Klasörünü Aç", command=self._open_log_folder).pack(side=tk.LEFT, padx=5)

        ttk.Frame(btn_frame, width=20).pack(side=tk.LEFT)

        self.btn_sync_update = ttk.Button(
            btn_frame, 
            text="📋 GÜNCELLE (Seçili Dosyalar)", 
            command=self._start_sync_or_update
        )
        self.btn_sync_update.pack(side=tk.LEFT, padx=5)

        self.btn_cancel = ttk.Button(btn_frame, text="İPTAL ET", command=self._cancel_operation, state=tk.DISABLED)
        self.btn_cancel.pack(side=tk.RIGHT, padx=5)

    def _toggle_sync_mode(self):
        is_enabled = self.var_sync_mode.get()
        state = tk.NORMAL if is_enabled else tk.DISABLED
        
        for rb in self.sync_radios:
            rb.config(state=state)


        if self.sync_keep_existing_cb is not None:
            self.sync_keep_existing_cb.config(state=state)

        if hasattr(self, 'btn_compare'):
            if is_enabled:
                self.btn_compare.config(text="Eşitleme\n  Modu\nKarşılaştır")
            else:
                self.btn_compare.config(text="   Kolay\n   Mod\nKarşılaştır")

        if hasattr(self, 'btn_sync_update'):
            if is_enabled:
                self.btn_sync_update.config(text="🔄 EŞİTLE (Kaynak->Hedefler)")
            else:
                self.btn_sync_update.config(text="📋 GÜNCELLE (Seçili Dosyalar)")
        
        if is_enabled:
            for i, src in enumerate(self.sources):
                if src["path"]:
                    self.sync_source_index.set(i)
                    break
            if self.all_rel_paths:
                self._populate_matrix_ui()

    def _on_verbose_log_toggle(self):
        set_logger_level(self.var_verbose_logging.get())
        self._save_config()

    def _open_log_file(self):
        try:
            if LOG_FILE.exists():
                if sys.platform == "win32":
                    os.startfile(LOG_FILE)
                elif sys.platform == "darwin":
                    subprocess.run(["open", str(LOG_FILE)])
                else:
                    subprocess.run(["xdg-open", str(LOG_FILE)])
            else:
                messagebox.showinfo("Bilgi", "Henüz oluşturulmuş bir log dosyası bulunamadı.")
        except Exception as e:
            messagebox.showerror("Hata", f"Log dosyası açılamadı: {e}")

    def _show_info_dialog(self):
        messagebox.showinfo("Bilgi", "MusicArchiveSyncV-2.6\nDeveloped by Hüseyin Dilki\n2026\nTürkiye\nAll Rights Reserved.")

    def _open_log_folder(self):
        try:
            log_dir = LOG_FILE.parent
            log_dir.mkdir(parents=True, exist_ok=True)
            if sys.platform == "win32":
                os.startfile(log_dir)
            elif sys.platform == "darwin":
                subprocess.run(["open", str(log_dir)])
            else:
                subprocess.run(["xdg-open", str(log_dir)])
        except Exception as e:
            messagebox.showerror("Hata", f"Log klasörü açılamadı: {e}")

    def _create_matrix_treeview(self, parent_frame: ttk.LabelFrame) -> ttk.Treeview:
        columns = ("c1", "c2", "c3", "rel_path")
        tree = ttk.Treeview(parent_frame, columns=columns, show="headings", selectmode="extended")
        
        tree.heading("c1", text=f"[{self.sources[0]['label']}]")
        tree.heading("c2", text=f"[{self.sources[1]['label']}]")
        tree.heading("c3", text=f"[{self.sources[2]['label']}]")
        tree.heading("rel_path", text="Eksik Dosya Adı / Göreli Yolu")

        tree.column("c1", width=120, anchor=tk.CENTER)
        tree.column("c2", width=120, anchor=tk.CENTER)
        tree.column("c3", width=120, anchor=tk.CENTER)
        tree.column("rel_path", width=650, anchor=tk.W)

        scrollbar = ttk.Scrollbar(parent_frame, orient=tk.VERTICAL, command=tree.yview)
        tree.configure(yscroll=scrollbar.set)
        
        tree.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        scrollbar.pack(side=tk.RIGHT, fill=tk.Y)

        tree.bind("<ButtonRelease-1>", self._on_tree_click)
        return tree

    def _get_selected_extensions(self) -> Set[str]:
        return {ext for ext, var in self.ext_vars.items() if var.get()}

    def _get_selected_buffer_bytes(self) -> int:
        selected_text = self.combo_buffer.get()
        return self.BUFFER_OPTIONS.get(selected_text, 8 * 1024 * 1024)

    def post_gui_task(self, task_type: str, data=None):
        self.gui_queue.put((task_type, data))

    def _redraw_progress(self):
        """Canvas ilerleme çubuğunu yeniden çiz."""
        try:
            w = max(1, int(self.progress_canvas.winfo_width()))
            h = max(1, int(self.progress_canvas.winfo_height()))
            frac = 0.0
            if self.progress_max and self.progress_max > 0:
                frac = max(0.0, min(1.0, float(self.progress_value) / float(self.progress_max)))
            fill_w = int(w * frac)
            self.progress_canvas.coords(self.progress_rect, 0, 0, fill_w, h)
            pct = int(round(frac * 100))
            self.lbl_progress_pct.config(text=f"{pct}%")
        except Exception:
            pass

    def _set_progress(self, value, maximum=None):
        if maximum is not None:
            self.progress_max = float(maximum) if maximum else 100.0
        self.progress_value = float(value) if value is not None else 0.0
        self._redraw_progress()
        # Windows görev çubuğu ilerleme
        try:
            if hasattr(self, "taskbar_progress") and self.taskbar_progress.enabled:
                self.taskbar_progress.set_progress(self.progress_value, self.progress_max)
        except Exception:
            pass

    def _process_gui_queue(self):
        """GUI kuyruğunu işler - OPTİMİZE EDİLDİ (100 ms)"""
        try:
            if not self.running or not self.root.winfo_exists():
                return
        except (tk.TclError, AttributeError):
            self.running = False
            return
            
        try:
            while True:
                task_type, data = self.gui_queue.get_nowait()
                if task_type == "STATUS":
                    try:
                        self.lbl_status.config(text=str(data))
                    except tk.TclError:
                        self.running = False
                        return
                elif task_type == "PROGRESS_SETUP":
                    try:
                        self._set_progress(0, maximum=data if data else 100)
                    except tk.TclError:
                        self.running = False
                        return
                elif task_type == "PROGRESS_UPDATE":
                    now = time.time()
                    if now - self.last_progress_time >= 0.1:
                        try:
                            self._set_progress(data)
                            self.last_progress_time = now
                        except tk.TclError:
                            self.running = False
                            return
                elif task_type == "POPULATE_MATRIX":
                    try:
                        self._populate_matrix_ui()
                    except tk.TclError:
                        self.running = False
                        return
                elif task_type == "UPDATE_FINISHED":
                    try:
                        self._on_update_finished(*data)
                    except tk.TclError:
                        self.running = False
                        return

        except queue.Empty:
            pass
        finally:
            if self.running:
                try:
                    if self.root.winfo_exists():
                        self._after_id = self.root.after(100, self._process_gui_queue)
                except (tk.TclError, AttributeError):
                    self.running = False

    def _save_config(self):
        try:
            cfgdata = {
                "sources": [],
                "active_extensions": {ext: var.get() for ext, var in self.ext_vars.items()},
                "selected_buffer": self.combo_buffer.get(),
                "check_size": self.var_check_size.get(),
                "auto_recompare": self.var_auto_recompare.get(),
                "verbose_logging": self.var_verbose_logging.get(),
                "sync_mode": self.var_sync_mode.get(),
                "sync_source": self.sync_source_index.get(),
                "sync_keep_existing": self.var_sync_keep_existing.get(),
            }

            for i in range(3):
                src = self.sources[i]
                display_path = self.path_entries[i].get().strip()

                is_mtp = bool(src.get("is_mtp_source"))
                is_adb = bool(src.get("is_android_target")) and not is_mtp
                if is_mtp:
                    phone_mode = "mtp"
                elif is_adb:
                    phone_mode = "adb"
                else:
                    phone_mode = None

                # Telefon bu oturumda bağlı değil ama config yedeği var
                cfg_phone = src.get("_config_phone") or {}
                if not phone_mode and cfg_phone.get("phone_mode"):
                    phone_mode = cfg_phone["phone_mode"]
                    is_mtp = phone_mode == "mtp"
                    is_adb = phone_mode == "adb"
                    path_to_save = cfg_phone.get("path") or ""
                    android_base = cfg_phone.get("android_base_path")
                    mtp_list = list(cfg_phone.get("mtp_folder_path_list") or [])
                elif phone_mode:
                    path_to_save = display_path or (src.get("path") or "")
                    android_base = src.get("android_base_path")
                    mtp_list = list(src.get("mtp_folder_path_list") or []) if is_mtp else []
                else:
                    # Yerel: kutu doluysa onu; boşsa (USB yok) önceki config yolunu koru
                    path_to_save = display_path or (src.get("_config_path") or "")
                    android_base = None
                    mtp_list = []

                entry = {
                    "label": self.label_entries[i].get().strip(),
                    "path": path_to_save,
                    "phone_mode": phone_mode,
                    "android_base_path": android_base if phone_mode else None,
                    "mtp_folder_path_list": mtp_list if is_mtp else [],
                    "is_android_target": is_adb,
                    "is_mtp_source": is_mtp,
                }
                cfgdata["sources"].append(entry)

            with open(CONFIG_FILE, "w", encoding="utf-8") as f:
                json.dump(cfgdata, f, ensure_ascii=False, indent=4)
        except Exception as e:
            log_error_with_context("Ayarlar kaydedilirken hata", {"error": str(e)})

    def _load_config(self):
        if not CONFIG_FILE.exists():
            return
        try:
            with open(CONFIG_FILE, "r", encoding="utf-8") as f:
                cfgdata = json.load(f)

            sources_info = cfgdata.get("sources", [])
            for i in range(min(len(sources_info), 3)):
                info = sources_info[i]
                lbl = info.get("label", "")
                pth = (info.get("path") or "").strip()
                phone_mode = info.get("phone_mode")  # "adb" | "mtp" | None
                # Eski config uyumu: bayraklardan mode çıkar
                if not phone_mode:
                    if info.get("is_mtp_source"):
                        phone_mode = "mtp"
                    elif info.get("is_android_target"):
                        phone_mode = "adb"

                if lbl:
                    self.label_entries[i].delete(0, tk.END)
                    self.label_entries[i].insert(0, lbl)

                # Sıfırla
                self.sources[i]["mtp_obj"] = None
                self.sources[i]["mtp_folder_path_list"] = []
                self.sources[i]["android_base_path"] = None
                self.sources[i]["is_android_target"] = False
                self.sources[i]["is_mtp_source"] = False
                self.sources[i]["path"] = ""
                self.sources[i]["data"] = {}
                self.path_entries[i].delete(0, tk.END)

                if phone_mode == "mtp":
                    path_list = list(info.get("mtp_folder_path_list") or [])
                    display = pth or (f"[MTP] {'/'.join(path_list[-2:])}" if path_list else "[MTP]")
                    android_path = info.get("android_base_path")
                    phone_cfg = {
                        "phone_mode": "mtp",
                        "path": display,
                        "android_base_path": android_path,
                        "mtp_folder_path_list": path_list,
                    }
                    if path_list and is_mtp_path_available(path_list):
                        self.sources[i]["is_mtp_source"] = True
                        self.sources[i]["is_android_target"] = False
                        self.sources[i]["mtp_folder_path_list"] = path_list
                        self.sources[i]["android_base_path"] = android_path
                        self.sources[i]["path"] = display
                        self.path_entries[i].insert(0, display)
                        logger.info(f"Config MTP yüklendi [{i}]: {path_list}")
                    else:
                        # Telefon/MTP yok: sessizce atla, config bilgisi korunsun
                        self.sources[i]["_config_phone"] = phone_cfg
                        logger.warning(f"Config MTP erişilemiyor, atlandı [{i}]: {path_list}")
                elif phone_mode == "adb":
                    android_path = info.get("android_base_path")
                    if not pth and android_path:
                        _rel = ""
                        for _prefix in (
                            "/storage/emulated/0/",
                            "/storage/emulated/0",
                            "/sdcard/",
                            "/sdcard",
                            "/storage/self/primary/",
                            "/storage/self/primary",
                        ):
                            if android_path.startswith(_prefix) or android_path == _prefix.rstrip("/"):
                                _rel = android_path[len(_prefix.rstrip("/")):].strip("/")
                                break
                        _folder = _rel if _rel else (os.path.basename(android_path) or "Telefon")
                        display = f"📱 ADB - {_folder}"
                    else:
                        display = pth or "📱 ADB - Telefon"
                    phone_cfg = {
                        "phone_mode": "adb",
                        "path": display,
                        "android_base_path": android_path,
                        "mtp_folder_path_list": [],
                    }
                    if android_path and is_adb_device_available():
                        self.sources[i]["is_android_target"] = True
                        self.sources[i]["is_mtp_source"] = False
                        self.sources[i]["android_base_path"] = android_path
                        self.sources[i]["mtp_folder_path_list"] = []
                        self.sources[i]["path"] = display
                        self.path_entries[i].insert(0, display)
                        logger.info(f"Config ADB yüklendi [{i}]: {android_path}")
                    else:
                        self.sources[i]["_config_phone"] = phone_cfg
                        logger.warning(f"Config ADB cihaz yok, atlandı [{i}]: {android_path}")
                elif pth:
                    # Yerel / USB
                    if is_special_source_path(pth) or is_android_path(pth):
                        # Eski kayıt: etiket var ama phone_mode yok → sadece göster, aktif bayrak yok
                        self.sources[i]["path"] = pth
                        self.path_entries[i].insert(0, pth)
                    elif is_local_path_available(pth):
                        self.sources[i]["path"] = pth
                        self.path_entries[i].insert(0, pth)
                    else:
                        # USB/klasör yok: kutuyu boş bırak (karşılaştırmaya girmez).
                        # _config_path ile config'te saklanır; sürücü takılınca yeniden yüklenir.
                        self.sources[i]["_config_path"] = pth
                        logger.warning(f"Config yolu erişilemiyor, atlandı [{i}]: {pth}")

            ext_info = cfgdata.get("active_extensions", {})
            for ext, is_checked in ext_info.items():
                if ext in self.ext_vars:
                    self.ext_vars[ext].set(is_checked)

            saved_buf = cfgdata.get("selected_buffer", "")
            if saved_buf in self.BUFFER_OPTIONS:
                self.combo_buffer.set(saved_buf)

            if "check_size" in cfgdata:
                self.var_check_size.set(cfgdata["check_size"])

            if "auto_recompare" in cfgdata:
                self.var_auto_recompare.set(cfgdata["auto_recompare"])

            if "verbose_logging" in cfgdata:
                is_verb = cfgdata["verbose_logging"]
                self.var_verbose_logging.set(is_verb)
                set_logger_level(is_verb)

            if "sync_mode" in cfgdata:
                self.var_sync_mode.set(cfgdata["sync_mode"])
                self._toggle_sync_mode()

            if "sync_keep_existing" in cfgdata:
                self.var_sync_keep_existing.set(bool(cfgdata["sync_keep_existing"]))

            self._toggle_sync_mode()

            if "sync_source" in cfgdata:
                self.sync_source_index.set(cfgdata["sync_source"])

            self._update_tree_headers()
        except Exception as e:
            log_error_with_context("Ayarlar yüklenirken hata", {"error": str(e)})

    def _on_close(self):
        """Uygulama kapatılırken çağrılır"""
        try:
            self.running = False
            
            if hasattr(self, '_after_id') and self._after_id:
                try:
                    self.root.after_cancel(self._after_id)
                except:
                    pass
            
            self.stop_event.set()
            self._save_config()

            try:
                if hasattr(self, "taskbar_progress"):
                    self.taskbar_progress.clear()
            except Exception:
                pass
            
            try:
                adb_path = find_adb()
                if adb_path:
                    subprocess.run([adb_path, "kill-server"], 
                                  capture_output=True, timeout=5,
                                  creationflags=CREATE_NO_WINDOW)
                    logger.info("🧹 ADB server uygulama kapanışında temizlendi")
            except subprocess.TimeoutExpired:
                logger.warning("⚠️ ADB kill-server zaman aşımı, devam ediliyor...")
            except Exception as e:
                logger.warning(f"ADB kapanış temizlik hatası: {e}")
            
            while not self.gui_queue.empty():
                try:
                    self.gui_queue.get_nowait()
                except queue.Empty:
                    break
                    
        except Exception as e:
            log_error_with_context("Kapatma hatası", {"error": str(e)})
        finally:
            try:
                logging.shutdown()
                self.root.destroy()
            except:
                pass

    def _update_tree_headers(self):
        for i in range(3):
            user_label = self.label_entries[i].get().strip() or self.sources[i]["default_label"]
            self.sources[i]["label"] = user_label
            self.tree_missing.heading(f"c{i+1}", text=f"[{user_label}]")
            
            if i < len(self.sync_radios):
                self.sync_radios[i].config(text=user_label)

    def _browse_folder(self, idx: int):
        path = filedialog.askdirectory(title=f"{self.label_entries[idx].get().strip()} Klasörünü Seçin")
        if path:
            self.sources[idx]["path"] = path
            self.sources[idx]["mtp_obj"] = None
            self.sources[idx]["mtp_folder_path_list"] = []
            self.sources[idx]["android_base_path"] = None
            self.sources[idx]["is_android_target"] = False
            self.sources[idx]["is_mtp_source"] = False
            self.sources[idx].pop("_config_path", None)
            self.sources[idx].pop("_config_phone", None)
            self.path_entries[idx].delete(0, tk.END)
            self.path_entries[idx].insert(0, path)
            self._save_config()

    def _browse_mtp(self, idx: int):
        """Windows Shell üzerinden MTP telefon klasörü seçer."""
        if not HAS_PYWIN32:
            messagebox.showerror(
                "Hata",
                "MTP seçimi için 'pywin32' kütüphanesi gereklidir."
            )
            return

        initialized = False
        try:
            pythoncom.CoInitialize()
            initialized = True

            shell = win32com.client.Dispatch("Shell.Application")
            folder = shell.BrowseForFolder(
                int(self.root.winfo_id()),
                "Telefon Klasörünü Seçin:",
                0,
                17
            )

            if not folder:
                return

            items = folder.Items()
            folder_obj = (
                items.Item().GetFolder
                if items.Count > 0
                else folder.Self.GetFolder
            )
            if not folder_obj:
                folder_obj = folder.Self.GetFolder
            if not folder_obj:
                messagebox.showerror("Hata", "Seçilen MTP klasörüne erişilemedi.")
                return

            path_list = extract_mtp_hierarchy_names(folder_obj)
            resolved_android_path = resolve_android_base_path(folder_obj)

            # Gösterimde yalnızca son klasör adı değil, göreli yolu yaz (örn. Download/Music)
            _rel = ""
            if resolved_android_path:
                for _prefix in (
                    "/storage/emulated/0/",
                    "/storage/emulated/0",
                    "/sdcard/",
                    "/sdcard",
                    "/storage/self/primary/",
                    "/storage/self/primary",
                ):
                    if resolved_android_path.startswith(_prefix) or resolved_android_path == _prefix.rstrip("/"):
                        _rel = resolved_android_path[len(_prefix.rstrip("/")):].strip("/")
                        break
            if _rel:
                display_title = f"[MTP] {_rel}"
            elif path_list:
                display_title = f"[MTP] {'/'.join(path_list[-2:]) if len(path_list) >= 2 else path_list[-1]}"
            else:
                display_title = f"[MTP] {folder.Title}"

            self.sources[idx]["path"] = display_title
            self.sources[idx]["mtp_obj"] = folder_obj
            self.sources[idx]["mtp_folder_path_list"] = path_list
            self.sources[idx]["android_base_path"] = resolved_android_path
            # MTP seçimi: tüm kaynak/hedef işlemleri yalnızca MTP protokolü ile yapılır (ADB yok).
            self.sources[idx]["is_android_target"] = False
            self.sources[idx]["is_mtp_source"] = True

            self.path_entries[idx].delete(0, tk.END)
            self.path_entries[idx].insert(0, display_title)

            logger.info(f"Seçilen MTP klasör zinciri: {path_list}")
            logger.info(f"Çözümlenen Android yolu: {resolved_android_path}")

            self.sources[idx].pop("_config_path", None)
            self.sources[idx].pop("_config_phone", None)
            self._save_config()

        except Exception as e:
            log_error_with_context(
                "MTP telefon dizini seçme hatası", {"error": str(e)}
            )
            messagebox.showerror("MTP Hatası", f"Telefon klasörü seçilemedi.\n\n{e}")
        finally:
            if initialized:
                pythoncom.CoUninitialize()

    def _browse_phone(self, idx: int):
        adb_path = find_adb()
        if not adb_path:
            messagebox.showerror("Hata", "ADB bulunamadı!\nLütfen adb.exe dosyasını tools klasörüne koyun.")
            return
        
        adb_ok, adb_msg = check_adb()
        if not adb_ok:
            messagebox.showerror("ADB Bağlantı Hatası", adb_msg)
            return
        
        device = wait_for_adb_device(timeout=5)
        if not device:
            messagebox.showerror("Hata", "ADB cihazı bulunamadı!\nLütfen telefonun bağlı olduğundan emin olun.")
            return
        
        music_path = find_android_music_path()
        
        dialog = PhoneFolderDialog(self.root)
        self.root.wait_window(dialog)
        
        if dialog.selected_path:
            selected_path = dialog.selected_path
        else:
            selected_path = music_path
        
        self.sources[idx]["path"] = f"[ADB] {device}"
        self.sources[idx]["mtp_obj"] = None
        self.sources[idx]["mtp_folder_path_list"] = []
        self.sources[idx]["is_mtp_source"] = False
        self.sources[idx]["android_base_path"] = selected_path
        self.sources[idx]["is_android_target"] = True
        self.sources[idx].pop("_config_path", None)
        self.sources[idx].pop("_config_phone", None)

        # Gösterimde yalnızca son klasör adı değil, depolama köküne göre göreli yol (örn. Download/Music)
        _rel = ""
        for _prefix in (
            "/storage/emulated/0/",
            "/storage/emulated/0",
            "/sdcard/",
            "/sdcard",
            "/storage/self/primary/",
            "/storage/self/primary",
        ):
            if selected_path.startswith(_prefix) or selected_path == _prefix.rstrip("/"):
                _rel = selected_path[len(_prefix.rstrip("/")):].strip("/")
                break
        folder_display = _rel if _rel else (os.path.basename(selected_path) or "Ana Dizin")
        self.path_entries[idx].delete(0, tk.END)
        self.path_entries[idx].insert(0, f"📱 {device} - {folder_display}")

        self._save_config()

    def _on_tree_click(self, event):
        tree = event.widget
        region = tree.identify("region", event.x, event.y)
        if region == "cell":
            col = tree.identify_column(event.x)
            if col in ("#1", "#2", "#3"):
                col_idx = int(col.replace("#", "")) - 1
                item_id = tree.identify_row(event.y)
                if item_id:
                    vals = list(tree.item(item_id, "values"))
                    curr = vals[col_idx]
                    
                    # FAZLA DOSYA: [SİL] ↔ [ ]
                    # EKSİK / FARKLI BOYUT / normal: [X] ↔ [ ]
                    vals_description = str(vals[3]) if len(vals) > 3 else ""
                    is_extra_row = vals_description.startswith("⚠️ FAZLA DOSYA:")

                    if is_extra_row:
                        if "[SİL]" in curr:
                            vals[col_idx] = curr.replace("[SİL]", "[ ]")
                            tree.item(item_id, values=vals)
                        elif "[ ]" in curr:
                            vals[col_idx] = curr.replace("[ ]", "[SİL]")
                            tree.item(item_id, values=vals)
                    else:
                        if "[X]" in curr:
                            vals[col_idx] = curr.replace("[X]", "[ ]")
                            tree.item(item_id, values=vals)
                        elif "[ ]" in curr:
                            vals[col_idx] = curr.replace("[ ]", "[X]")
                            tree.item(item_id, values=vals)
                    # Diğer durumlar (✔, ---) değişmez

    def _auto_select_missing(self):
        """Eksik / fazla satırlarda seçimleri aç-kapa (toggle).

        Seçilmemiş varsa → tümünü işaretle ([X] / [SİL]).
        Hepsi seçiliyse → tümünün işaretini kaldır ([ ]).
        """
        children = self.tree_missing.get_children()
        if not children:
            return

        any_unselected = False
        for item_id in children:
            vals = list(self.tree_missing.item(item_id, "values"))
            if len(vals) < 4:
                continue
            is_extra = str(vals[3]).startswith("⚠️ FAZLA DOSYA:")
            for i in range(3):
                cell = str(vals[i])
                if is_extra:
                    if "[ ]" in cell and "[SİL]" not in cell:
                        any_unselected = True
                        break
                else:
                    if "[ ]" in cell and "[X]" not in cell:
                        any_unselected = True
                        break
            if any_unselected:
                break

        select_all = any_unselected

        for item_id in children:
            vals = list(self.tree_missing.item(item_id, "values"))
            if len(vals) < 4:
                continue
            is_extra = str(vals[3]).startswith("⚠️ FAZLA DOSYA:")
            for i in range(3):
                cell = str(vals[i])
                if is_extra:
                    if select_all:
                        if "[ ]" in cell and "[SİL]" not in cell:
                            vals[i] = cell.replace("[ ]", "[SİL]")
                    else:
                        if "[SİL]" in cell:
                            vals[i] = cell.replace("[SİL]", "[ ]")
                else:
                    if select_all:
                        if "[ ]" in cell and "[X]" not in cell:
                            vals[i] = cell.replace("[ ]", "[X]")
                    else:
                        if "[X]" in cell:
                            vals[i] = cell.replace("[X]", "[ ]")
            self.tree_missing.item(item_id, values=vals)

    def _cancel_operation(self):
        if messagebox.askyesno("İptal Onayı", "Devam eden işlem iptal edilsin mi?"):
            self.stop_event.set()
            self.btn_cancel.config(state=tk.DISABLED)
            self.post_gui_task("STATUS", "⏹️ İptal isteği gönderildi, bekleniyor...")
            self.root.update()

    def _start_comparison_thread(self):
        self._update_tree_headers()
        self._save_config()

        for idx in range(3):
            visible = self.path_entries[idx].get().strip()
            # ADB/MTP: path_entries etiket; asıl path sources içinde / android_base_path
            if self.sources[idx].get("is_mtp_source") or self.sources[idx].get("is_android_target"):
                if visible:
                    self.sources[idx]["path"] = visible
            else:
                self.sources[idx]["path"] = visible
            lbl = self.label_entries[idx].get().strip()
            if lbl:
                self.sources[idx]["label"] = lbl

        # Yerel/USB ve telefon (ADB/MTP) erişilemiyorsa sessizce devre dışı
        for idx in range(3):
            src = self.sources[idx]
            p = (src.get("path") or "").strip()

            # --- MTP ---
            if src.get("is_mtp_source"):
                path_list = src.get("mtp_folder_path_list") or []
                if not path_list or not is_mtp_path_available(path_list):
                    src["_config_phone"] = {
                        "phone_mode": "mtp",
                        "path": p or self.path_entries[idx].get().strip(),
                        "android_base_path": src.get("android_base_path"),
                        "mtp_folder_path_list": list(path_list),
                    }
                    src["is_mtp_source"] = False
                    src["is_android_target"] = False
                    src["mtp_folder_path_list"] = []
                    src["android_base_path"] = None
                    src["path"] = ""
                    src["mtp_obj"] = None
                    src["data"] = {}
                    self.path_entries[idx].delete(0, tk.END)
                    logger.warning(f"MTP erişilemiyor, karşılaştırma dışı [{idx}]: {path_list}")
                continue

            # --- ADB ---
            if src.get("is_android_target"):
                android_path = src.get("android_base_path")
                if not android_path or not is_adb_device_available():
                    src["_config_phone"] = {
                        "phone_mode": "adb",
                        "path": p or self.path_entries[idx].get().strip(),
                        "android_base_path": android_path,
                        "mtp_folder_path_list": [],
                    }
                    src["is_android_target"] = False
                    src["is_mtp_source"] = False
                    src["android_base_path"] = None
                    src["path"] = ""
                    src["data"] = {}
                    self.path_entries[idx].delete(0, tk.END)
                    logger.warning(f"ADB cihaz yok, karşılaştırma dışı [{idx}]: {android_path}")
                continue

            # --- Yerel / USB ---
            if not p:
                continue
            if is_special_source_path(p) or is_android_path(p):
                continue
            if not is_local_path_available(p):
                src["_config_path"] = p
                src["path"] = ""
                src["data"] = {}
                self.path_entries[idx].delete(0, tk.END)
                logger.warning(f"Yerel yol erişilemiyor, karşılaştırma dışı [{idx}]: {p}")

        # Eşitleme modu: seçili kaynak klasörü zorunlu — yoksa karşılaştırma başlamasın
        if self.var_sync_mode.get():
            source_idx = self.sync_source_index.get()
            if source_idx < 0 or source_idx > 2:
                messagebox.showwarning(
                    "Eşitleme kaynağı seçilmedi",
                    "Eşitleme modu açık. Lütfen kaynak olarak hangi satırın kullanılacağını seçin."
                )
                return
            source = self.sources[source_idx]
            source_path = (source.get("path") or "").strip()
            is_android = (
                source.get("is_android_target", False)
                or source.get("is_mtp_source", False)
                or is_android_path(source_path)
            )
            if not source_path and not (is_android and (source.get("android_base_path") or source.get("mtp_folder_path_list"))):
                label = source.get("label") or f"Kaynak {source_idx + 1}"
                messagebox.showwarning(
                    "Eşitleme kaynağı eksik",
                    f"Eşitleme modu açık ve kaynak olarak [{label}] seçili.\n\n"
                    f"Bu satır için klasör yolu boş veya erişilemiyor.\n"
                    f"Lütfen önce 'Klasör Seç' ile kaynak klasörü belirleyin.\n\n"
                    f"Karşılaştırma başlatılmadı."
                )
                return

        # Aktif kaynaklar: erişilebilir yerel + bağlı ADB/MTP
        active_sources = []
        for i, s in enumerate(self.sources):
            visible_path = self.path_entries[i].get().strip()
            if s.get("is_mtp_source") and (s.get("mtp_folder_path_list") or visible_path):
                active_sources.append(i)
            elif s.get("is_android_target") and s.get("android_base_path"):
                active_sources.append(i)
            elif visible_path and is_local_path_available(visible_path):
                active_sources.append(i)

        if len(active_sources) < 2:
            messagebox.showwarning(
                "Uyarı",
                "Karşılaştırma yapmak için bir kaynak ve bir hedef seçmelisiniz."
            )
            return

        selected_exts = self._get_selected_extensions()
        if not selected_exts:
            messagebox.showwarning("Uyarı", "Lütfen taranacak en az bir dosya formatı seçin.")
            return

        self.stop_event.clear()
        self.btn_compare.config(state=tk.DISABLED)
        self.btn_cancel.config(state=tk.NORMAL)
        
        check_size = self.var_check_size.get()
        thread = threading.Thread(target=self._run_comparison, args=(selected_exts, check_size), daemon=True)
        thread.start()

    def _run_comparison(self, valid_extensions: Set[str], check_size: bool):
        try:
            self.all_rel_paths.clear()

            for idx, src in enumerate(self.sources):
                if self.stop_event.is_set():
                    break

                if not src["path"]:
                    src["data"] = {}
                    continue

                self.post_gui_task("STATUS", f"[{src['label']}] taranıyor...")

                # MTP ile seçilmiş telefon kaynak olarak kullanılıyorsa
                # Windows Shell/COM üzerinden taranır. Telefon hedefi olarak
                # kullanıldığında ise mevcut ADB mekanizması aynen devam eder.
                if src.get("is_mtp_source", False):
                    mtp_path_list = src.get("mtp_folder_path_list", [])
                    if not mtp_path_list and src.get("mtp_obj") is None:
                        src["data"] = {}
                        self.post_gui_task(
                            "STATUS",
                            f"[{src['label']}] MTP klasör bilgisi bulunamadı."
                        )
                        continue

                    scanner = MTPScanner()
                    src["data"] = scanner.scan(
                        src.get("path", ""),
                        valid_extensions=valid_extensions,
                        check_size=check_size,
                        mtp_folder_obj=src.get("mtp_obj"),
                        mtp_folder_path_list=mtp_path_list,
                        status_callback=lambda msg: self.post_gui_task("STATUS", msg),
                        stop_event=self.stop_event
                    )
                    data = src["data"]
                    sized = sum(1 for it in data.values() if it.size and it.size > 0)
                    unsized = len(data) - sized
                    logger.info(
                        f"📊 {src['label']} MTP taraması: {len(data)} dosya "
                        f"(boyut okunan: {sized}, bilinmeyen: {unsized})"
                    )
                    if check_size and data and sized == 0:
                        logger.warning(
                            "⚠️ MTP taramasında hiçbir dosya boyutu okunamadı. "
                            "Boyut karşılaştırması güvenilir olmayabilir."
                        )

                else:
                    is_android = src.get("is_android_target", False) or "[ADB]" in src["path"]
                    
                    if is_android:
                        android_path = src.get("android_base_path")
                        if not android_path:
                            android_path = get_android_base_path()
                            logger.warning(f"⚠️ Android yolu bulunamadı, varsayılan kullanılıyor: {android_path}")
                            self.post_gui_task("STATUS", f"⚠️ Varsayılan Android yolu kullanılıyor: {android_path}")
                    
                        logger.info(f"📂 Android tarama yolu: {android_path}")
                    
                        scanner = ADBScanner()
                        src["data"] = scanner.scan(
                            android_path,
                            valid_extensions=valid_extensions,
                            check_size=check_size,
                            mtp_folder_obj=None, 
                            status_callback=lambda msg: self.post_gui_task("STATUS", msg),
                            stop_event=self.stop_event
                        )
                    
                        logger.info(f"📊 {src['label']} taraması: {len(src['data'])} dosya bulundu")
                    
                    else:
                        local_path = src["path"]
                        if not is_local_path_available(local_path):
                            logger.warning(
                                f"Yerel yol erişilemiyor, tarama atlandı: "
                                f"[{src['label']}] {local_path}"
                            )
                            src["data"] = {}
                        else:
                            scanner = LocalScanner()
                            src["data"] = scanner.scan(
                                local_path,
                                valid_extensions=valid_extensions,
                                check_size=check_size,
                                mtp_folder_obj=None,
                                status_callback=lambda msg: self.post_gui_task("STATUS", msg),
                                stop_event=self.stop_event
                            )

                self.all_rel_paths.update(src["data"].keys())

            if not self.stop_event.is_set():
                self.post_gui_task("STATUS", "Matrix sonuçları oluşturuluyor...")
                self.post_gui_task("POPULATE_MATRIX")
            else:
                self.post_gui_task("STATUS", "Tarama iptal edildi.")
            
        except Exception as e:
            log_error_with_context("Karşılaştırma hatası", {"error": str(e)})
            self.post_gui_task("STATUS", f"Hata: {str(e)}")

    def _populate_matrix_ui(self):
        for item in self.tree_missing.get_children():
            self.tree_missing.delete(item)

        missing_count = 0
        active_source_count = sum(1 for s in self.sources if s["path"])
        check_size = self.var_check_size.get()
        
        sync_mode = self.var_sync_mode.get()
        sync_source = self.sync_source_index.get() if sync_mode else -1

        all_paths = set()
        for src in self.sources:
            all_paths.update(src["data"].keys())
        
        extra_files = []
        if sync_mode and sync_source >= 0:
            source_data = self.sources[sync_source]["data"]
            for i in range(3):
                if i == sync_source or not self.sources[i]["path"]:
                    continue
                target_data = self.sources[i]["data"]
                for rel_path, item in target_data.items():
                    if rel_path not in source_data:
                        extra_files.append((i, rel_path, item))

        for rel_path in sorted(list(all_paths)):
            items = [self.sources[i]["data"].get(rel_path) for i in range(3)]
            present_indices = [i for i, item in enumerate(items) if item is not None]

            # EŞİTLEME MODU: FAZLA ile aynı uyarı formatı (EKSİK / FARKLI BOYUT)
            if sync_mode and sync_source >= 0:
                if items[sync_source] is None:
                    continue

                src_item = items[sync_source]
                src_size_str = format_file_size(src_item.size) if src_item.size > 0 else ""

                for i in range(3):
                    if i == sync_source or not self.sources[i]["path"]:
                        continue

                    target_label = self.sources[i]["label"]
                    tgt_item = items[i]

                    if tgt_item is None:
                        # Kaynakta var, hedefte yok
                        row = ["---", "---", "---"]
                        row[sync_source] = f"{src_size_str} ✔" if src_size_str else "✔"
                        row[i] = "[X]"
                        row.append(f"⚠️ EKSİK DOSYA: [{target_label}] {rel_path}")
                        self.tree_missing.insert("", tk.END, values=row, tags=("missing",))
                        missing_count += 1
                    elif check_size and src_item.size > 0 and tgt_item.size > 0:
                        if tgt_item.size != src_item.size:
                            tgt_size_str = format_file_size(tgt_item.size)
                            row = ["---", "---", "---"]
                            row[sync_source] = f"{src_size_str} ✔" if src_size_str else "✔"
                            row[i] = f"{tgt_size_str} [X]" if tgt_size_str else "[X]"
                            row.append(
                                f"⚠️ FARKLI BOYUT: [{target_label}] {rel_path} "
                                f"(kaynak={src_item.size} B, hedef={tgt_item.size} B)"
                            )
                            self.tree_missing.insert("", tk.END, values=row, tags=("size_diff",))
                            missing_count += 1
                    elif check_size and src_item.size > 0 and tgt_item.size <= 0:
                        # MTP bazen boyut döndürmez — eşit sayma, kullanıcı seçebilsin
                        row = ["---", "---", "---"]
                        row[sync_source] = f"{src_size_str} ✔" if src_size_str else "✔"
                        row[i] = "? [X]"
                        row.append(
                            f"⚠️ BOYUT BELİRSİZ: [{target_label}] {rel_path} "
                            f"(hedef boyutu okunamadı, kaynak={src_item.size} B)"
                        )
                        self.tree_missing.insert("", tk.END, values=row, tags=("size_unknown",))
                        missing_count += 1
                continue

            # GÜNCELLE MODU
            size_mismatch = False
            size_unknown = False
            if check_size and len(present_indices) > 1:
                valid_sizes = [items[i].size for i in present_indices if items[i].size > 0]
                if len(valid_sizes) > 1 and len(set(valid_sizes)) > 1:
                    size_mismatch = True
                sizes_all = [items[i].size for i in present_indices]
                if any(s > 0 for s in sizes_all) and any(s <= 0 for s in sizes_all):
                    size_unknown = True

            if len(present_indices) >= active_source_count and not size_mismatch and not size_unknown:
                continue

            missing_count += 1
            row = []
            for i in range(3):
                if not self.sources[i]["path"]:
                    row.append("---")
                elif items[i] is not None:
                    size_bytes = items[i].size
                    if size_bytes > 0:
                        if size_mismatch:
                            others = [
                                items[j].size for j in present_indices
                                if j != i and items[j] is not None and items[j].size > 0
                            ]
                            if others and size_bytes not in others:
                                row.append(f"{format_file_size(size_bytes)} [ ]")
                            else:
                                row.append(f"{format_file_size(size_bytes)} [VAR]")
                        else:
                            row.append(f"{format_file_size(size_bytes)} [VAR]")
                    else:
                        row.append("? [VAR]" if size_unknown else "[VAR]")
                else:
                    row.append("[ ]")

            if size_mismatch:
                row.append(f"⚠️ FARKLI BOYUT: {rel_path}")
            elif size_unknown:
                row.append(f"⚠️ BOYUT BELİRSİZ: {rel_path}")
            else:
                row.append(rel_path)
            self.tree_missing.insert("", tk.END, values=row)

        # FAZLA DOSYALAR (sadece Eşitleme modunda)
        if sync_mode and extra_files:
            for target_idx, rel_path, item in extra_files:
                target_label = self.sources[target_idx]["label"]
                size_bytes = item.size
                size_str = format_file_size(size_bytes) if size_bytes > 0 else ""
                
                row = ["---", "---", "---"]
                # Hedef sütununa boyut + [SİL] işareti koy
                row[target_idx] = f"{size_str} [SİL]" if size_str else "[SİL]"
                row.append(f"⚠️ FAZLA DOSYA: [{target_label}] {rel_path}")
                self.tree_missing.insert("", tk.END, values=row, tags=("extra",))
                missing_count += 1

        self.btn_compare.config(state=tk.NORMAL)
        self.btn_cancel.config(state=tk.DISABLED)
        
        if missing_count == 0:
            if sync_mode:
                self.post_gui_task("STATUS", "✅ Eşitleme tamamlandı. Tüm hedefler kaynakla senkronize! (0 fark)")
            else:
                self.post_gui_task("STATUS", "✅ Karşılaştırma tamamlandı. Tüm dosyalar mevcut! (0 eksik)")
        else:
            if sync_mode:
                self.post_gui_task(
                    "STATUS",
                    f"📊 Eşitleme karşılaştırması tamamlandı. "
                    f"Toplam {missing_count} satır (eksik / farklı boyut / fazla dosya)."
                )
            else:
                self.post_gui_task("STATUS", f"📊 Karşılaştırma tamamlandı. Toplam {missing_count} eksik/farklı dosya bulundu.")

    @staticmethod
    def _parse_matrix_rel_path(description: str) -> Optional[str]:
        """Uyarı satırından (EKSİK / FARKLI BOYUT / FAZLA) göreli yolu çıkarır."""
        text = str(description or "").strip()
        if not text:
            return None
        for prefix in (
            "⚠️ FAZLA DOSYA:",
            "⚠️ EKSİK DOSYA:",
            "⚠️ FARKLI BOYUT:",
            "⚠️ BOYUT BELİRSİZ:",
        ):
            if text.startswith(prefix):
                text = text[len(prefix):].strip()
                if text.startswith("[") and "]" in text:
                    text = text.split("]", 1)[1].strip()
                # "dosya.mp3 (kaynak=123 B, hedef=456 B)" → yalnız göreli yol
                if " (kaynak=" in text:
                    text = text.split(" (kaynak=", 1)[0].strip()
                elif " (hedef " in text:
                    text = text.split(" (hedef ", 1)[0].strip()
                # Genel: sondaki " ( ... )" boyutu/notu temizle
                if text.endswith(")") and " (" in text:
                    # yalnızca boyut/not parantezi ise kırp
                    head, _, tail = text.rpartition(" (")
                    if any(k in tail.lower() for k in ("kaynak", "hedef", "b)", "byte")):
                        text = head.strip()
                return text or None
        # Normal matrix satırı: açıklama zaten göreli yol
        if text.startswith("⚠️"):
            return None
        return text

    def _get_sync_ui_selections(self) -> Tuple[Set[Tuple[int, str]], Set[Tuple[int, str]]]:
        """Matrix'teki gerçek kullanıcı seçimlerini toplar.

        EŞİTLEME modunda aktarım/silme kararı kullanıcının matrix'te
        bıraktığı [X] ve [SİL] işaretlerine göre verilir.
        """
        selected_copy = set()
        selected_delete = set()

        for item_id in self.tree_missing.get_children():
            vals = list(self.tree_missing.item(item_id, "values"))
            if len(vals) < 4:
                continue

            description = str(vals[3])
            rel_path = self._parse_matrix_rel_path(description)
            if not rel_path:
                continue

            for target_idx in range(3):
                cell = str(vals[target_idx])
                if "[X]" in cell:
                    selected_copy.add((target_idx, rel_path))
                if "[SİL]" in cell:
                    selected_delete.add((target_idx, rel_path))

        return selected_copy, selected_delete

    def _prepare_sync_tasks(self, source_idx: int, target_indices: List[int]) -> Tuple[List, List]:
        """Eşitleme görevlerini matrix'teki kullanıcı seçimlerine göre hazırlar."""
        source = self.sources[source_idx]
        source_data = source["data"]
        check_size = self.var_check_size.get()
        selected_copy, selected_delete = self._get_sync_ui_selections()

        tasks = []
        delete_tasks = []

        # Sadece matrix'te [X] bırakılmış hedeflere kopyala/güncelle.
        for rel_path, source_item in source_data.items():
            for target_idx in target_indices:
                if (target_idx, rel_path) not in selected_copy:
                    continue

                target_data = self.sources[target_idx].get("data", {})
                target_item = target_data.get(rel_path)

                if target_item is None:
                    tasks.append((source_item, target_idx, "yeni"))
                elif check_size and source_item.size > 0 and target_item.size > 0 and source_item.size != target_item.size:
                    action_type = "numaralı" if self.var_sync_keep_existing.get() else "güncelle"
                    tasks.append((source_item, target_idx, action_type))
                elif check_size and source_item.size > 0 and target_item.size <= 0:
                    action_type = "numaralı" if self.var_sync_keep_existing.get() else "güncelle"
                    tasks.append((source_item, target_idx, action_type))

        # Sadece matrix'te [SİL] bırakılmış fazla dosyaları sil.
        for target_idx in target_indices:
            target_data = self.sources[target_idx].get("data", {})
            for rel_path, item in target_data.items():
                if rel_path not in source_data and (target_idx, rel_path) in selected_delete:
                    delete_tasks.append((target_idx, rel_path, item))

        return tasks, delete_tasks

    def _start_sync_thread(self):
        """Eşitleme işlemini başlat"""
        if not self.var_sync_mode.get():
            messagebox.showwarning("Uyarı", "Önce 'Eşitleme Modu'nu aktif edin!")
            return
        
        if not self.all_rel_paths:
            messagebox.showwarning("Uyarı", "Önce 'KARŞILAŞTIR' butonuna tıklayarak dosyaları tarayın!")
            return

        # Ekrandaki kutular ile sources[] senkron — eski path kalmasın
        for idx in range(3):
            self.sources[idx]["path"] = self.path_entries[idx].get().strip()
            lbl = self.label_entries[idx].get().strip()
            if lbl:
                self.sources[idx]["label"] = lbl
        
        source_idx = self.sync_source_index.get()
        source = self.sources[source_idx]
        source_path = (source.get("path") or "").strip()
        is_android = source.get("is_android_target", False) or is_android_path(source_path)

        # Eşitleme: kaynak klasörü kutuda da boşsa işlemi başlatma (eski sources path'e güvenme)
        if not source_path and not (is_android and source.get("android_base_path")):
            messagebox.showwarning(
                "Eşitleme kaynağı eksik",
                f"Kaynak [{source.get('label', source_idx + 1)}] için klasör seçilmemiş.\n\n"
                "Lütfen önce 'Klasör Seç' ile kaynak klasörü belirleyin."
            )
            return

        if not source["data"]:
            messagebox.showerror("Hata", f"Kaynak {source['label']} boş veya taranmamış!")
            return

        target_indices = [
            i for i in range(3)
            if i != source_idx and (
                self.sources[i]["path"]
                or self.sources[i].get("is_android_target")
                or self.sources[i].get("is_mtp_source")
            )
        ]
        
        if not target_indices:
            messagebox.showwarning(
                "Eşitleme için hedef seçilmedi",
                "Eşitleme işlemi için en az 2 giriş seçilmelidir.\n\n"
                "Bir kaynak ve en az bir hedef belirleyin."
            )
            return
        
        tasks, delete_tasks = self._prepare_sync_tasks(source_idx, target_indices)
        
        if not tasks and not delete_tasks:
            messagebox.showinfo("Bilgi", "Eşitleme için herhangi bir dosya seçilmedi.")
            return

        # Onay metninde yalnızca gerçekten görev olan hedefleri göster
        actual_target_indices = sorted(set(
            [tgt for _, tgt, _ in tasks] + [tgt for tgt, _, _ in delete_tasks]
        ))
        
        has_android_target = any(
            self.sources[i].get("is_android_target", False)
            or self.sources[i].get("is_mtp_source", False)
            for i in actual_target_indices
        )
        update_count = sum(1 for _, _, t in tasks if t == "güncelle")
        numbered_count = sum(1 for _, _, t in tasks if t == "numaralı")
        new_count = sum(1 for _, _, t in tasks if t == "yeni")
        targets_label = ", ".join(self.sources[i]["label"] for i in actual_target_indices)

        logger.info(
            f"Eşitleme onay öncesi: yeni={new_count}, güncelle={update_count}, "
            f"numaralı={numbered_count}, sil={len(delete_tasks)}, "
            f"tasks={len(tasks)}, hedefler={targets_label}"
        )

        # Tek onay akışı:
        # Önceden silme + kopya için ardışık 2-3 messagebox vardı; birlikteyken
        # işlem hiç başlamıyordu (uzun metin / ikinci dialog iptali).
        if delete_tasks:
            dialog = ConfirmDeleteDialog(self.root, delete_tasks, self.sources)
            self.root.wait_window(dialog)
            if not dialog.result:
                logger.info("Eşitleme iptal: silme detay onayı hayır")
                return

        # Yalnız silme: detay diyaloğu yeterli.
        # Kopya/güncelle varsa (tek veya sil ile birlikte) kısa özet onay.
        if tasks:
            summary = (
                f"Kaynak: [{source['label']}]\n"
                f"Hedefler: {targets_label}\n\n"
                f"• Yeni eklenecek: {new_count}\n"
                f"• Güncellenecek: {update_count}\n"
                f"• Numaralı kopya: {numbered_count}\n"
                f"• Silinecek: {len(delete_tasks)}\n\n"
                "Devam etmek istiyor musunuz?"
            )
            title = "Eşitleme Onayı (Sil + Kopyala)" if delete_tasks else "Kopyalama Onayı"
            if not messagebox.askyesno(title, summary):
                logger.info("Eşitleme iptal: kopya özet onayı hayır")
                return

        self.stop_event.clear()
        self.btn_sync_update.config(state=tk.DISABLED)
        self.btn_compare.config(state=tk.DISABLED)
        self.btn_cancel.config(state=tk.NORMAL)
        
        buffer_bytes = self._get_selected_buffer_bytes()
        check_size = self.var_check_size.get()
        
        self.post_gui_task("PROGRESS_SETUP", 100)
        
        thread = threading.Thread(
            target=self._run_sync,
            args=(tasks, delete_tasks, buffer_bytes, check_size, source_idx, target_indices),
            daemon=True
        )
        thread.start()

    def _run_sync(self, tasks, delete_tasks, buffer_bytes, check_size, source_idx, target_indices):
        """Eşitleme işlemini çalıştırır"""
        sync_keep_existing = self.var_sync_keep_existing.get()
        report_manager = SyncReportManager()
        copy_success_count = 0
        update_success_count = 0
        delete_success_count = 0
        error_count = 0
        was_cancelled = False
        failed_items = []
        
        total_tasks = len(tasks) + len(delete_tasks)
        # Boyut Doğrula kapalıysa taramada size=-1 gelir; kopya öncesi yerel boyutları doldur.
        for item, _, _ in tasks:
            if item.size <= 0 and not item.is_mtp and not is_android_path(item.full_source_path):
                try:
                    if os.path.exists(item.full_source_path):
                        item.size = os.path.getsize(item.full_source_path)
                except Exception:
                    pass
        total_bytes = sum(max(0, item.size) for item, _, _ in tasks)
        copied_bytes = 0
        start_time = time.time()
        
        # MTP bayraklarını path / path_list üzerinden zorunlu senkronize et
        # (eski oturum veya varsayılan is_android_target=True kalmasın)
        for i, s in enumerate(self.sources):
            p = (s.get("path") or "")
            pl = s.get("mtp_folder_path_list") or []
            if p.startswith("[MTP]") or pl:
                s["is_mtp_source"] = True
                s["is_android_target"] = False
            logger.info(
                f"SRC[{i}] label={s.get('label')!r} path={p!r} "
                f"mtp={s.get('is_mtp_source')} adb={s.get('is_android_target')} "
                f"path_list={pl}"
            )
        
        logger.info("MTP-SYNC-ENGINE v3 (mtp-delete-fix)")
        logger.info(f"🔄 Eşitleme başlatıldı - Kaynak: {self.sources[source_idx]['label']}")
        logger.info(f"🛡️ Farklı boyutlu aynı isimli dosyaları koru: {'AÇIK' if sync_keep_existing else 'KAPALI'}")
        logger.info(f"📊 Kopyalanacak: {len(tasks)} dosya, Silinecek: {len(delete_tasks)} dosya")
        
        # Yalnızca gerçek ADB hedefleri/kaynakları — MTP seçimi ADB gerektirmez
        def _is_pure_adb_source(src_dict) -> bool:
            if src_dict.get("is_mtp_source"):
                return False
            p = (src_dict.get("path") or "")
            if p.startswith("[MTP]") or (src_dict.get("mtp_folder_path_list") or []):
                return False
            return bool(src_dict.get("is_android_target", False))

        has_android = any(
            (
                _is_pure_adb_source(self.sources[tgt_idx])
            )
            or (
                is_android_path(src.full_source_path)
                and not src.is_mtp
            )
            for src, tgt_idx, _ in tasks
        ) or any(
            _is_pure_adb_source(self.sources[tgt_idx])
            for tgt_idx, _, _ in delete_tasks
        )
        logger.info(f"has_android(ADB zorunlu)={has_android}")
        
        android_target_path = None
        for idx in target_indices:
            if self.sources[idx].get("is_android_target", False) and self.sources[idx].get("android_base_path"):
                android_target_path = self.sources[idx]["android_base_path"]
                break
        
        if has_android:
            self.post_gui_task("STATUS", "ADB bağlantısı kontrol ediliyor...")
            adb_ok, adb_msg = check_adb()
            if not adb_ok:
                self.post_gui_task("UPDATE_FINISHED", (0, len(tasks), False, f"ADB Hatası: {adb_msg}", [], report_manager, False))
                return
            
            device = wait_for_adb_device(timeout=10)
            if not device:
                self.post_gui_task("UPDATE_FINISHED", (0, len(tasks), False, "ADB Cihazı bulunamadı!", [], report_manager, False))
                return
        
        for target_idx, rel_path, item in delete_tasks:
            if self.stop_event.is_set():
                was_cancelled = True
                break
            
            target_src = self.sources[target_idx]
            self.post_gui_task("STATUS", f"🗑️ Siliniyor: [{target_src['label']}] {item.name}")
            
            path_str = (target_src.get("path") or "")
            path_list = target_src.get("mtp_folder_path_list") or []
            # MTP: bayrak, [MTP] etiketi veya kayıtlı klasör zinciri
            is_mtp_target = bool(
                target_src.get("is_mtp_source", False)
                or path_str.startswith("[MTP]")
                or path_list
            )
            is_android_target = (
                target_src.get("is_android_target", False)
                and not is_mtp_target
            )
            
            logger.info(
                f"Silme dalı: mtp={is_mtp_target} adb={is_android_target} "
                f"path={path_str!r} path_list={path_list}"
            )
            
            if is_mtp_target:
                # Yalnızca MTP protokolü ile sil — ADB kullanılmaz
                if not path_list:
                    error_count += 1
                    failed_items.append((
                        f"[{target_src['label']}] {rel_path}",
                        "MTP klasör zinciri yok — 'MTP ile Telefon Seç' ile yeniden seçin"
                    ))
                    logger.error("MTP silme: path_list boş")
                else:
                    ok_del, del_msg = MTPFolderOps.delete_file_by_rel(
                        path_list=path_list,
                        rel_path=rel_path,
                        fallback_folder=target_src.get("mtp_obj"),
                    )
                    if ok_del:
                        self.post_gui_task("STATUS", f"🗑️ Silindi (MTP): {item.name}")
                        logger.info(f"🗑️ Silindi (MTP): {rel_path} — {del_msg}")
                        report_manager.log_delete(target_src["label"], item.name)
                        delete_success_count += 1
                    else:
                        error_count += 1
                        failed_items.append((f"[{target_src['label']}] {rel_path}", del_msg or "MTP silme başarısız"))
                        logger.error(f"MTP silme başarısız: {rel_path} — {del_msg}")
            elif is_android_target or is_android_path(target_src.get("path", "")):
                adb_path = find_adb()
                if adb_path:
                    device = get_adb_device()
                    if device:
                        cmd = [adb_path, "-s", device, "shell", f"rm -f {quote_path(item.full_source_path)}"]
                        rm_result = subprocess.run(cmd, capture_output=True, timeout=10, creationflags=CREATE_NO_WINDOW)
                        if rm_result.returncode == 0:
                            self.post_gui_task("STATUS", f"🗑️ Silindi (Telefon): {item.name}")
                            logger.info(f"🗑️ Silindi (Android): {item.full_source_path}")
                            report_manager.log_delete(target_src["label"], item.name)
                            delete_success_count += 1
                        else:
                            error_count += 1
                            failed_items.append((f"[{target_src['label']}] {rel_path}", "Telefonda silme başarısız"))
                    else:
                        error_count += 1
                        failed_items.append((f"[{target_src['label']}] {rel_path}", "ADB cihazı yok"))
                else:
                    error_count += 1
                    failed_items.append((f"[{target_src['label']}] {rel_path}", "ADB bulunamadı"))
            else:
                target_path = Path(target_src["path"]) / rel_path
                if target_path.exists():
                    try:
                        target_path.unlink()
                        self.post_gui_task("STATUS", f"🗑️ Silindi (PC): {target_path.name}")
                        logger.info(f"🗑️ Silindi (PC): {target_path}")
                        report_manager.log_delete(target_src["label"], target_path.name)
                        delete_success_count += 1
                    except Exception as e:
                        error_count += 1
                        failed_items.append((f"[{target_src['label']}] {rel_path}", str(e)))
            
            target_src["data"].pop(rel_path, None)
        
        for idx, (source_item, target_idx, action_type) in enumerate(tasks, 1):
            if self.stop_event.is_set():
                was_cancelled = True
                break
            
            target_src = self.sources[target_idx]
            
            def progress_cb(chunk_bytes, speed):
                nonlocal copied_bytes
                copied_bytes += chunk_bytes
                if total_bytes > 0:
                    overall_pct = min(100.0, (copied_bytes / total_bytes) * 100)
                else:
                    # Boyut yoksa dosya sırasına göre ilerleme
                    overall_pct = min(100.0, (idx / max(1, total_tasks)) * 100)
                self.post_gui_task("PROGRESS_UPDATE", overall_pct)
                
                elapsed = time.time() - start_time
                if elapsed > 1.0 and speed > 0 and total_bytes > 0:
                    remaining = max(0, total_bytes - copied_bytes)
                    eta = (remaining / (1024 * 1024)) / speed
                    eta_str = f"{int(eta//60):02d}:{int(eta%60):02d}"
                    self.post_gui_task("STATUS", 
                        f"Eşitleniyor ({idx}/{total_tasks}): {source_item.name} -> [{target_src['label']}] | "
                        f"{speed:.2f} MB/s | ETA: {eta_str}")
            
            if action_type == "yeni":
                action_label = "Yeni"
            elif action_type == "numaralı":
                action_label = "Numaralı kopya"
            else:
                action_label = "Güncelle"
            self.post_gui_task("STATUS", 
                f"[{action_label}] {source_item.name} -> [{target_src['label']}] ({idx}/{total_tasks})")
            
            ok, msg = SafeCopyEngine.copy_file_with_retry(
                source_item=source_item,
                target_src_dict=target_src,
                check_size=check_size,
                buffer_size=buffer_bytes,
                max_retries=3,
                stop_event=self.stop_event,
                progress_callback=progress_cb,
                sync_mode=True,
                sync_keep_existing=sync_keep_existing
            )

            # Her dosya bitince çubuğu en azından dosya sırasına göre güncelle
            if total_bytes <= 0:
                self.post_gui_task("PROGRESS_UPDATE", min(100.0, (idx / max(1, total_tasks)) * 100))
            elif source_item.size > 0 and ok:
                # byte bazlı zaten progress_cb ile geliyor; yine de üst sınır koru
                pass
            
            if ok:
                if "atlandı" not in msg:
                    reported_name = source_item.name
                    for prefix in (
                        "Kopyalandı: ",
                        "MTP'den Aktarıldı: ",
                        "ADB ile Başarıyla Kopyalandı ve Doğrulandı: ",
                    ):
                        if msg.startswith(prefix):
                            reported_name = msg[len(prefix):].strip()
                            break
                    report_action = action_type if action_type in ("yeni", "numaralı", "güncelle") else "yeni"
                    report_manager.log_transfer(
                        target_src["label"], reported_name, source_item.size, action=report_action
                    )
                    if report_action == "güncelle":
                        update_success_count += 1
                    else:
                        copy_success_count += 1
                else:
                    # Boyut aynı / atlandı — kopya sayılmaz, hata değil
                    report_manager.log_skip()
            else:
                error_count += 1
                failed_items.append((f"[{target_src['label']}] {source_item.relative_path}", msg))
        
        success_count = copy_success_count + update_success_count + delete_success_count
        if has_android and success_count > 0 and not was_cancelled:
            try:
                adb_path = find_adb()
                device = get_adb_device()
                if adb_path and device:
                    if android_target_path:
                        logger.info(f"📱 MediaStore yenileniyor (seçili klasör): {android_target_path}")
                        refresh_media_store_directory(adb_path, android_target_path, device)
                    else:
                        android_base = get_android_base_path()
                        logger.info(f"📱 MediaStore yenileniyor (ana yol - yedek): {android_base}")
                        refresh_media_store_directory(adb_path, android_base, device)
                    self.post_gui_task("STATUS", "📱 Medya veritabanı güncellendi.")
                    time.sleep(1.0)
            except Exception as e:
                log_error_with_context("Medya veritabanı güncelleme hatası", {"error": str(e)})
        
        logger.info(
            f"✅ Eşitleme tamamlandı - Kopya: {copy_success_count}, "
            f"Güncelleme: {update_success_count}, Silme: {delete_success_count}, "
            f"Hatalı: {error_count}"
        )
        # Explorer notu: yalnızca ADB ile telefona yazma/silme yapıldıysa ve MTP de açıksa
        # (ADB pull veya saf MTP işlemleri not gerektirmez)
        adb_phone_write_or_delete = any(
            _is_pure_adb_source(self.sources[tgt_idx])
            for _, tgt_idx, _ in tasks
        ) or any(
            _is_pure_adb_source(self.sources[tgt_idx])
            for tgt_idx, _, _ in delete_tasks
        )
        mtp_lists = [
            list(s.get("mtp_folder_path_list") or [])
            for s in self.sources
            if s.get("mtp_folder_path_list")
        ]
        show_mtp_note = should_show_mtp_explorer_note(
            adb_phone_fs_modified=bool(
                adb_phone_write_or_delete and success_count > 0 and not was_cancelled
            ),
            mtp_path_lists=mtp_lists or None,
        )
        logger.info(
            f"show_mtp_explorer_note={show_mtp_note} "
            f"(adb_write_delete={adb_phone_write_or_delete})"
        )
        self.post_gui_task("UPDATE_FINISHED", 
            (success_count, error_count, was_cancelled, None, failed_items, report_manager, show_mtp_note))

    def _start_update_thread(self):
        # GÜNCELLE: Kaynak otomatik bul (38_7'deki gibi)
        selected_items = self.tree_missing.get_children()
        tasks = []

        for item_id in selected_items:
            vals = self.tree_missing.item(item_id, "values")
            rel_path = vals[3]

            source_item = None
            for i in range(3):
                # Kaynak hücresinde boyut + [VAR] gösteriliyor.
                # Metnin içinde [VAR] bulunması kaynak dosyanın var olduğunu belirtir.
                if "[VAR]" in str(vals[i]):
                    source_item = self.sources[i]["data"].get(rel_path)
                    if source_item:
                        break

            if not source_item:
                continue

            for target_idx in range(3):
                if vals[target_idx] == "[X]":
                    tasks.append((source_item, target_idx))

        if not tasks:
            messagebox.showinfo("Bilgi", "Kopyalanacak hiçbir dosya veya hedef işaretlenmedi.")
            return

        if not messagebox.askyesno("Onay", f"Toplam {len(tasks)} kopyalama işlemi gerçekleştirilecek. Devam edilsin mi?"):
            return

        self.stop_event.clear()
        self.btn_sync_update.config(state=tk.DISABLED)
        self.btn_compare.config(state=tk.DISABLED)
        self.btn_cancel.config(state=tk.NORMAL)

        buffer_bytes = self._get_selected_buffer_bytes()
        check_size = self.var_check_size.get()

        self.post_gui_task("PROGRESS_SETUP", 100)

        thread = threading.Thread(target=self._run_update, args=(tasks, buffer_bytes, check_size), daemon=True)
        thread.start()

    def _run_update(self, tasks: List[Tuple[FileItem, int]], buffer_bytes: int, check_size: bool):
        """GÜNCELLE işlemini çalıştırır"""
        report_manager = SyncReportManager()
        has_android_target = any(
            self.sources[tgt_idx].get("is_android_target", False)
            and not self.sources[tgt_idx].get("is_mtp_source", False)
            for _, tgt_idx in tasks
        )
        has_android_source = any(
            is_android_path(src_item.full_source_path) and not src_item.is_mtp
            for src_item, _ in tasks
        )
        
        android_target_path = None
        for src in self.sources:
            if src.get("is_android_target", False) and src.get("android_base_path"):
                android_target_path = src["android_base_path"]
                break
        
        if has_android_target or has_android_source:
            self.post_gui_task("STATUS", "ADB Cihaz bağlantısı kontrol ediliyor...")
            adb_ok, adb_msg = check_adb()
            if not adb_ok:
                self.post_gui_task("UPDATE_FINISHED", (0, len(tasks), False, f"ADB Bağlantı Hatası: {adb_msg}", [], report_manager, False))
                return
            
            device = wait_for_adb_device(timeout=10)
            if not device:
                self.post_gui_task("UPDATE_FINISHED", (0, len(tasks), False, "ADB Cihazı Bulunamadı!", [], report_manager, False))
                return

        for item, _ in tasks:
            if item.size <= 0 and not item.is_mtp and not is_android_path(item.full_source_path):
                if os.path.exists(item.full_source_path):
                    try:
                        item.size = os.path.getsize(item.full_source_path)
                    except:
                        pass

        success_count = 0
        error_count = 0
        total_tasks = len(tasks)
        was_cancelled = False
        failed_items: List[Tuple[str, str]] = []

        total_bytes_to_copy = sum(max(0, item.size) for item, _ in tasks)
        copied_bytes_so_far = 0
        start_time_total = time.time()

        try:
            for idx, (source_item, target_idx) in enumerate(tasks, start=1):
                if self.stop_event.is_set():
                    was_cancelled = True
                    break

                target_src = self.sources[target_idx]
                
                def progress_cb(chunk_bytes: int, current_speed_mbps: float):
                    nonlocal copied_bytes_so_far
                    copied_bytes_so_far += chunk_bytes
                    
                    if total_bytes_to_copy > 0:
                        overall_pct = min(100.0, (copied_bytes_so_far / total_bytes_to_copy) * 100)
                    else:
                        overall_pct = min(100.0, (idx / max(1, total_tasks)) * 100)
                    self.post_gui_task("PROGRESS_UPDATE", overall_pct)

                    elapsed = time.time() - start_time_total
                    if elapsed > 1.0 and current_speed_mbps > 0:
                        remaining_bytes = max(0, total_bytes_to_copy - copied_bytes_so_far)
                        speed_bytes_sec = current_speed_mbps * 1024 * 1024
                        eta_seconds = remaining_bytes / speed_bytes_sec if speed_bytes_sec > 0 else 0
                        
                        eta_str = f"{int(eta_seconds // 60):02d}:{int(eta_seconds % 60):02d}"
                        self.post_gui_task("STATUS", 
                            f"Aktarılıyor ({idx}/{total_tasks}): {source_item.name} -> [{target_src['label']}] | "
                            f"{current_speed_mbps:.2f} MB/s | ETA: {eta_str}")

                self.post_gui_task("STATUS", f"Aktarılıyor ({idx}/{total_tasks}): {source_item.name} -> [{target_src['label']}]")

                ok, err_msg = SafeCopyEngine.copy_file_with_retry(
                    source_item=source_item,
                    target_src_dict=target_src,
                    check_size=check_size,
                    buffer_size=buffer_bytes,
                    max_retries=3,
                    stop_event=self.stop_event,
                    progress_callback=progress_cb,
                    sync_mode=False
                )

                if ok:
                    success_count += 1
                    if "atlandı" in err_msg.lower():
                        copied_bytes_so_far += source_item.size
                        report_manager.log_skip()
                    else:
                        report_manager.log_transfer(
                            target_src["label"], source_item.name, source_item.size, action="yeni"
                        )
                else:
                    error_count += 1
                    item_desc = f"[{target_src['label']}] {source_item.relative_path}"
                    failed_items.append((item_desc, err_msg))

            if was_cancelled:
                logger.info("⏹️ İşlem iptal edildi, yarım kalan dosyalar temizlenecek...")

            if has_android_target and success_count > 0 and not was_cancelled:
                try:
                    adb_path = find_adb()
                    device = get_adb_device()
                    if adb_path and device:
                        if android_target_path:
                            logger.info(f"📱 MediaStore yenileniyor (seçili klasör): {android_target_path}")
                            refresh_media_store_directory(adb_path, android_target_path, device)
                        else:
                            android_base = get_android_base_path()
                            logger.info(f"📱 MediaStore yenileniyor (ana yol - yedek): {android_base}")
                            refresh_media_store_directory(adb_path, android_base, device)
                        self.post_gui_task("STATUS", "📱 Medya veritabanı güncellendi.")
                        time.sleep(1.0)
                except Exception as e:
                    log_error_with_context("Medya veritabanı güncelleme hatası", {"error": str(e)})

        except Exception as e:
            log_error_with_context("_run_update beklenmeyen hata", {"error": str(e)})
            error_count += 1
            failed_items.append(("Sistem Hatası", str(e)))
        
        finally:
            # Explorer notu: yalnızca ADB ile telefona yazma yapıldıysa ve MTP de açıksa
            # (ADB pull telefona yazmaz; saf MTP kopya da not gerektirmez)
            mtp_lists = [
                list(s.get("mtp_folder_path_list") or [])
                for s in self.sources
                if s.get("mtp_folder_path_list")
            ]
            show_mtp_note = should_show_mtp_explorer_note(
                adb_phone_fs_modified=bool(
                    has_android_target and success_count > 0 and not was_cancelled
                ),
                mtp_path_lists=mtp_lists or None,
            )
            logger.info(
                f"show_mtp_explorer_note={show_mtp_note} "
                f"(adb_target={has_android_target})"
            )
            self.post_gui_task("UPDATE_FINISHED", 
                (success_count, error_count, was_cancelled, None, failed_items, report_manager, show_mtp_note))

    def _on_update_finished(self, success_count: int, error_count: int, was_cancelled: bool, fatal_error: Optional[str] = None, failed_items: Optional[List[Tuple[str, str]]] = None, report_manager: Optional[SyncReportManager] = None, show_mtp_explorer_note: bool = False):
        for src in self.sources:
            if src.get("mtp_obj") is not None:
                src["mtp_obj"] = None
        
        if HAS_PYWIN32:
            pythoncom.CoFreeUnusedLibraries()

        self.btn_sync_update.config(state=tk.NORMAL)
        self.btn_compare.config(state=tk.NORMAL)
        self.btn_cancel.config(state=tk.DISABLED)

        # İptal / bitiş / hata: ilerleme çubuğunu her zaman sıfırla
        try:
            self._set_progress(0, maximum=100)
        except Exception:
            pass

        # Görev çubuğu: hata varsa kısa kırmızı, sonra temizle; aksi halde hemen temizle
        try:
            if hasattr(self, "taskbar_progress") and self.taskbar_progress.enabled:
                if fatal_error or (error_count and error_count > 0 and not was_cancelled):
                    self.taskbar_progress.set_error()
                    self.root.after(1500, self.taskbar_progress.clear)
                else:
                    self.taskbar_progress.clear()
        except Exception:
            pass

        if fatal_error:
            self.lbl_status.config(text=f"Hata: {fatal_error}")
            messagebox.showerror("Kritik Hata", fatal_error)
            return

        if failed_items:
            FailedFilesDialog(self.root, failed_items)

        if report_manager:
            report_manager.open_temp_report(success_count, error_count, was_cancelled)

        # Rapor yöneticisinden ayrı sayılar: kopya / güncelleme / silme
        if report_manager is not None:
            copy_n = len(report_manager.copies)
            update_n = len(report_manager.updates)
            delete_n = len(report_manager.deletions)
        else:
            copy_n = max(0, success_count)
            update_n = 0
            delete_n = 0

        summary_lines = (
            f"Kopyalanan: {copy_n}\n"
            f"Güncellenen: {update_n}\n"
            f"Silinen: {delete_n}\n"
            f"Hatalı: {error_count}"
        )
        status_short = f"Kopya: {copy_n}, Güncelle: {update_n}, Silme: {delete_n}, Hata: {error_count}"

        if was_cancelled:
            msg = f"İşlem Kullanıcı Tarafından İptal Edildi!\n\n{summary_lines}"
            self.lbl_status.config(text=f"⏹️ İptal Edildi. {status_short}")
            messagebox.showwarning("İptal Edildi", msg)
        else:
            msg = f"İşlem bitti.\n\n{summary_lines}"
            # Yalnızca ADB ile telefon FS değiştiyse ve MTP de açıksa uyarı
            if show_mtp_explorer_note and (copy_n + update_n + delete_n) > 0:
                msg += "\n\n" + MTP_EXPLORER_NOTE
                self.lbl_status.config(
                    text=f"✅ Bitti ({status_short}). Explorer'da telefon ilk açılışta 2–3 dk sürebilir veya USB'yi bir kez sök-tak."
                )
            else:
                self.lbl_status.config(text=f"✅ İşlem bitti. {status_short}")
            
            if error_count > 0:
                messagebox.showwarning("Tamamlandı", msg)
            else:
                messagebox.showinfo("Başarılı", msg)

        if self.var_auto_recompare.get() and not was_cancelled and not fatal_error:
            self.lbl_status.config(text="Otomatik yeniden karşılaştırma başlatılıyor...")
            self.root.after(500, self._start_comparison_thread)

    def _start_sync_or_update(self):
        if self.var_sync_mode.get():
            self._start_sync_thread()
        else:
            self._start_update_thread()


if __name__ == "__main__":
    root = tk.Tk()
    app = MusicArchiveSyncApp(root)
    root.mainloop()