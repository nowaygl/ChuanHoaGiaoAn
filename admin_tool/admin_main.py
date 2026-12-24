# -*- coding: utf-8 -*-
"""
App Quản Trị Bản Quyền — Tạo Mã Nạp Lượt Offline (Chuẩn Hóa Giáo Án Lữ đoàn 96)
- Giao diện desktop hiện đại (pywebview), đóng gói thành TaoMa_L96_Admin.exe độc lập trên GitHub Actions.
- TUYỆT ĐỐI KHÔNG nhúng Khóa bí mật vào mã nguồn / GitHub: khóa được nạp từ tệp
  `admin_secret_key.json` lưu cục bộ trên máy quản trị viên và luôn đối chiếu khớp 100%
  với Khóa công khai (PUBLIC_KEY_HEX) của ứng dụng người dùng trước khi ký mã.
"""

from __future__ import annotations

import base64
import csv
import json
import os
import re
import sys
import threading
import uuid
from datetime import datetime
from pathlib import Path
from typing import Any, Dict, List, Optional

import webview

# Cho phép chạy trực tiếp từ `admin_tool/admin_main.py` lẫn khi đóng gói PyInstaller
_THIS_FILE = Path(__file__).resolve()
_PROJECT_ROOT = _THIS_FILE.parent.parent
if str(_PROJECT_ROOT) not in sys.path:
    sys.path.insert(0, str(_PROJECT_ROOT))

from ed25519_pure import ed25519_publickey, ed25519_sign, ed25519_verify  # noqa: E402
from license_manager import PUBLIC_KEY_HEX, build_sign_message  # noqa: E402

APP_BUNDLE_DIR = Path(getattr(sys, "_MEIPASS", _THIS_FILE.parent))
EXE_DIR = Path(sys.executable).resolve().parent if getattr(sys, "frozen", False) else _THIS_FILE.parent
ADMIN_DATA_DIR = Path.home() / ".chuanhoa_giaoan_l96_admin"
try:
    ADMIN_DATA_DIR.mkdir(exist_ok=True)
except Exception:
    ADMIN_DATA_DIR = EXE_DIR
SAVED_KEY_FILE = ADMIN_DATA_DIR / "admin_secret_key.json"
HISTORY_FILE = ADMIN_DATA_DIR / "lich_su_cap_ma.json"

WINDOW_TITLE = "Quản Trị Bản Quyền — Tạo Mã Nạp Lượt Lữ đoàn 96 (ADMIN)"
_PUB_BYTES = bytes.fromhex(PUBLIC_KEY_HEX)
_WINDOW_REF = None


def _find_app_hwnd() -> int:
    if sys.platform != "win32":
        return 0
    import ctypes
    from ctypes import wintypes

    user32 = ctypes.windll.user32
    user32.FindWindowW.argtypes = [wintypes.LPCWSTR, wintypes.LPCWSTR]
    user32.FindWindowW.restype = wintypes.HWND
    hwnd = user32.FindWindowW(None, WINDOW_TITLE)
    if hwnd:
        return int(hwnd)

    pid = os.getpid()
    found: List[int] = []
    WNDENUMPROC = ctypes.WINFUNCTYPE(wintypes.BOOL, wintypes.HWND, wintypes.LPARAM)

    def _cb(h, _lparam):
        if user32.IsWindowVisible(h):
            proc_id = wintypes.DWORD()
            user32.GetWindowThreadProcessId(h, ctypes.byref(proc_id))
            if proc_id.value == pid:
                found.append(int(h))
                return False
        return True

    user32.EnumWindows(WNDENUMPROC(_cb), 0)
    return found[0] if found else 0


def _set_window_topmost_win32(enabled: bool) -> bool:
    if sys.platform != "win32":
        return False
    try:
        import ctypes
        from ctypes import wintypes

        hwnd = _find_app_hwnd()
        if not hwnd:
            return False
        user32 = ctypes.windll.user32
        user32.SetWindowPos.argtypes = [
            wintypes.HWND, wintypes.HWND, ctypes.c_int, ctypes.c_int,
            ctypes.c_int, ctypes.c_int, wintypes.UINT,
        ]
        user32.SetWindowPos.restype = wintypes.BOOL
        z_order = wintypes.HWND(-1 if enabled else -2)
        flags = 0x0001 | 0x0002 | 0x0010 | 0x4000  # NOSIZE|NOMOVE|NOACTIVATE|ASYNCWINDOWPOS
        return bool(user32.SetWindowPos(wintypes.HWND(hwnd), z_order, 0, 0, 0, 0, flags))
    except Exception:
        return False


def _candidate_key_paths() -> List[Path]:
    cands = [
        EXE_DIR / "admin_secret_key.json",
        SAVED_KEY_FILE,
        EXE_DIR.parent / "QuanLyBanQuyen_L96_ADMIN" / "admin_secret_key.json",
        _PROJECT_ROOT.parent / "QuanLyBanQuyen_L96_ADMIN" / "admin_secret_key.json",
    ]
    out: List[Path] = []
    seen = set()
    for p in cands:
        rp = str(p.resolve()) if p.exists() else str(p)
        if rp not in seen:
            seen.add(rp)
            out.append(p)
    return out


def _validate_key_file(path: Path) -> Dict[str, Any]:
    if not path.exists():
        return {"ok": False, "error": f"Không tìm thấy tệp khóa: {path}"}
    try:
        data = json.loads(path.read_text(encoding="utf-8"))
        priv_hex = str(data.get("private_key_hex", "")).strip()
        if len(priv_hex) != 64:
            return {"ok": False, "error": "Tệp khóa không hợp lệ (private_key_hex phải đúng 64 ký tự hex / 32 byte)."}
        seed = bytes.fromhex(priv_hex)
        derived_pub = ed25519_publickey(seed).hex()
        matches = (derived_pub.lower() == PUBLIC_KEY_HEX.lower())
        return {
            "ok": True,
            "seed": seed,
            "raw_json": data,
            "path": str(path),
            "derived_pub": derived_pub,
            "matches_app": matches,
        }
    except Exception as exc:
        return {"ok": False, "error": f"Lỗi đọc tệp khóa: {exc}"}


def generate_offline_code(priv_seed: bytes, machine_id: str, quota_token: str, seq_int: int) -> str:
    """Sinh chuỗi mã nạp lượt offline chuẩn Ed25519 (tự xác thực lại bằng Public Key trước khi trả về)."""
    hwid = machine_id.strip().upper()
    q_tok = quota_token.strip().upper()
    msg = build_sign_message(hwid, q_tok, seq_int)
    sig = ed25519_sign(priv_seed, msg)
    if not ed25519_verify(_PUB_BYTES, msg, sig):
        raise ValueError("Khóa bí mật hiện tại KHÔNG khớp với Khóa công khai của phần mềm ChuanHoaGiaoAn_L96!")
    sig_b64 = base64.urlsafe_b64encode(sig).decode("ascii").rstrip("=")
    return f"L96-{q_tok}-{seq_int:02d}-{sig_b64}"


def _load_history() -> List[Dict[str, Any]]:
    # Đồng bộ cả lịch sử cũ từ QuanLyBanQuyen_L96_ADMIN nếu lịch sử mới chưa có
    if not HISTORY_FILE.exists():
        legacy = _PROJECT_ROOT.parent / "QuanLyBanQuyen_L96_ADMIN" / "lich_su_cap_ma.json"
        if legacy.exists():
            try:
                old_rows = json.loads(legacy.read_text(encoding="utf-8"))
                if isinstance(old_rows, list):
                    for r in old_rows:
                        r.setdefault("id", str(uuid.uuid4())[:8])
                    HISTORY_FILE.write_text(json.dumps(old_rows, ensure_ascii=False, indent=2), encoding="utf-8")
            except Exception:
                pass
    if HISTORY_FILE.exists():
        try:
            rows = json.loads(HISTORY_FILE.read_text(encoding="utf-8"))
            if isinstance(rows, list):
                for r in rows:
                    r.setdefault("id", str(uuid.uuid4())[:8])
                return rows
        except Exception:
            pass
    return []


def _save_history(rows: List[Dict[str, Any]]):
    HISTORY_FILE.parent.mkdir(parents=True, exist_ok=True)
    HISTORY_FILE.write_text(json.dumps(rows, ensure_ascii=False, indent=2), encoding="utf-8")


class AdminAPI:
    def __init__(self):
        self._lock = threading.Lock()
        self._seed: Optional[bytes] = None
        self._key_info: Dict[str, Any] = {"loaded": False, "matches_app": False, "path": "", "error": ""}
        self._auto_load_key()

    def _auto_load_key(self):
        for cand in _candidate_key_paths():
            if cand.exists():
                v = _validate_key_file(cand)
                if v.get("ok") and v.get("matches_app"):
                    self._seed = v["seed"]
                    self._key_info = {
                        "loaded": True,
                        "matches_app": True,
                        "path": v["path"],
                        "pub_short": f"{PUBLIC_KEY_HEX[:10]}...{PUBLIC_KEY_HEX[-6:]}",
                    }
                    # Lưu một bản bền vững vào ~/.chuanhoa_giaoan_l96_admin để lần sau tải .exe mới từ GitHub tự nhận ngay
                    if not SAVED_KEY_FILE.exists():
                        try:
                            SAVED_KEY_FILE.write_text(
                                json.dumps(v["raw_json"], ensure_ascii=False, indent=2),
                                encoding="utf-8",
                            )
                        except Exception:
                            pass
                    return
        self._seed = None
        self._key_info = {
            "loaded": False,
            "matches_app": False,
            "path": "",
            "pub_short": f"{PUBLIC_KEY_HEX[:10]}...{PUBLIC_KEY_HEX[-6:]}",
            "error": "Chưa nạp tệp khóa bí mật (admin_secret_key.json). Hãy bấm 'Nạp tệp khóa bí mật' để bắt đầu.",
        }

    def _compute_stats(self, history: List[Dict[str, Any]]) -> Dict[str, Any]:
        machines = {str(r.get("hwid", "")).upper() for r in history if r.get("hwid")}
        vip_machines = {
            str(r.get("hwid", "")).upper()
            for r in history
            if str(r.get("quota", "")).upper() == "VIP"
        }
        total_uses = 0
        for r in history:
            q_s = str(r.get("quota", "")).lstrip("+").strip()
            if q_s.isdigit():
                total_uses += int(q_s)
        return {
            "total_machines": len(machines),
            "total_codes": len(history),
            "total_vip": len(vip_machines),
            "total_uses_granted": total_uses,
        }

    def get_initial_data(self) -> Dict[str, Any]:
        with self._lock:
            if not self._key_info.get("loaded"):
                self._auto_load_key()
            history = _load_history()
            return {
                "key": dict(self._key_info),
                "history": history,
                "stats": self._compute_stats(history),
                "app_pub_short": f"{PUBLIC_KEY_HEX[:10]}...{PUBLIC_KEY_HEX[-6:]}",
            }

    def toggle_on_top(self, enabled: bool) -> Dict[str, Any]:
        flag = bool(enabled)
        if sys.platform == "win32":
            threading.Thread(target=_set_window_topmost_win32, args=(flag,), daemon=True).start()
        elif _WINDOW_REF is not None:
            _WINDOW_REF.on_top = flag
        return {"ok": True, "on_top": flag}

    def import_secret_key(self) -> Dict[str, Any]:
        if _WINDOW_REF is None:
            return {"ok": False, "error": "Cửa sổ chưa sẵn sàng."}
        res = _WINDOW_REF.create_file_dialog(
            webview.OPEN_DIALOG,
            allow_multiple=False,
            file_types=("Tệp khóa bí mật Admin (*.json)", "Tất cả file (*.*)"),
        )
        if not res:
            return {"ok": False, "cancelled": True}

        chosen = Path(res[0])
        v = _validate_key_file(chosen)
        if not v.get("ok"):
            return {"ok": False, "error": v.get("error", "Tệp khóa không hợp lệ.")}
        if not v.get("matches_app"):
            return {
                "ok": False,
                "error": (
                    "Tệp khóa bí mật này KHÔNG khớp với Khóa công khai của phần mềm ChuanHoaGiaoAn_L96!\n"
                    f"• Khóa công khai của tệp chọn: {v['derived_pub'][:14]}...\n"
                    f"• Khóa công khai của App:      {PUBLIC_KEY_HEX[:14]}..."
                ),
            }

        with self._lock:
            SAVED_KEY_FILE.write_text(json.dumps(v["raw_json"], ensure_ascii=False, indent=2), encoding="utf-8")
            self._seed = v["seed"]
            self._key_info = {
                "loaded": True,
                "matches_app": True,
                "path": str(SAVED_KEY_FILE),
                "pub_short": f"{PUBLIC_KEY_HEX[:10]}...{PUBLIC_KEY_HEX[-6:]}",
            }
        return {"ok": True, "key": dict(self._key_info), "message": "Đã nạp & xác thực khớp 100% Khóa bí mật quản trị viên!"}

    def backup_secret_key(self) -> Dict[str, Any]:
        if _WINDOW_REF is None:
            return {"ok": False, "error": "Cửa sổ chưa sẵn sàng."}
        if not self._key_info.get("loaded") or not self._key_info.get("path"):
            return {"ok": False, "error": "Chưa có tệp khóa bí mật nào đang nạp để sao lưu."}
        src = Path(self._key_info["path"])
        if not src.exists():
            return {"ok": False, "error": "Không tìm thấy tệp khóa gốc."}
        dest = _WINDOW_REF.create_file_dialog(
            webview.SAVE_DIALOG,
            save_filename="admin_secret_key_BACKUP.json",
            file_types=("Tệp khóa JSON (*.json)",),
        )
        if not dest:
            return {"ok": False, "cancelled": True}
        out_path = Path(dest[0] if isinstance(dest, (list, tuple)) else dest)
        out_path.write_text(src.read_text(encoding="utf-8"), encoding="utf-8")
        return {"ok": True, "message": f"Đã sao lưu an toàn tệp khóa tại: {out_path}"}

    def get_next_seq(self, hwid: str) -> Dict[str, Any]:
        h = (hwid or "").strip().upper()
        history = _load_history()
        max_s = 0
        prev_cnt = 0
        last_note = ""
        for r in history:
            if str(r.get("hwid", "")).upper() == h:
                prev_cnt += 1
                if not last_note and r.get("note"):
                    last_note = str(r.get("note"))
                try:
                    max_s = max(max_s, int(r.get("seq", 0)))
                except Exception:
                    pass
        return {"next_seq": max_s + 1, "prev_count": prev_cnt, "last_note": last_note}

    def generate_code(
        self,
        hwid: str,
        quota_raw: str,
        seq_raw: str,
        note: str = "",
        allow_duplicate_seq: bool = False,
    ) -> Dict[str, Any]:
        with self._lock:
            if not self._seed:
                return {
                    "ok": False,
                    "error": "Chưa nạp tệp khóa bí mật admin_secret_key.json! Hãy bấm nút 'Nạp khóa bí mật' ở góc trên.",
                }
            h_clean = (hwid or "").strip().upper()
            if not re.fullmatch(r"L96-[A-F0-9]{4}-[A-F0-9]{4}", h_clean):
                return {
                    "ok": False,
                    "error": "Mã máy chưa đúng định dạng chuẩn L96-XXXX-XXXX (ví dụ: L96-7A93-0A71).",
                }

            q_clean = (quota_raw or "").strip().upper()
            if q_clean != "VIP":
                if not q_clean.isdigit() or not (1 <= int(q_clean) <= 99999):
                    return {"ok": False, "error": "Số lượt phải là số nguyên từ 1 đến 99999 hoặc chọn VIP (Vĩnh viễn)."}
                q_clean = str(int(q_clean))

            s_clean = str(seq_raw or "").strip()
            if not s_clean.isdigit() or not (1 <= int(s_clean) <= 999999):
                return {"ok": False, "error": "Số Đợt phải là số nguyên dương (1, 2, 3...)."}
            seq_int = int(s_clean)

            history = _load_history()
            dup = any(
                str(r.get("hwid", "")).upper() == h_clean and int(r.get("seq", 0)) == seq_int
                for r in history
            )
            if dup and not allow_duplicate_seq:
                max_s = max(
                    (int(r.get("seq", 0)) for r in history if str(r.get("hwid", "")).upper() == h_clean),
                    default=0,
                )
                return {
                    "ok": False,
                    "duplicate_seq": True,
                    "suggested_seq": max_s + 1,
                    "error": f"Máy {h_clean} đã từng được cấp Đợt #{seq_int:02d}. Nên tăng lên Đợt #{max_s + 1:02d} để người dùng nạp được ngay!",
                }

            code = generate_offline_code(self._seed, h_clean, q_clean, seq_int)
            quota_lbl = "VIP" if q_clean == "VIP" else f"+{q_clean}"
            entry = {
                "id": str(uuid.uuid4())[:8],
                "time": datetime.now().strftime("%d/%m/%Y %H:%M"),
                "note": (note or "").strip(),
                "hwid": h_clean,
                "seq": seq_int,
                "quota": quota_lbl,
                "code": code,
            }
            history.insert(0, entry)
            _save_history(history)

            zalo_text = (
                f"Mã kích hoạt VĨNH VIỄN (Đợt #{seq_int:02d}) cho máy {h_clean}:\n{code}"
                if q_clean == "VIP"
                else f"Mã nạp thêm +{q_clean} lượt (Đợt #{seq_int:02d}) cho máy {h_clean}:\n{code}"
            )
            next_s = max(
                (int(r.get("seq", 0)) for r in history if str(r.get("hwid", "")).upper() == h_clean),
                default=0,
            ) + 1

            return {
                "ok": True,
                "code": code,
                "zalo_text": zalo_text,
                "entry": entry,
                "next_seq": next_s,
                "history": history,
                "stats": self._compute_stats(history),
            }

    def delete_history_item(self, item_id: str) -> Dict[str, Any]:
        with self._lock:
            history = [r for r in _load_history() if r.get("id") != item_id]
            _save_history(history)
            return {"ok": True, "history": history, "stats": self._compute_stats(history)}

    def export_history_csv(self) -> Dict[str, Any]:
        if _WINDOW_REF is None:
            return {"ok": False, "error": "Cửa sổ chưa sẵn sàng."}
        dest = _WINDOW_REF.create_file_dialog(
            webview.SAVE_DIALOG,
            save_filename=f"LichSuCapMa_L96_{datetime.now().strftime('%Y%m%d')}.csv",
            file_types=("Bảng tính CSV (*.csv)",),
        )
        if not dest:
            return {"ok": False, "cancelled": True}
        out_path = Path(dest[0] if isinstance(dest, (list, tuple)) else dest)
        history = _load_history()
        with out_path.open("w", encoding="utf-8-sig", newline="") as f:
            writer = csv.writer(f)
            writer.writerow(["Thời gian", "Tên / Ghi chú", "Mã máy", "Đợt", "Lượt cấp", "Mã nạp lượt"])
            for r in history:
                writer.writerow([
                    r.get("time", ""),
                    r.get("note", ""),
                    r.get("hwid", ""),
                    f"#{int(r.get('seq', 0)):02d}",
                    r.get("quota", ""),
                    r.get("code", ""),
                ])
        return {"ok": True, "message": f"Đã xuất {len(history)} dòng lịch sử ra: {out_path}"}


def main():
    global _WINDOW_REF
    api = AdminAPI()
    html_path = APP_BUNDLE_DIR / "web" / "admin.html"
    _WINDOW_REF = webview.create_window(
        title=WINDOW_TITLE,
        url=str(html_path),
        js_api=api,
        width=820,
        height=720,
        resizable=True,
        on_top=False,
    )
    webview.start(http_server=True)


if __name__ == "__main__":
    main()
