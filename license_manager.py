# -*- coding: utf-8 -*-
"""
Quản lý bản quyền & giới hạn lượt sử dụng 100% Offline (HWID + Chữ ký số Ed25519)
cho phần mềm Chuẩn Hóa Giáo Án Quân Sự - Lữ đoàn 96.

Nguyên tắc bảo mật:
  - Tệp này CHỈ chứa Khóa công khai (PUBLIC_KEY_HEX), tuyệt đối KHÔNG chứa Khóa bí mật.
  - Mỗi máy tự tạo 1 Mã máy cố định dạng L96-XXXX-XXXX từ phần cứng Windows (không cần mạng).
  - Mặc định cấp sẵn DEFAULT_TRIAL_USES = 10 lượt cho máy mới (có thể đổi thành 0 nếu muốn bắt buộc nạp mã ngay).
  - Trạng thái lượt dùng được ký toàn vẹn HMAC-SHA256 theo Mã máy và đồng bộ ở 3 vị trí độc lập
    (Windows Registry + %LOCALAPPDATA% + thư mục cấu hình) để chống xóa/sửa tay hoặc khôi phục bản cũ.
  - Mã nạp lượt có dạng: L96-<SO_LUOT|VIP>-<DOT>-<CHU_KY_ED25519>
    + Khóa cứng theo Mã máy, không chuyển sang máy khác được.
    + Mỗi Đợt (SEQ) chỉ nạp được đúng 1 lần duy nhất (chống nhập lại mã cũ).
"""

from __future__ import annotations

import base64
import ctypes
import hashlib
import hmac
import json
import os
import platform
import re
import sys
import threading
import uuid
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

from ed25519_pure import ed25519_verify

# ============================================================================
# CẤU HÌNH BẢN QUYỀN (CHỈ CHỨA KHÓA CÔNG KHAI)
# ============================================================================

DEFAULT_TRIAL_USES = 10  # Số lượt dùng thử mặc định cho máy mới (đổi thành 0 nếu muốn bắt buộc xin mã ngay)

PUBLIC_KEY_HEX = "16b7c83980663aef91fca02c27461d2c4b3833882439834edfc68b4bd0da5428"
_PUBLIC_KEY_BYTES = bytes.fromhex(PUBLIC_KEY_HEX)

_SIGN_DOMAIN = "CHGA-L96-V1"
_STATE_PEPPER = b"L96-CHGA-OFFLINE-STATE-MAC-2026-V1"
_REG_SUBKEY = r"Software\Microsoft\Windows\CurrentVersion\L96DocState"
_REG_VALUE = "MetaBlob"


def _read_reg_str(hive, subkey: str, value_name: str) -> str:
    if sys.platform != "win32":
        return ""
    try:
        import winreg
        access = winreg.KEY_READ | getattr(winreg, "KEY_WOW64_64KEY", 0)
        with winreg.OpenKey(hive, subkey, 0, access) as k:
            val, _ = winreg.QueryValueEx(k, value_name)
            return str(val).strip()
    except Exception:
        return ""


def _get_system_drive_serial() -> str:
    if sys.platform != "win32":
        return ""
    try:
        vol_serial = ctypes.c_uint32(0)
        max_comp = ctypes.c_uint32(0)
        fs_flags = ctypes.c_uint32(0)
        drive = os.environ.get("SystemDrive", "C:") + "\\"
        ok = ctypes.windll.kernel32.GetVolumeInformationW(
            ctypes.c_wchar_p(drive),
            None,
            0,
            ctypes.byref(vol_serial),
            ctypes.byref(max_comp),
            ctypes.byref(fs_flags),
            None,
            0,
        )
        if ok:
            return f"{vol_serial.value:08X}"
    except Exception:
        pass
    return ""


def get_machine_id() -> str:
    """
    Sinh Mã máy ổn định dạng L96-XXXX-XXXX dựa trên định danh phần cứng & hệ điều hành Windows
    (dùng Registry & Win32 API trực tiếp, không bật cửa sổ CMD và không phụ thuộc WMIC).
    """
    parts: List[str] = []
    if sys.platform == "win32":
        import winreg
        mguid = _read_reg_str(winreg.HKEY_LOCAL_MACHINE, r"SOFTWARE\Microsoft\Cryptography", "MachineGuid")
        vol_sn = _get_system_drive_serial()
        mb_prod = _read_reg_str(winreg.HKEY_LOCAL_MACHINE, r"HARDWARE\DESCRIPTION\System\BIOS", "BaseBoardProduct")
        sys_prod = _read_reg_str(winreg.HKEY_LOCAL_MACHINE, r"HARDWARE\DESCRIPTION\System\BIOS", "SystemProductName")
        cpu_name = _read_reg_str(winreg.HKEY_LOCAL_MACHINE, r"HARDWARE\DESCRIPTION\System\CentralProcessor\0", "ProcessorNameString")
        parts.extend([mguid, vol_sn, mb_prod, sys_prod, cpu_name])

    if not any(parts):
        parts.extend([platform.node(), platform.machine(), str(uuid.getnode())])

    raw_fp = "|".join(p.strip().upper() for p in parts if p and p.strip())
    digest = hashlib.sha256((_SIGN_DOMAIN + "|HWID|" + raw_fp).encode("utf-8")).hexdigest().upper()
    return f"L96-{digest[:4]}-{digest[4:8]}"


def _xor_bytes(data: bytes, key_seed: bytes) -> bytes:
    """Xáo trộn nhị phân theo luồng SHA-256 gắn với Mã máy để không đọc/sửa thẳng bằng Notepad."""
    out = bytearray(len(data))
    blk_idx = 0
    pos = 0
    while pos < len(data):
        stream = hashlib.sha256(key_seed + blk_idx.to_bytes(4, "big")).digest()
        chunk_len = min(len(stream), len(data) - pos)
        for i in range(chunk_len):
            out[pos + i] = data[pos + i] ^ stream[i]
        pos += chunk_len
        blk_idx += 1
    return bytes(out)


def _hide_file_windows(path: Path):
    if sys.platform != "win32":
        return
    try:
        FILE_ATTRIBUTE_HIDDEN = 0x02
        ctypes.windll.kernel32.SetFileAttributesW(str(path), FILE_ATTRIBUTE_HIDDEN)
    except Exception:
        pass


def build_sign_message(machine_id: str, quota_token: str, seq_int: int) -> bytes:
    """Thông điệp chuẩn để ký/xác thực Ed25519 (đồng nhất 100% giữa App và Tool Tạo Mã)."""
    hwid_clean = machine_id.strip().upper()
    q_clean = quota_token.strip().upper()
    return f"{_SIGN_DOMAIN}|{hwid_clean}|{q_clean}|{int(seq_int)}".encode("utf-8")


class LicenseManager:
    """
    Bộ quản lý lượt dùng Offline chống sửa tay & chống phát lại mã.
    Hỗ trợ tham số `test_storage_dir` và `override_hwid` để kiểm thử độc lập không ảnh hưởng máy thật.
    """

    def __init__(
        self,
        trial_uses: int = DEFAULT_TRIAL_USES,
        public_key_bytes: bytes = _PUBLIC_KEY_BYTES,
        override_hwid: Optional[str] = None,
        test_storage_dir: Optional[Path] = None,
    ):
        self._lock = threading.Lock()
        self.trial_uses = max(0, int(trial_uses))
        self._pub_bytes = public_key_bytes
        self._hwid = (override_hwid.strip().upper() if override_hwid else get_machine_id())
        self._test_dir = Path(test_storage_dir) if test_storage_dir else None

    @property
    def machine_id(self) -> str:
        return self._hwid

    def _mac_key(self) -> bytes:
        return hashlib.sha256(_STATE_PEPPER + self._hwid.encode("utf-8")).digest()

    def _encode_state(self, state: Dict[str, Any]) -> str:
        payload = json.dumps(state, sort_keys=True, separators=(",", ":"), ensure_ascii=True).encode("utf-8")
        obf = _xor_bytes(payload, self._mac_key())
        tag = hmac.new(self._mac_key(), b"V1|" + obf, hashlib.sha256).digest()
        return base64.urlsafe_b64encode(tag + obf).decode("ascii")

    def _decode_state(self, blob: str) -> Optional[Dict[str, Any]]:
        if not blob or not isinstance(blob, str):
            return None
        try:
            raw = base64.urlsafe_b64decode(blob.strip().encode("ascii"))
            if len(raw) <= 32:
                return None
            tag, obf = raw[:32], raw[32:]
            expected = hmac.new(self._mac_key(), b"V1|" + obf, hashlib.sha256).digest()
            if not hmac.compare_digest(tag, expected):
                return None
            payload = _xor_bytes(obf, self._mac_key())
            obj = json.loads(payload.decode("utf-8"))
            if not isinstance(obj, dict) or obj.get("hwid") != self._hwid:
                return None
            used = int(obj.get("used", 0))
            redeemed = obj.get("redeemed", {})
            if used < 0 or not isinstance(redeemed, dict):
                return None
            return {"v": 1, "hwid": self._hwid, "used": used, "redeemed": redeemed}
        except Exception:
            return None

    def _storage_paths(self) -> List[Path]:
        if self._test_dir is not None:
            self._test_dir.mkdir(parents=True, exist_ok=True)
            return [
                self._test_dir / "store_a.dat",
                self._test_dir / "store_b.dat",
                self._test_dir / "store_c.dat",
            ]
        paths: List[Path] = []
        home_store = Path.home() / ".chuanhoa_giaoan_l96" / ".license_state.dat"
        paths.append(home_store)
        local_app = os.environ.get("LOCALAPPDATA")
        if local_app:
            paths.append(Path(local_app) / "L96Cache" / ".sys_idx.dat")
        return paths

    def _read_registry_blob(self) -> str:
        if self._test_dir is not None or sys.platform != "win32":
            return ""
        try:
            import winreg
            with winreg.OpenKey(winreg.HKEY_CURRENT_USER, _REG_SUBKEY, 0, winreg.KEY_READ) as k:
                val, _ = winreg.QueryValueEx(k, _REG_VALUE)
                return str(val).strip()
        except Exception:
            return ""

    def _write_registry_blob(self, blob: str):
        if self._test_dir is not None or sys.platform != "win32":
            return
        try:
            import winreg
            with winreg.CreateKey(winreg.HKEY_CURRENT_USER, _REG_SUBKEY) as k:
                winreg.SetValueEx(k, _REG_VALUE, 0, winreg.REG_SZ, blob)
        except Exception:
            pass

    def _load_merged_state_unlocked(self) -> Dict[str, Any]:
        blobs: List[str] = []
        reg_b = self._read_registry_blob()
        if reg_b:
            blobs.append(reg_b)
        for p in self._storage_paths():
            try:
                if p.exists():
                    blobs.append(p.read_text(encoding="ascii").strip())
            except Exception:
                pass

        valid_states = [s for s in (self._decode_state(b) for b in blobs) if s is not None]
        if not valid_states:
            fresh = {"v": 1, "hwid": self._hwid, "used": 0, "redeemed": {}}
            self._save_state_unlocked(fresh)
            return fresh

        # Gộp phòng thủ: luôn lấy mức đã dùng cao nhất và hợp nhất toàn bộ các đợt mã đã nạp
        merged_used = max(s["used"] for s in valid_states)
        merged_redeemed: Dict[str, str] = {}
        for s in valid_states:
            for seq_k, q_val in s["redeemed"].items():
                if str(seq_k).isdigit() and (q_val == "VIP" or (str(q_val).isdigit() and int(q_val) > 0)):
                    merged_redeemed[str(seq_k)] = str(q_val)

        merged = {"v": 1, "hwid": self._hwid, "used": merged_used, "redeemed": merged_redeemed}
        # Nếu bất kỳ bản lưu nào bị thiếu/xóa/lệch -> đồng bộ khôi phục lại ngay cả 3 nơi!
        expected_blob = self._encode_state(merged)
        total_stores = len(self._storage_paths()) + (1 if (self._test_dir is None and sys.platform == "win32") else 0)
        if len(blobs) < total_stores or any(b != expected_blob for b in blobs):
            self._save_state_unlocked(merged)
        return merged

    def _save_state_unlocked(self, state: Dict[str, Any]):
        blob = self._encode_state(state)
        self._write_registry_blob(blob)
        for idx, p in enumerate(self._storage_paths()):
            try:
                p.parent.mkdir(parents=True, exist_ok=True)
                p.write_text(blob, encoding="ascii")
                if self._test_dir is None and idx == 1:
                    _hide_file_windows(p)
            except Exception:
                pass

    def _compute_status(self, state: Dict[str, Any]) -> Dict[str, Any]:
        redeemed = state.get("redeemed", {})
        unlimited = any(str(v).upper() == "VIP" for v in redeemed.values())
        bonus = sum(int(v) for v in redeemed.values() if str(v).isdigit())
        total_allowed = self.trial_uses + bonus
        used = int(state.get("used", 0))
        remaining = -1 if unlimited else max(0, total_allowed - used)
        return {
            "machine_id": self._hwid,
            "trial_uses": self.trial_uses,
            "bonus_uses": bonus,
            "total_allowed": -1 if unlimited else total_allowed,
            "used": used,
            "remaining": remaining,
            "unlimited": unlimited,
            "can_use": unlimited or remaining > 0,
            "redeemed_count": len(redeemed),
        }

    def get_status(self) -> Dict[str, Any]:
        with self._lock:
            st = self._load_merged_state_unlocked()
            return self._compute_status(st)

    def check_can_use(self) -> Tuple[bool, Dict[str, Any]]:
        status = self.get_status()
        return bool(status["can_use"]), status

    def consume_one_use(self) -> Dict[str, Any]:
        """Trừ 01 lượt sau khi chuẩn hóa thành công (nếu bản quyền VIP vẫn ghi nhận thống kê lượt đã dùng)."""
        with self._lock:
            st = self._load_merged_state_unlocked()
            st["used"] = int(st.get("used", 0)) + 1
            self._save_state_unlocked(st)
            return self._compute_status(st)

    def redeem_code(self, raw_code: str) -> Dict[str, Any]:
        """
        Kiểm tra chữ ký số Ed25519 và nạp thêm lượt (hoặc mở khóa Vĩnh viễn VIP) hoàn toàn Offline.
        Định dạng mã: L96-<SO_LUOT|VIP>-<DOT>-<CHU_KY_BASE64URL>
        """
        cleaned = re.sub(r"[\s\r\n\u200b\ufeff]+", "", (raw_code or ""))
        if not cleaned:
            return {"ok": False, "error": "Vui lòng dán Mã nạp lượt trước khi bấm Kích hoạt."}

        m = re.fullmatch(r"L96-(VIP|\d{1,5})-(\d{1,6})-([A-Za-z0-9_\-]{80,92})", cleaned, re.IGNORECASE)
        if not m:
            return {
                "ok": False,
                "error": "Mã nạp lượt không đúng định dạng (định dạng chuẩn: L96-10-01-...). Hãy sao chép nguyên vẹn toàn bộ chuỗi mã.",
            }

        quota_tok = m.group(1).upper()
        seq_int = int(m.group(2))
        sig_b64 = m.group(3)

        if seq_int <= 0:
            return {"ok": False, "error": "Số đợt của mã không hợp lệ."}
        if quota_tok != "VIP" and int(quota_tok) <= 0:
            return {"ok": False, "error": "Số lượt cấp trong mã phải lớn hơn 0."}

        # Giải mã Base64URL chữ ký 64 byte
        try:
            pad = "=" * ((4 - len(sig_b64) % 4) % 4)
            sig_bytes = base64.urlsafe_b64decode((sig_b64 + pad).encode("ascii"))
        except Exception:
            return {"ok": False, "error": "Chuỗi chữ ký trong mã bị lỗi hoặc bị cắt thiếu ký tự."}

        if len(sig_bytes) != 64 or base64.urlsafe_b64encode(sig_bytes).decode("ascii").rstrip("=") != sig_b64:
            return {"ok": False, "error": "Chữ ký mã không đúng chuẩn hoặc đã bị chỉnh sửa. Hãy sao chép lại đủ toàn bộ mã."}

        # Xác thực chữ ký Ed25519 gắn cứng với Mã máy hiện tại
        msg = build_sign_message(self._hwid, quota_tok, seq_int)
        if not ed25519_verify(self._pub_bytes, msg, sig_bytes):
            return {
                "ok": False,
                "error": f"Mã kích hoạt không hợp lệ hoặc không khớp với Mã máy {self._hwid}.",
            }

        with self._lock:
            st = self._load_merged_state_unlocked()
            seq_key = str(seq_int)
            if seq_key in st["redeemed"]:
                return {
                    "ok": False,
                    "error": f"Mã đợt #{seq_int:02d} này đã được nạp trên máy trước đó rồi, không thể dùng lại.",
                    "license": self._compute_status(st),
                }

            st["redeemed"][seq_key] = quota_tok
            self._save_state_unlocked(st)
            status = self._compute_status(st)

        if quota_tok == "VIP":
            ok_msg = f"Kích hoạt thành công bản quyền VĨNH VIỄN (Đợt #{seq_int:02d}) cho máy {self._hwid}!"
        else:
            ok_msg = f"Nạp thành công +{int(quota_tok)} lượt (Đợt #{seq_int:02d})! Hiện bạn còn {status['remaining']} lượt sử dụng."

        return {"ok": True, "message": ok_msg, "license": status}


LICENSE_MGR = LicenseManager()
