# -*- coding: utf-8 -*-
"""
Phần mềm Chuẩn Hóa Giáo Án Quân Sự - Lữ đoàn 96 (v8 Hoàn chỉnh)
- Chạy 100% offline trên Windows, liên kết trực tiếp Microsoft Word.
- Toàn bộ xử lý Word COM chạy trong background thread riêng (CoInitialize/CoUninitialize) để không đơ UI.
- Dùng Win32 SetWindowPos (SWP_ASYNCWINDOWPOS) cho nút Ghim nổi, tuyệt đối không dùng window.on_top trên Windows.
"""

from __future__ import annotations

import json
import os
import sys
import threading
from pathlib import Path
from typing import Any, Dict, List

import webview

from license_manager import LICENSE_MGR
from normalizer import PROFILES, extract_template_profile, normalize_lesson_plan
from word_bridge import (
    backup_file,
    convert_doc_to_docx_if_needed,
    get_active_word_doc,
    get_writable_output_path,
    normalize_active_word_document,
)

APP_DIR = Path(getattr(sys, "_MEIPASS", Path(__file__).resolve().parent))
DATA_DIR = Path.home() / ".chuanhoa_giaoan_l96"
DATA_DIR.mkdir(exist_ok=True)
CUSTOM_FILE = DATA_DIR / "custom_profiles.json"

WINDOW_TITLE = "Chuẩn Hóa Giáo Án Quân Sự - Lữ đoàn 96"

_WINDOW_REF = None
_TASK_LOCK = threading.Lock()
_TASK_STATE: Dict[str, Any] = {"running": False, "done": False, "result": None}


def _find_app_hwnd() -> int:
    """Tìm HWND cửa sổ chính trên Windows mà không gọi ngược vào luồng UI WinForms."""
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
    """Đổi trạng thái ghim nổi bằng Win32 SetWindowPos bất đồng bộ (SWP_ASYNCWINDOWPOS), tránh treo WebView2/WinForms."""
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
            wintypes.HWND,
            wintypes.HWND,
            ctypes.c_int,
            ctypes.c_int,
            ctypes.c_int,
            ctypes.c_int,
            wintypes.UINT,
        ]
        user32.SetWindowPos.restype = wintypes.BOOL

        HWND_TOPMOST = wintypes.HWND(-1)
        HWND_NOTOPMOST = wintypes.HWND(-2)
        SWP_NOSIZE = 0x0001
        SWP_NOMOVE = 0x0002
        SWP_NOACTIVATE = 0x0010
        SWP_ASYNCWINDOWPOS = 0x4000

        z_order = HWND_TOPMOST if enabled else HWND_NOTOPMOST
        flags = SWP_NOMOVE | SWP_NOSIZE | SWP_NOACTIVATE | SWP_ASYNCWINDOWPOS
        return bool(user32.SetWindowPos(wintypes.HWND(hwnd), z_order, 0, 0, 0, 0, flags))
    except Exception:
        return False


def _load_custom_profiles() -> Dict[str, Dict[str, Any]]:
    if CUSTOM_FILE.exists():
        try:
            data = json.loads(CUSTOM_FILE.read_text(encoding="utf-8"))
            if isinstance(data, dict):
                return data
        except Exception:
            return {}
    return {}


def _save_custom_profiles(data: Dict[str, Dict[str, Any]]):
    CUSTOM_FILE.write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8")


class DesktopAPI:
    def get_initial_data(self) -> Dict[str, Any]:
        custom = _load_custom_profiles()
        return {
            "builtin": list(PROFILES.values()),
            "custom": list(custom.values()),
            "word": get_active_word_doc(),
            "license": LICENSE_MGR.get_status(),
        }

    def get_license_status(self) -> Dict[str, Any]:
        return LICENSE_MGR.get_status()

    def redeem_license_code(self, code: str) -> Dict[str, Any]:
        return LICENSE_MGR.redeem_code(code)

    def check_word_status(self) -> Dict[str, Any]:
        if _TASK_STATE["running"]:
            return {"connected": True, "busy": True, "message": "Đang chuẩn hóa giáo án..."}
        return get_active_word_doc()

    def toggle_on_top(self, enabled: bool) -> Dict[str, Any]:
        flag = bool(enabled)
        if sys.platform == "win32":
            threading.Thread(
                target=_set_window_topmost_win32,
                args=(flag,),
                daemon=True,
            ).start()
        elif _WINDOW_REF is not None:
            _WINDOW_REF.on_top = flag
        return {"ok": True, "on_top": flag}

    def pick_source_files(self) -> Dict[str, Any]:
        if _WINDOW_REF is None:
            return {"files": []}
        res = _WINDOW_REF.create_file_dialog(
            webview.OPEN_DIALOG,
            allow_multiple=True,
            file_types=("Tài liệu Word (*.docx;*.doc)", "Tất cả file (*.*)"),
        )
        return {"files": list(res) if res else []}

    def import_custom_template(self) -> Dict[str, Any]:
        if _WINDOW_REF is None:
            return {"ok": False, "error": "Cửa sổ chưa sẵn sàng."}
        res = _WINDOW_REF.create_file_dialog(
            webview.OPEN_DIALOG,
            allow_multiple=False,
            file_types=("File giáo án mẫu Word (*.docx;*.doc)",),
        )
        if not res:
            return {"ok": False, "cancelled": True}

        chosen_file = res[0]
        with _TASK_LOCK:
            if _TASK_STATE["running"]:
                return {"ok": False, "error": "Đang có tác vụ khác đang chạy, vui lòng đợi."}
            _TASK_STATE.update({"running": True, "done": False, "result": None})

        def _worker():
            tmp_conv = None
            try:
                orig_stem = Path(chosen_file).stem
                tpl_path = convert_doc_to_docx_if_needed(chosen_file)
                if tpl_path != chosen_file:
                    tmp_conv = tpl_path
                profile = extract_template_profile(tpl_path, custom_name=orig_stem)
                custom = _load_custom_profiles()
                custom[profile["id"]] = profile
                _save_custom_profiles(custom)
                out_res = {
                    "ok": True,
                    "profile": profile,
                    "builtin": list(PROFILES.values()),
                    "custom": list(custom.values()),
                }
            except Exception as exc:
                out_res = {"ok": False, "error": str(exc)}
            finally:
                if tmp_conv and os.path.exists(tmp_conv):
                    try:
                        os.remove(tmp_conv)
                    except Exception:
                        pass
            with _TASK_LOCK:
                _TASK_STATE.update({"running": False, "done": True, "result": out_res})

        threading.Thread(target=_worker, daemon=True).start()
        return {"ok": True, "started": True}

    def delete_custom_template(self, profile_id: str) -> Dict[str, Any]:
        custom = _load_custom_profiles()
        if profile_id in custom:
            del custom[profile_id]
            _save_custom_profiles(custom)
        return {
            "ok": True,
            "builtin": list(PROFILES.values()),
            "custom": list(custom.values()),
        }

    def open_output_location(self, file_path: str) -> Dict[str, Any]:
        try:
            p = Path(file_path)
            target = p if p.is_dir() else p.parent
            if target.exists() and sys.platform == "win32":
                os.startfile(str(target))
                return {"ok": True}
        except Exception as exc:
            return {"ok": False, "error": str(exc)}
        return {"ok": False}

    def start_normalize_active(self, profile_id: str, options: Dict[str, bool]) -> Dict[str, Any]:
        if not any(options.get(k) for k in ("include_cover", "include_approval", "include_content")):
            return {"ok": False, "error": "Hãy tích chọn ít nhất 1 trong 3 khối cần chuẩn hóa (Bìa, Phê duyệt hoặc Nội dung)."}
        can_use, lic_now = LICENSE_MGR.check_can_use()
        if not can_use:
            return {
                "ok": False,
                "quota_exceeded": True,
                "license": lic_now,
                "error": f"Đã hết lượt sử dụng (0 lượt). Hãy bấm '+ Nạp lượt' và gửi Mã máy {lic_now['machine_id']} cho quản trị viên để nhận mã cấp thêm lượt.",
            }
        with _TASK_LOCK:
            if _TASK_STATE["running"]:
                return {"ok": False, "error": "Đang có tiến trình chuẩn hóa khác đang chạy."}
            _TASK_STATE.update({"running": True, "done": False, "result": None})

        def _worker():
            try:
                custom = _load_custom_profiles()
                res = normalize_active_word_document(normalize_lesson_plan, profile_id, custom, options)
                if res.get("ok"):
                    res["license"] = LICENSE_MGR.consume_one_use()
                else:
                    res["license"] = LICENSE_MGR.get_status()
            except Exception as exc:
                res = {"ok": False, "error": str(exc), "license": LICENSE_MGR.get_status()}
            with _TASK_LOCK:
                _TASK_STATE.update({"running": False, "done": True, "result": res})

        threading.Thread(target=_worker, daemon=True).start()
        return {"ok": True, "started": True}

    def start_normalize_files(self, files: List[str], profile_id: str, options: Dict[str, bool]) -> Dict[str, Any]:
        if not files:
            return {"ok": False, "error": "Chưa chọn file giáo án gốc nào."}
        if not any(options.get(k) for k in ("include_cover", "include_approval", "include_content")):
            return {"ok": False, "error": "Hãy tích chọn ít nhất 1 trong 3 khối cần chuẩn hóa (Bìa, Phê duyệt hoặc Nội dung)."}
        can_use, lic_now = LICENSE_MGR.check_can_use()
        if not can_use:
            return {
                "ok": False,
                "quota_exceeded": True,
                "license": lic_now,
                "error": f"Đã hết lượt sử dụng (0 lượt). Hãy bấm '+ Nạp lượt' và gửi Mã máy {lic_now['machine_id']} cho quản trị viên để nhận mã cấp thêm lượt.",
            }
        with _TASK_LOCK:
            if _TASK_STATE["running"]:
                return {"ok": False, "error": "Đang có tiến trình chuẩn hóa khác đang chạy."}
            _TASK_STATE.update({"running": True, "done": False, "result": None})

        def _worker():
            custom = _load_custom_profiles()
            results = []
            last_out = ""
            stopped_by_quota = False
            for f in files:
                can_next, _ = LICENSE_MGR.check_can_use()
                if not can_next:
                    stopped_by_quota = True
                    break
                tmp_conv = None
                try:
                    orig_p = Path(f)
                    backup_file(f)
                    src_docx = convert_doc_to_docx_if_needed(f)
                    if src_docx != f:
                        tmp_conv = src_docx
                    out_path = get_writable_output_path(
                        orig_p.with_name(f"{orig_p.stem}_ChuanHoa_{profile_id.upper()}.docx")
                    )
                    r = normalize_lesson_plan(
                        source_path=src_docx,
                        output_path=out_path,
                        profile_id=profile_id,
                        custom_profiles=custom,
                        options=options,
                        original_name=orig_p.stem,
                    )
                    if r.get("ok"):
                        LICENSE_MGR.consume_one_use()
                    last_out = out_path
                    results.append(r)
                except Exception as exc:
                    results.append({"ok": False, "source": f, "error": str(exc)})
                finally:
                    if tmp_conv and os.path.exists(tmp_conv):
                        try:
                            os.remove(tmp_conv)
                        except Exception:
                            pass

            ok_count = sum(1 for r in results if r.get("ok"))
            lic_after = LICENSE_MGR.get_status()
            if stopped_by_quota:
                summary_txt = f"Đã chuẩn hóa {ok_count}/{len(files)} file thì hết lượt sử dụng. Bấm '+ Nạp lượt' để tiếp tục."
            elif ok_count == 1:
                summary_txt = f"Hoàn tất {ok_count}/{len(files)} file. Lưu tại: {last_out}"
            else:
                summary_txt = f"Hoàn tất {ok_count}/{len(files)} file."

            res: Dict[str, Any] = {
                "ok": ok_count > 0,
                "results": results,
                "output_path": last_out,
                "summary": summary_txt,
                "license": lic_after,
                "quota_exceeded": stopped_by_quota,
            }
            if ok_count == 0 and results:
                res["error"] = results[0].get("error", "Không thể xử lý file.")
            with _TASK_LOCK:
                _TASK_STATE.update({"running": False, "done": True, "result": res})

        threading.Thread(target=_worker, daemon=True).start()
        return {"ok": True, "started": True}

    def poll_task(self) -> Dict[str, Any]:
        with _TASK_LOCK:
            return dict(_TASK_STATE)


def main():
    global _WINDOW_REF
    api = DesktopAPI()
    html_path = APP_DIR / "web" / "index.html"
    _WINDOW_REF = webview.create_window(
        title=WINDOW_TITLE,
        url=str(html_path),
        js_api=api,
        width=500,
        height=820,
        resizable=True,
        on_top=False,
    )
    webview.start(http_server=True)


if __name__ == "__main__":
    main()
