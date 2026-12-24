# -*- coding: utf-8 -*-
"""
Cầu nối trực tiếp Microsoft Word qua COM Automation (pywin32) trên Windows.
Đảm bảo ổn định tuyệt đối:
  - Không gọi word.Activate() (tránh lỗi COM -2146823687 trên Windows 10/11).
  - Luôn CoInitialize / CoUninitialize chuẩn trong luồng nền (background thread).
  - Tự thử lại ngắn khi Word bận (RPC_E_CALL_REJECTED -2147418111).
  - Sao chép an toàn cả file đang bị Word khóa bằng Win32 CopyFileW fallback.
  - Tự tăng hậu tố _2.docx, _3.docx... nếu file đích đang mở trên Word (tránh Permission denied)
    và luôn sao lưu bản gốc vào thư mục _Backup_GiaoAn.
"""

from __future__ import annotations

import os
import shutil
import sys
import tempfile
import time
from datetime import datetime
from pathlib import Path
from typing import Any, Dict

IS_WINDOWS = sys.platform.startswith("win")


def _with_com(fn):
    if not IS_WINDOWS:
        return fn(None)
    import pythoncom
    pythoncom.CoInitialize()
    try:
        return fn(pythoncom)
    finally:
        try:
            pythoncom.CoUninitialize()
        except Exception:
            pass


def _com_retry(action, retries: int = 3, delay: float = 0.25):
    """Tự động thử lại khi Word tạm thời từ chối cuộc gọi COM (RPC_E_CALL_REJECTED)."""
    last_exc = None
    for attempt in range(retries):
        try:
            return action()
        except Exception as exc:
            last_exc = exc
            if attempt < retries - 1 and "-2147418111" in str(exc):
                time.sleep(delay)
                continue
            raise
    raise last_exc  # type: ignore[misc]


def safe_copy_file(src: str, dst: str):
    """Sao chép file kể cả khi Microsoft Word đang mở khóa file gốc trên Windows."""
    try:
        shutil.copy2(src, dst)
        return
    except OSError:
        if IS_WINDOWS:
            import ctypes
            from ctypes import wintypes

            kernel32 = ctypes.windll.kernel32
            kernel32.CopyFileW.argtypes = [wintypes.LPCWSTR, wintypes.LPCWSTR, wintypes.BOOL]
            kernel32.CopyFileW.restype = wintypes.BOOL
            if kernel32.CopyFileW(str(src), str(dst), False):
                return
        raise


def get_active_word_doc() -> Dict[str, Any]:
    if not IS_WINDOWS:
        return {"connected": False, "message": "Chế độ xử lý file (chỉ liên kết Word trên Windows)"}

    def _run(_):
        import win32com.client
        try:
            word = win32com.client.GetActiveObject("Word.Application")
        except Exception:
            return {"connected": False, "message": "Chưa mở Microsoft Word"}
        try:
            cnt = _com_retry(lambda: word.Documents.Count)
            if cnt == 0:
                return {"connected": False, "message": "Word đang mở nhưng chưa có tài liệu"}
            doc = _com_retry(lambda: word.ActiveDocument)
            doc_name = str(_com_retry(lambda: doc.Name))
            full_name = str(_com_retry(lambda: doc.FullName))
            return {
                "connected": True,
                "name": doc_name,
                "path": full_name,
                "on_disk": os.path.exists(full_name),
                "message": f"Đang liên kết: {doc_name}",
            }
        except Exception as exc:
            if "-2147418111" in str(exc):
                return {"connected": False, "message": "Word đang mở hộp thoại/chỉnh sửa, hãy bấm vào trang văn bản"}
            return {"connected": False, "message": f"Word đang bận: {exc}"}

    return _with_com(_run)


def convert_doc_to_docx_if_needed(file_path: str) -> str:
    p = Path(file_path)
    if p.suffix.lower() != ".doc":
        return file_path
    if not IS_WINDOWS:
        raise RuntimeError("Cần chạy trên Windows có Microsoft Word để chuyển file .doc cũ sang .docx.")

    def _run(_):
        import win32com.client
        word = win32com.client.DispatchEx("Word.Application")
        word.Visible = False
        word.DisplayAlerts = 0
        # Ưu tiên xuất ra thư mục tạm để không bao giờ lỗi quyền ghi hoặc khóa file
        tmp_out = Path(tempfile.gettempdir()) / f"conv_{os.getpid()}_{int(time.time() * 1000)}_{p.stem}.docx"
        docx_out = str(tmp_out)
        try:
            doc = _com_retry(lambda: word.Documents.Open(str(p.resolve()), ReadOnly=True))
            _com_retry(lambda: doc.SaveAs2(docx_out, FileFormat=16))
            _com_retry(lambda: doc.Close(False))
        finally:
            try:
                word.Quit()
            except Exception:
                pass
        return docx_out

    return _with_com(_run)


def get_writable_output_path(desired_path: Path) -> str:
    """Nếu file đích đang mở trên Microsoft Word (Permission denied), tự đổi sang _2.docx, _3.docx..."""
    cand = desired_path
    idx = 2
    while cand.exists():
        try:
            with open(cand, "ab"):
                return str(cand)
        except OSError:
            cand = desired_path.with_name(f"{desired_path.stem}_{idx}{desired_path.suffix}")
            idx += 1
    return str(cand)


def backup_file(file_path: str) -> str:
    """Luôn sao lưu file gốc vào thư mục _Backup_GiaoAn trước khi xử lý."""
    p = Path(file_path)
    ts = datetime.now().strftime("%Y%m%d_%H%M%S")
    bak_dir = p.parent / "_Backup_GiaoAn"
    bak_dir.mkdir(parents=True, exist_ok=True)
    bak_path = bak_dir / f"{p.stem}_backup_{ts}{p.suffix}"
    safe_copy_file(str(p), str(bak_path))
    return str(bak_path)


def normalize_active_word_document(
    normalize_fn,
    profile_id: str,
    custom_profiles: dict,
    options: dict,
) -> Dict[str, Any]:
    """
    Chuẩn hóa an toàn 100% trên tài liệu Word đang mở:
      - Mặc định (không ghi đè): Lưu bản gốc -> sao lưu vào _Backup_GiaoAn -> copy bản tạm để đọc -> xuất file _ChuanHoa_... -> mở ngay trong Word.
      - Khi bật ghi đè: Lưu + sao lưu vào _Backup_GiaoAn -> đóng tạm tài liệu -> ghi kết quả -> mở lại ngay trong Word.
      - Tuyệt đối không gọi word.Activate() để tránh lỗi COM -2146823687.
    """
    if not IS_WINDOWS:
        return {"ok": False, "error": "Chức năng liên kết trực tiếp Word chỉ chạy trên Windows."}

    def _run(_):
        import win32com.client
        try:
            word = win32com.client.GetActiveObject("Word.Application")
        except Exception:
            return {"ok": False, "error": "Chưa mở Microsoft Word."}

        if _com_retry(lambda: word.Documents.Count) == 0:
            return {"ok": False, "error": "Word chưa mở tài liệu giáo án nào."}

        doc = _com_retry(lambda: word.ActiveDocument)
        full_path = str(_com_retry(lambda: doc.FullName))
        if not os.path.exists(full_path):
            return {"ok": False, "error": "Tài liệu chưa được lưu. Hãy nhấn Ctrl+S lưu file giáo án trước khi chuẩn hóa."}

        try:
            _com_retry(lambda: doc.Save())
        except Exception:
            pass

        bak_path = backup_file(full_path)
        overwrite = bool(options.get("overwrite_active", False))
        p_src = Path(full_path)
        orig_stem = p_src.stem
        temp_files_to_clean = []

        if p_src.suffix.lower() == ".doc":
            if overwrite:
                converted_docx = str(p_src.with_suffix(".docx"))
                _com_retry(lambda: doc.SaveAs2(converted_docx, FileFormat=16))
                full_path = converted_docx
                p_src = Path(full_path)
            else:
                tmp_docx = Path(tempfile.gettempdir()) / f"ga_doc_{os.getpid()}_{int(time.time()*1000)}.docx"
                _com_retry(lambda: doc.SaveAs2(str(tmp_docx), FileFormat=16))
                # Mở lại bản .doc gốc nếu cần hoặc dùng tmp_docx đọc
                read_path = str(tmp_docx)
                temp_files_to_clean.append(read_path)
                target_path = get_writable_output_path(
                    p_src.with_name(f"{orig_stem}_ChuanHoa_{profile_id.upper()}.docx")
                )
                try:
                    res = normalize_fn(
                        source_path=read_path,
                        output_path=target_path,
                        profile_id=profile_id,
                        custom_profiles=custom_profiles,
                        options=options,
                        original_name=orig_stem,
                    )
                    try:
                        _com_retry(lambda: word.Documents.Open(str(Path(target_path).resolve())))
                    except Exception:
                        try:
                            os.startfile(str(Path(target_path).resolve()))
                        except Exception:
                            pass
                    res["backup_path"] = bak_path
                    return res
                finally:
                    for tf in temp_files_to_clean:
                        if os.path.exists(tf):
                            try:
                                os.remove(tf)
                            except Exception:
                                pass

        if overwrite:
            _com_retry(lambda: doc.Close(SaveChanges=False))
            target_path = get_writable_output_path(Path(full_path))
            read_path = bak_path
            if Path(read_path).suffix.lower() == ".doc":
                read_path = convert_doc_to_docx_if_needed(read_path)
                temp_files_to_clean.append(read_path)
        else:
            tmp_copy = Path(tempfile.gettempdir()) / f"ga_tmp_{os.getpid()}_{int(time.time()*1000)}_{p_src.name}"
            safe_copy_file(full_path, str(tmp_copy))
            read_path = str(tmp_copy)
            temp_files_to_clean.append(read_path)
            target_path = get_writable_output_path(
                p_src.with_name(f"{orig_stem}_ChuanHoa_{profile_id.upper()}.docx")
            )

        try:
            res = normalize_fn(
                source_path=read_path,
                output_path=target_path,
                profile_id=profile_id,
                custom_profiles=custom_profiles,
                options=options,
                original_name=orig_stem,
            )
            # Mở file kết quả ngay trong Word (KHÔNG gọi word.Activate() gây lỗi -2146823687)
            try:
                _com_retry(lambda: word.Documents.Open(str(Path(target_path).resolve())))
            except Exception:
                try:
                    os.startfile(str(Path(target_path).resolve()))
                except Exception:
                    pass
            res["backup_path"] = bak_path
            return res
        except Exception as exc:
            if overwrite and os.path.exists(full_path):
                try:
                    _com_retry(lambda: word.Documents.Open(full_path))
                except Exception:
                    pass
            return {"ok": False, "error": str(exc)}
        finally:
            for tf in temp_files_to_clean:
                if tf != bak_path and os.path.exists(tf):
                    try:
                        os.remove(tf)
                    except Exception:
                        pass

    return _with_com(_run)
