# Phần mềm Chuẩn Hóa Giáo Án Quân Sự — Lữ đoàn 96 (Bộ Hoàn Chỉnh 2 App)

Bộ phần mềm desktop Windows chạy **100% offline**, gồm **2 ứng dụng độc lập** được tổng hợp đồng bộ trên cùng 1 kho GitHub để build tự động `.exe` bằng GitHub Actions:

1. **`ChuanHoaGiaoAn_L96.exe` (App gửi người dùng):** Liên kết trực tiếp Microsoft Word, chuẩn hóa chính xác đủ **11 dạng giáo án Lữ đoàn 96**, quản lý giới hạn lượt dùng 100% offline theo Mã máy (HWID) và chỉ chứa **Khóa công khai Ed25519**.
2. **`TaoMa_L96_Admin.exe` (App quản trị cấp lượt riêng cho Admin):** Giao diện desktop hiện đại dùng để tạo mã nạp thêm lượt (`+10`, `+20`, `+50`, `+100` hoặc `Vĩnh viễn VIP`), tự động tăng số Đợt theo từng máy, lưu lịch sử & xuất Excel `.csv`.

---

## Điểm nổi bật nghiệp vụ chuẩn hóa (App Người dùng)
- **Đủ 11 dạng giáo án chuẩn Lữ đoàn 96** (mỗi dạng 1 bộ quy tắc `rules` riêng biệt về Trang Bìa, Trang Phê duyệt CV `1035/BTM-QH`, dấu `:`, đậm/nhạt/nghiêng, đánh số tự động Word `<w:numPr>`, và bảng biểu 3/4/5/6/7/8 cột).
- **Tách độc lập 3 khối chuẩn hóa:** Bật/tắt riêng **1. Trang Bìa**, **2. Phê duyệt**, **3. Nội dung (Phần 1–2–3)** — bảo toàn 100% nội dung, bảng gộp (`gridSpan`/`vMerge`) và hình ảnh/sơ đồ gốc.
- **`+ Nạp mẫu Word` thông minh:** Tự trích xuất quy tắc đề mục, bảng cột & lề trang từ file Word mẫu bất kỳ.
- **Quản lý lượt sử dụng 100% Offline (HWID + Ed25519):** Mặc định cấp sẵn `10` lượt cho máy mới (chỉnh `DEFAULT_TRIAL_USES` trong `license_manager.py` nếu muốn đổi sang `0` lượt), chống sửa tay/xóa file trạng thái và chống dùng lại mã cũ.

---

## Hướng dẫn chạy & build `.exe` trên Windows / GitHub

### 1. Chạy thử trực tiếp từ mã nguồn
- App Người dùng: nháy đúp **`run_test.bat`**
- App Quản trị Tạo Mã: nháy đúp **`admin_tool\run_admin.bat`**

### 2. Build cả 2 file `.exe` trên máy Windows
- Nháy đúp **`build_all.bat`** -> tự động xuất ra:
  - `dist\ChuanHoaGiaoAn_L96.exe` *(gửi cho người dùng)*
  - `dist\TaoMa_L96_Admin.exe` *(giữ riêng cho Admin)*
- Hoặc build lẻ bằng `build_exe.bat` và `admin_tool\build_admin_exe.bat`.

### 3. Build tự động trên GitHub Actions
- Đẩy toàn bộ thư mục `ChuanHoaGiaoAn_L96` lên GitHub (`.gitignore` đã chặn sẵn `admin_secret_key.json` để không bao giờ lọt Khóa bí mật lên mạng).
- Vào tab **Actions** -> chọn workflow **Build Windows EXEs (User App + Admin Keygen)** -> bấm **Run workflow** (hoặc tạo tag `v1.0.0` để tự đăng GitHub Release).
- Tải về 2 gói riêng biệt:
  - `ChuanHoaGiaoAn_L96_Portable.zip` -> gửi cho người dùng.
  - `TaoMa_L96_Admin_Portable.zip` -> tải về máy Admin, mở `TaoMa_L96_Admin.exe` và bấm **Nạp khóa bí mật** chọn tệp `admin_secret_key.json` lưu riêng trên máy bạn.

---
*Phạm Tiến Đạt From Nam Định With Love*
