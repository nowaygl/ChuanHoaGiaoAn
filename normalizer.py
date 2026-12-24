# -*- coding: utf-8 -*-
"""
Bộ máy chuẩn hóa giáo án quân sự (.docx) - Lữ đoàn 96 (v8 Hoàn chỉnh)
Chuẩn hóa chính xác tuyệt đối theo tài liệu "Hướng dẫn mẫu giáo án huấn luyện các môn quân sự - Lữ đoàn 96":
  1. Bảo toàn 100% dữ liệu gốc:
     - Phân tách thông minh 3 vùng (Trang Bìa / Trang Phê duyệt / Nội dung) và trích xuất giữ nguyên tên đơn vị, đề mục, bài, cấp bậc, họ tên thật.
     - Bảo toàn tuyệt đối cấu trúc ô gộp ngang/dọc (gridSpan / vMerge), nhiều đoạn văn / Shift+Enter (<w:br/>) trong ô, và toàn bộ sơ đồ / hình ảnh / công thức (<w:drawing>, <w:pict>, <m:oMath>) kèm quan hệ file nhúng (relationships).
     - Không bao giờ nhân bản bảng KQKT 8 cột hay làm mất bất kỳ khối nào khi người dùng bật/tắt độc lập 3 khối.
  2. Quy cách trang in & khoảng trống chuẩn Quân đội:
     - A4 đứng (21.0 x 29.7 cm), lề Trái 3.5 cm, Phải 1.5 cm, Trên 2.5 cm, Dưới 2.0 cm (vùng in chuẩn 16.0 cm).
     - Times New Roman 14 pt (bảng 12.5 - 13.0 pt), thụt đầu dòng 1.25 cm, đánh số trang căn giữa ở Header và ẩn trang đầu (Different First Page = True).
     - Khoảng trống bằng dòng Enter thật, ép space_before = 0 pt, space_after = 0 pt từ docDefaults tới từng đoạn văn.
  3. Chuẩn hóa đồng bộ Phần 1, Phần 2, Phần 3:
     - Đề mục La Mã (I., II...), chữ cái lớn (A., B...), tiểu mục số (1., 2...), tiểu mục chữ cái (a), b), c), đ)), mục con trong II. NỘI DUNG (1. hoặc VĐHL 1:).
     - Dấu ':' nằm sát nhãn trái, Tab Stop cố định thẳng hàng dọc tuyệt đối cho cột Ngày tháng và cột Thời gian.
     - Chống từ mồ côi (\u00a0) cho văn bản thường và cột bảng rộng (> 3.5 cm); căn trái & tắt \u00a0 cho cột bảng hẹp (<= 3.5 cm) và dòng chấm dẫn.
     - Khắc phục triệt để lỗi bảng mã TCVN3 (.VnTime & chữ TCVN3 sót như 'Bµi:') và chuẩn hóa dấu câu.
  4. Hoàn thiện đủ 11 dạng giáo án Lữ đoàn 96 + Trích xuất sâu mẫu Word tùy chỉnh (+ Nạp mẫu Word).
"""

from __future__ import annotations

import copy
import re
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

from docx import Document
from docx.enum.section import WD_ORIENT
from docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_TAB_ALIGNMENT
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Cm, Pt
from docx.table import Table
from docx.text.paragraph import Paragraph

# ============================================================================
# 1. CẤU HÌNH ĐỦ 11 DẠNG GIÁO ÁN CHUẨN LỮ ĐOÀN 96
# ============================================================================

KQKT_8COL_WIDTHS = [0.9, 3.3, 1.5, 1.5, 3.6, 1.65, 1.65, 1.9]  # Tổng = 16.0 cm (đủ rộng cho 'ĐIỂM' & 'XẾP LOẠI' IN HOA không bẻ giữa từ)

# Bộ quy tắc mặc định chi tiết cho từng dạng giáo án (mỗi dạng I–XI ghi đè chính xác từng tham số riêng)
DEFAULT_RULES: Dict[str, Any] = {
    "cover_unit_upper_bold": True,          # Dòng 1 Bìa (Đơn vị cấp trên): Đậm (I–IV) hay Thường (V–XI)
    "cover_monhoc_val_bold": True,          # Dạng VIII: nhãn 'Môn học:' Đậm, nội dung Thường (False)
    "approval_style": "demuc_ngoac_bai",    # demuc_bai | bai_only | demuc_ngoac_bai_bi | demuc_ngoac_bai | muc_bai | demuc_only | khtqga | ktt
    "approval_title": "",                   # Nếu để trống dùng profile["cover_title"]
    "part_title_two_lines": False,          # Dạng X: 'Phần một' / 'Ý ĐỊNH THÔNG QUA' tách 2 dòng căn giữa Đậm
    "p1_muc_dich_colon": False,             # '1. Mục đích' / '2. Yêu cầu' có ':' không (V, VI, IX = True)
    "p1_tg_chuanbi_colon": False,           # '1. Thời gian chuẩn bị huấn luyện' có ':' không (IV, XI = True)
    "p1_tg_chuanbi_keep_inline_date": False,# Dạng XI giữ '...giờ, ngày...tháng...năm...' ngay sau 1. Thời gian chuẩn bị
    "p1_tg_chuanbi_bullet": True,           # Dạng I (ĐLĐN): không bắt buộc gạch đầu dòng '-' ở các dòng ngày chuẩn bị; II–XI = True
    "p1_pp_alpha_colon": True,              # 'a) Chuẩn bị...' / 'b) Thực hành...' trong IV.2 có ':' không (I, V, XI = False)
    "p1_dia_diem_num_style": "title_bold_colon",  # regular | num_bold_only | title_bold_colon | plain
    "p1_baodam_1_colon": False,             # VI.1 Cán bộ huấn luyện / Tài liệu (II, III, IV = True)
    "p1_baodam_2_colon": False,             # VI.2 Phân đội / Vật chất (I, II, III, IV, X = True)
    "p1_baodam_3_colon": False,             # VI.3 Bảo đảm an toàn (cả 11 dạng = False)
    "p1_baodam_456_colon": True,            # VI.4 Bồi dưỡng, VI.5 Đội mẫu, VI.6 Sinh hoạt (cả 11 dạng = True)
    "p2_alpha_colon_when_standalone": True, # I (ĐLĐN): a) Ý nghĩa, b) Khẩu lệnh, d) Những điểm chú ý không ép ':'
    "p2_standalone_tg_bold": "bold_label",  # regular (II, V) | bold_all (III, VI) | bold_label (VII & khác)
    "p2_nhanxet_keep_period": False,        # X (KHTQGA): III. Nhận xét 1..4 Đậm giữ dấu '.'
    "p2_table_outer_tt": False,             # VII (KTCN PB) & XI (KTT): đánh số A, I, 1..5 ra cột ngoài TT
    "p2_table_header_upper": True,          # III (KTCĐBB) & VIII (CNTT) = False (hoa đầu câu); các dạng bảng khác = True
    "p2_table_col_num_bold": False,         # III (KTCĐBB) = True; IV (CT BCHT) & IX (HLĐĐ) = False
    "p2_table_method_role_bold": False,     # III (KTCĐBB) = True; VII (KTCN PB) & XI (KTT) = False (Cột Phương pháp thường 100%)
    "p2_ctbcht_time_italic": False,         # IV (CT BCHT): 'Thời gian:' ở cột 0 bảng 4 cột in nghiêng
    "p2_practice_time_summary_bold": False, # III (KTCĐBB) bảng 6 cột giữ Đậm mốc tổng I/II; VII (KTCN PB) thường 100%
    "p3_qa_style": "num_bold_heading",      # num_regular (I) | dash_qa (II) | plain_qa (III) | cauhoi_num (IV) | num_bold_heading (VII, VIII)
    "p3_tg_inline": False,                  # IV (CT BCHT) & VII (KTCN PB) = True ('III. THỜI GIAN: 00.10' cùng dòng)
    "p3_kqkt_header_style": "mixed_caps_name",  # mixed_dldn (I) | mixed_caps_name (II,III,IV) | upper_cb_dv (VII) | upper_full (VIII,IX,XI)
}


def get_profile_rules(profile: Optional[Dict[str, Any]]) -> Dict[str, Any]:
    """Trả về bộ quy tắc chuẩn hóa chi tiết của riêng dạng giáo án (đã trộn đầy đủ giá trị mặc định)."""
    rules = dict(DEFAULT_RULES)
    if profile and isinstance(profile.get("rules"), dict):
        rules.update(profile["rules"])
    return rules


PROFILES: Dict[str, Dict[str, Any]] = {
    "dldn": {
        "id": "dldn",
        "short_name": "1. ĐLĐN",
        "name": "Điều lệnh đội ngũ (Văn xuôi • VĐHL)",
        "cover_doc_type": "GIÁO ÁN",
        "cover_title": "HUẤN LUYỆN ĐIỀU LỆNH ĐỘI NGŨ",
        "cover_style": "demuc_bai",
        "approver": "ĐẠI ĐỘI TRƯỞNG",
        "unit_upper": "ĐẠI ĐỘI ...",
        "unit_maker": "TRUNG ĐỘI ...",
        "maker_role": "TRUNG ĐỘI TRƯỞNG",
        "content_item_style": "vdhl",
        "part1_title": "Phần một: Ý ĐỊNH HUẤN LUYỆN",
        "part2_title": "Phần hai: THỰC HÀNH HUẤN LUYỆN",
        "part3_title": "Phần ba: KIỂM TRA KẾT THÚC HUẤN LUYỆN",
        "part2_mode": "prose",
        "has_practice_table6": False,
        "has_check_part3": True,
        "rules": {
            "cover_unit_upper_bold": True,
            "approval_style": "demuc_bai",
            "p1_muc_dich_colon": False,
            "p1_tg_chuanbi_colon": False,
            "p1_tg_chuanbi_bullet": False,
            "p1_pp_alpha_colon": False,
            "p1_dia_diem_num_style": "regular",
            "p1_baodam_1_colon": False,
            "p1_baodam_2_colon": True,
            "p1_baodam_3_colon": False,
            "p1_baodam_456_colon": True,
            "p2_alpha_colon_when_standalone": False,
            "p2_standalone_tg_bold": "bold_label",
            "p3_qa_style": "num_regular",
            "p3_tg_inline": False,
            "p3_kqkt_header_style": "mixed_dldn",
        },
    },
    "dlqlbd": {
        "id": "dlqlbd",
        "short_name": "2. ĐLQLBĐ",
        "name": "Điều lệnh QL bộ đội (Văn xuôi • VĐHL)",
        "cover_doc_type": "GIÁO ÁN",
        "cover_title": "HUẤN LUYỆN ĐIỀU LỆNH QUẢN LÝ BỘ ĐỘI",
        "cover_style": "bai_optional",
        "approver": "TIỂU ĐOÀN TRƯỞNG",
        "unit_upper": "TIỂU ĐOÀN ...",
        "unit_maker": "ĐẠI ĐỘI ...",
        "maker_role": "PHÓ ĐẠI ĐỘI TRƯỞNG",
        "content_item_style": "vdhl",
        "part1_title": "Phần một: Ý ĐỊNH HUẤN LUYỆN",
        "part2_title": "Phần hai: THỰC HÀNH HUẤN LUYỆN",
        "part3_title": "Phần ba: KIỂM TRA KẾT THÚC HUẤN LUYỆN",
        "part2_mode": "prose",
        "has_practice_table6": False,
        "has_check_part3": True,
        "rules": {
            "cover_unit_upper_bold": True,
            "approval_style": "bai_only",
            "p1_muc_dich_colon": False,
            "p1_tg_chuanbi_colon": False,
            "p1_pp_alpha_colon": True,
            "p1_dia_diem_num_style": "num_bold_only",
            "p1_baodam_1_colon": True,
            "p1_baodam_2_colon": True,
            "p1_baodam_3_colon": False,
            "p1_baodam_456_colon": True,
            "p2_standalone_tg_bold": "regular",
            "p3_qa_style": "dash_qa",
            "p3_tg_inline": False,
            "p3_kqkt_header_style": "mixed_caps_name",
        },
    },
    "ktcdbb": {
        "id": "ktcdbb",
        "short_name": "3. KTCĐBB",
        "name": "Kỹ thuật chiến đấu Bộ binh (Bảng 5+6 cột)",
        "cover_doc_type": "GIÁO ÁN",
        "cover_title": "HUẤN LUYỆN KỸ THUẬT CHIẾN ĐẤU BỘ BINH",
        "cover_style": "demuc_ngoac_bai",
        "approver": "TIỂU ĐOÀN TRƯỞNG",
        "unit_upper": "TIỂU ĐOÀN ...",
        "unit_maker": "ĐẠI ĐỘI BB...",
        "maker_role": "ĐẠI ĐỘI TRƯỞNG",
        "content_item_style": "number",
        "part1_title": "Phần một: Ý ĐỊNH HUẤN LUYỆN",
        "part2_title": "Phần hai: THỰC HÀNH HUẤN LUYỆN",
        "part3_title": "Phần ba: KIỂM TRA KẾT THÚC HUẤN LUYỆN",
        "part2_mode": "table5_ktcdbb",
        "has_col_num_row": True,
        "table_cols": [
            ("Tổ chức buổi học", 1.8),
            ("Nội dung huấn luyện", 5.8),
            ("Thời gian", 1.8),
            ("Phương pháp huấn luyện, yêu cầu đạt được", 4.4),
            ("Vật chất huấn luyện", 2.2),
        ],
        "has_practice_table6": True,
        "practice_title": "B. TỔ CHỨC LUYỆN TẬP",
        "practice_cols": [
            ("NỘI DUNG", 3.0),
            ("THỜI GIAN", 1.6),
            ("PHỤ TRÁCH", 2.0),
            ("ĐỊA ĐIỂM", 1.9),
            ("TỔ CHỨC PHƯƠNG PHÁP", 5.5),
            ("KÝ TÍN HIỆU CHỈ HUY", 2.0),
        ],
        "has_check_part3": True,
        "rules": {
            "cover_unit_upper_bold": True,
            "approval_style": "demuc_ngoac_bai_bi",
            "p1_muc_dich_colon": False,
            "p1_tg_chuanbi_colon": False,
            "p1_pp_alpha_colon": True,
            "p1_dia_diem_num_style": "title_bold_colon",
            "p1_baodam_1_colon": True,
            "p1_baodam_2_colon": True,
            "p1_baodam_3_colon": False,
            "p1_baodam_456_colon": True,
            "p2_standalone_tg_bold": "bold_all",
            "p2_table_outer_tt": False,
            "p2_table_header_upper": False,
            "p2_table_col_num_bold": True,
            "p2_table_method_role_bold": True,
            "p2_practice_time_summary_bold": True,
            "p3_qa_style": "plain_qa",
            "p3_tg_inline": False,
            "p3_kqkt_header_style": "mixed_caps_name",
        },
    },
    "ctbcht": {
        "id": "ctbcht",
        "short_name": "4. CT BCHT",
        "name": "Chiến thuật BCHT — Bộ binh (Bảng 4 cột)",
        "cover_doc_type": "GIÁO ÁN",
        "cover_title": "HUẤN LUYỆN CHIẾN THUẬT BINH CHỦNG HỢP THÀNH",
        "cover_style": "demuc_ngoac_bai",
        "approver": "ĐẠI ĐỘI TRƯỞNG",
        "unit_upper": "ĐẠI ĐỘI ...",
        "unit_maker": "TRUNG ĐỘI ...",
        "maker_role": "TRUNG ĐỘI TRƯỞNG",
        "content_item_style": "number",
        "part1_title": "Phần một: Ý ĐỊNH HUẤN LUYỆN",
        "part2_title": "Phần hai: THỰC HÀNH HUẤN LUYỆN",
        "part3_title": "Phần ba: KIỂM TRA KẾT THÚC HUẤN LUYỆN",
        "part2_mode": "table4_ctbcht",
        "has_col_num_row": True,
        "table_cols": [
            ("VĐHL VÀ THỜI GIAN", 2.5),
            ("SƠ ĐỒ HÀNH ĐỘNG", 3.3),
            ("NỘI DUNG VÀ PHƯƠNG PHÁP", 8.0),
            ("GHI CHÚ", 2.2),
        ],
        "has_practice_table6": False,
        "has_check_part3": True,
        "rules": {
            "cover_unit_upper_bold": True,
            "approval_style": "demuc_ngoac_bai",
            "p1_muc_dich_colon": False,
            "p1_tg_chuanbi_colon": True,
            "p1_pp_alpha_colon": True,
            "p1_dia_diem_num_style": "regular",
            "p1_baodam_1_colon": True,
            "p1_baodam_2_colon": True,
            "p1_baodam_3_colon": False,
            "p1_baodam_456_colon": True,
            "p2_table_outer_tt": False,
            "p2_table_header_upper": True,
            "p2_table_col_num_bold": False,
            "p2_table_method_role_bold": False,
            "p2_ctbcht_time_italic": True,
            "p3_qa_style": "cauhoi_num",
            "p3_tg_inline": True,
            "p3_kqkt_header_style": "mixed_caps_name",
        },
    },
    "dnctpb": {
        "id": "dnctpb",
        "short_name": "5. ĐNCT PB",
        "name": "Đội ngũ chiến thuật Pháo binh (Văn xuôi • MĐ/YC ':')",
        "cover_doc_type": "GIÁO ÁN",
        "cover_title": "HUẤN LUYỆN ĐỘI NGŨ CHIẾN THUẬT PHÁO BINH",
        "cover_style": "demuc_bai_optional",
        "approver": "ĐẠI ĐỘI TRƯỞNG",
        "unit_upper": "ĐẠI ĐỘI ...",
        "unit_maker": "TRUNG ĐỘI PHÁO ...",
        "maker_role": "TRUNG ĐỘI TRƯỞNG",
        "content_item_style": "phan_vdhl",
        "part1_title": "Phần một: Ý ĐỊNH HUẤN LUYỆN",
        "part2_title": "Phần hai: THỰC HÀNH HUẤN LUYỆN",
        "part3_title": "",
        "part2_mode": "dnctpb",
        "has_signal_tables_part1": True,
        "has_practice_table6": False,
        "has_check_part3": False,
        "rules": {
            "cover_unit_upper_bold": False,
            "approval_style": "demuc_bai",
            "p1_muc_dich_colon": True,
            "p1_tg_chuanbi_colon": False,
            "p1_pp_alpha_colon": False,
            "p1_dia_diem_num_style": "title_bold_colon",
            "p1_baodam_1_colon": False,
            "p1_baodam_2_colon": False,
            "p1_baodam_3_colon": False,
            "p1_baodam_456_colon": True,
            "p2_alpha_colon_when_standalone": False,
            "p2_standalone_tg_bold": "regular",
        },
    },
    "ltctpb": {
        "id": "ltctpb",
        "short_name": "6. LTCT PB",
        "name": "Luyện tập chiến thuật Pháo binh (Bảng 7 cột • MĐ/YC ':')",
        "cover_doc_type": "GIÁO ÁN",
        "cover_title": "HUẤN LUYỆN TẬP CHIẾN THUẬT PHÁO BINH",
        "cover_style": "demuc_bai_optional",
        "approver": "ĐẠI ĐỘI TRƯỞNG",
        "unit_upper": "ĐẠI ĐỘI ...",
        "unit_maker": "TRUNG ĐỘI PHÁO ...",
        "maker_role": "TRUNG ĐỘI TRƯỞNG",
        "content_item_style": "phan_vdhl",
        "part1_title": "Phần một: Ý ĐỊNH HUẤN LUYỆN",
        "part2_title": "Phần hai: THỰC HÀNH HUẤN LUYỆN",
        "part3_title": "Phần ba: NHẬN XÉT KẾT THÚC HUẤN LUYỆN",
        "part2_mode": "table7_ltctpb",
        "table_cols": [
            ("VĐHL", 2.0),
            ("TC", 1.4),
            ("HL (Từ... đến...)", 2.1),
            ("HÀNH ĐỘNG CỦA GIÁO VIÊN", 2.75),
            ("HÀNH ĐỘNG CỦA NGƯỜI CHỈ HUY", 2.75),
            ("HÀNH ĐỘNG CỦA PHÂN ĐỘI", 2.75),
            ("QUÂN XANH TẠO GIẢ", 2.25),
        ],
        "has_practice_table6": False,
        "has_check_part3": False,
        "rules": {
            "cover_unit_upper_bold": False,
            "approval_style": "demuc_bai",
            "p1_muc_dich_colon": True,
            "p1_tg_chuanbi_colon": False,
            "p1_pp_alpha_colon": True,
            "p1_dia_diem_num_style": "title_bold_colon",
            "p1_baodam_1_colon": False,
            "p1_baodam_2_colon": False,
            "p1_baodam_3_colon": False,
            "p1_baodam_456_colon": True,
            "p2_standalone_tg_bold": "bold_all",
            "p2_table_outer_tt": False,
            "p2_table_header_upper": True,
            "p2_table_col_num_bold": False,
            "p2_table_method_role_bold": False,
        },
    },
    "ktcnpb": {
        "id": "ktcnpb",
        "short_name": "7. KTCN PB",
        "name": "Kỹ thuật chuyên ngành Pháo binh (Bảng 5+6 cột)",
        "cover_doc_type": "GIÁO ÁN",
        "cover_title": "HUẤN LUYỆN KỸ THUẬT CHUYÊN NGÀNH PHÁO BINH",
        "cover_style": "chuyennganh_muc",
        "approver": "TIỂU ĐOÀN TRƯỞNG",
        "unit_upper": "TIỂU ĐOÀN ...",
        "unit_maker": "ĐẠI ĐỘI ...",
        "maker_role": "PHÓ ĐẠI ĐỘI TRƯỞNG",
        "content_item_style": "number",
        "part1_title": "Phần một: Ý ĐỊNH HUẤN LUYỆN",
        "part2_title": "Phần hai: THỰC HÀNH HUẤN LUYỆN",
        "part3_title": "Phần ba: KIỂM TRA KẾT THÚC HUẤN LUYỆN",
        "part2_mode": "table5_ktcnpb",
        "table_cols": [
            ("TT", 1.2),
            ("NỘI DUNG HUẤN LUYỆN", 7.6),
            ("THỜI GIAN", 1.8),
            ("PHƯƠNG PHÁP", 3.2),
            ("VẬT CHẤT", 2.2),
        ],
        "has_practice_table6": True,
        "practice_title": "II. THỰC HÀNH ÔN LUYỆN",
        "practice_cols": [
            ("NỘI DUNG", 3.3),
            ("THỜI GIAN", 1.6),
            ("NGƯỜI PHỤ TRÁCH", 2.2),
            ("ĐỊA ĐIỂM", 1.9),
            ("TỔ CHỨC - PHƯƠNG PHÁP", 4.7),
            ("KÝ, TÍN HIỆU CHỈ HUY", 2.3),
        ],
        "has_check_part3": True,
        "rules": {
            "cover_unit_upper_bold": False,
            "approval_style": "muc_bai",
            "approval_title": "HUẤN LUYỆN KỸ THUẬT, CHUYÊN NGÀNH PHÁO BINH",
            "p1_muc_dich_colon": False,
            "p1_tg_chuanbi_colon": False,
            "p1_pp_alpha_colon": True,
            "p1_dia_diem_num_style": "plain",
            "p1_baodam_1_colon": False,
            "p1_baodam_2_colon": False,
            "p1_baodam_3_colon": False,
            "p1_baodam_456_colon": True,
            "p2_standalone_tg_bold": "bold_label",
            "p2_table_outer_tt": True,
            "p2_table_header_upper": True,
            "p2_table_col_num_bold": False,
            "p2_table_method_role_bold": False,
            "p2_practice_time_summary_bold": False,
            "p3_qa_style": "num_bold_heading",
            "p3_tg_inline": True,
            "p3_kqkt_header_style": "upper_cb_dv",
        },
    },
    "cntt": {
        "id": "cntt",
        "short_name": "8. CN Thông tin",
        "name": "Chuyên ngành Thông tin (Bảng 3 cột)",
        "cover_doc_type": "GIÁO ÁN",
        "cover_title": "HUẤN LUYỆN CHUYÊN NGÀNH THÔNG TIN",
        "cover_style": "monhoc_bai",
        "approver": "TIỂU ĐOÀN TRƯỞNG",
        "unit_upper": "LỮ ĐOÀN ...",
        "unit_maker": "TIỂU ĐOÀN ...",
        "maker_role": "TRỢ LÝ THÔNG TIN",
        "content_item_style": "number",
        "part1_title": "Phần một: Ý ĐỊNH HUẤN LUYỆN",
        "part2_title": "Phần hai: THỰC HÀNH HUẤN LUYỆN",
        "part3_title": "Phần ba: KIỂM TRA KẾT THÚC HUẤN LUYỆN",
        "part2_mode": "table3_cntt",
        "table_cols": [
            ("VĐHL (Thời gian)", 2.8),
            ("Nội dung", 9.2),
            ("Tổ chức, phương pháp", 4.0),
        ],
        "has_practice_table6": False,
        "has_check_part3": True,
        "rules": {
            "cover_unit_upper_bold": False,
            "cover_monhoc_val_bold": False,
            "approval_style": "muc_bai",
            "p1_muc_dich_colon": False,
            "p1_tg_chuanbi_colon": False,
            "p1_pp_alpha_colon": True,
            "p1_dia_diem_num_style": "plain",
            "p1_baodam_1_colon": False,
            "p1_baodam_2_colon": False,
            "p1_baodam_3_colon": False,
            "p1_baodam_456_colon": True,
            "p2_table_outer_tt": False,
            "p2_table_header_upper": False,
            "p2_table_col_num_bold": False,
            "p2_table_method_role_bold": False,
            "p3_qa_style": "num_bold_heading",
            "p3_tg_inline": False,
            "p3_kqkt_header_style": "upper_full",
        },
    },
    "hldd": {
        "id": "hldd",
        "short_name": "9. Hợp luyện ĐĐ",
        "name": "Hợp luyện Đại đội (Bảng 4 cột • MĐ/YC ':')",
        "cover_doc_type": "GIÁO ÁN",
        "cover_title": "HỢP LUYỆN ĐẠI ĐỘI",
        "cover_style": "demuc_bai_optional",
        "approver": "TIỂU ĐOÀN TRƯỞNG",
        "unit_upper": "TIỂU ĐOÀN ...",
        "unit_maker": "ĐẠI ĐỘI ...",
        "maker_role": "ĐẠI ĐỘI TRƯỞNG",
        "content_item_style": "vdhl",
        "part1_title": "Phần một: Ý ĐỊNH HUẤN LUYỆN",
        "part2_title": "Phần hai: THỰC HÀNH HUẤN LUYỆN",
        "part3_title": "",
        "part2_mode": "table4_hldd",
        "has_col_num_row": True,
        "table_cols": [
            ("NHỮNG VẤN ĐỀ HL", 3.5),
            ("THỜI GIAN (Từ... đến...)", 2.5),
            ("HÀNH ĐỘNG CỦA CHỈ HUY (CHỈ ĐẠO)", 5.4),
            ("HÀNH ĐỘNG CỦA NGƯỜI HỌC", 4.6),
        ],
        "has_practice_table6": False,
        "has_check_part3": True,
        "rules": {
            "cover_unit_upper_bold": False,
            "approval_style": "demuc_only",
            "approval_title": "HUẤN LUYỆN HỢP LUYỆN ĐẠI ĐỘI",
            "p1_muc_dich_colon": True,
            "p1_tg_chuanbi_colon": False,
            "p1_pp_alpha_colon": True,
            "p1_dia_diem_num_style": "title_bold_colon",
            "p1_baodam_1_colon": False,
            "p1_baodam_2_colon": False,
            "p1_baodam_3_colon": False,
            "p1_baodam_456_colon": True,
            "p2_table_outer_tt": False,
            "p2_table_header_upper": True,
            "p2_table_col_num_bold": False,
            "p2_table_method_role_bold": False,
            "p3_kqkt_header_style": "upper_full",
        },
    },
    "khtqga": {
        "id": "khtqga",
        "short_name": "10. KH Thông qua",
        "name": "Kế hoạch thông qua giáo án (Văn xuôi 2 phần)",
        "cover_doc_type": "KẾ HOẠCH",
        "cover_title": "THÔNG QUA GIÁO ÁN HUẤN LUYỆN",
        "cover_style": "khtqga",
        "approver": "TIỂU ĐOÀN TRƯỞNG",
        "unit_upper": "TIỂU ĐOÀN ...",
        "unit_maker": "ĐẠI ĐỘI ...",
        "maker_role": "ĐẠI ĐỘI TRƯỞNG",
        "content_item_style": "number",
        "part1_title": "Phần một: Ý ĐỊNH THÔNG QUA",
        "part2_title": "Phần hai: THỰC HÀNH THÔNG QUA",
        "part3_title": "",
        "part2_mode": "prose",
        "has_practice_table6": False,
        "has_check_part3": False,
        "rules": {
            "cover_unit_upper_bold": False,
            "approval_style": "khtqga",
            "approval_title": "THÔNG QUA GIÁO ÁN",
            "part_title_two_lines": True,
            "p1_muc_dich_colon": False,
            "p1_tg_chuanbi_colon": False,
            "p1_pp_alpha_colon": True,
            "p1_dia_diem_num_style": "plain",
            "p1_baodam_1_colon": False,
            "p1_baodam_2_colon": True,
            "p1_baodam_3_colon": False,
            "p1_baodam_456_colon": True,
            "p2_nhanxet_keep_period": True,
        },
    },
    "ktt": {
        "id": "ktt",
        "short_name": "11. Kiểm tra tuần",
        "name": "Giáo án Kiểm tra tuần / tháng (Bảng 5 cột)",
        "cover_doc_type": "GIÁO ÁN",
        "cover_title": "KIỂM TRA TUẦN (tháng)",
        "cover_style": "ktt",
        "approver": "TIỂU ĐOÀN TRƯỞNG",
        "unit_upper": "TIỂU ĐOÀN ...",
        "unit_maker": "ĐẠI ĐỘI ...",
        "maker_role": "ĐẠI ĐỘI TRƯỞNG",
        "content_item_style": "number",
        "part1_title": "Phần một: Ý ĐỊNH KIỂM TRA",
        "part2_title": "Phần hai: THỰC HÀNH ÔN LUYỆN, KIỂM TRA",
        "part3_title": "",
        "part2_mode": "table5_ktt",
        "table_cols": [
            ("TT", 1.2),
            ("NỘI DUNG", 6.8),
            ("THỜI GIAN", 1.8),
            ("PHƯƠNG PHÁP", 4.0),
            ("VẬT CHẤT", 2.2),
        ],
        "has_practice_table6": False,
        "has_check_part3": True,
        "rules": {
            "cover_unit_upper_bold": False,
            "approval_style": "ktt",
            "approval_title": "KIỂM TRA TUẦN (tháng)",
            "p1_muc_dich_colon": False,
            "p1_tg_chuanbi_colon": True,
            "p1_tg_chuanbi_keep_inline_date": True,
            "p1_pp_alpha_colon": False,
            "p1_dia_diem_num_style": "plain",
            "p1_baodam_1_colon": False,
            "p1_baodam_2_colon": False,
            "p1_baodam_3_colon": False,
            "p1_baodam_456_colon": True,
            "p2_table_outer_tt": True,
            "p2_table_header_upper": True,
            "p2_table_col_num_bold": False,
            "p2_table_method_role_bold": False,
            "p3_kqkt_header_style": "upper_full",
        },
    },
}

DEFAULT_PAGE: Dict[str, Any] = {
    "width_cm": 21.0,
    "height_cm": 29.7,
    "top_cm": 2.5,
    "bottom_cm": 2.0,
    "left_cm": 3.5,
    "right_cm": 1.5,
    "font_name": "Times New Roman",
    "font_size_pt": 14.0,
    "first_line_cm": 1.25,
    "line_spacing": 1.15,
    "date_tab_cm": 7.7,   # Thẳng hàng cột "Ngày ..... tháng ..... năm 202... (nếu có)" trên 1 dòng duy nhất
    "time_tab_cm": 10.8,  # Thẳng hàng cột mốc thời gian "01.40", "00.40"... (dấu ':' sát chữ bên trái)
}


# ============================================================================
# 2. XỬ LÝ BẢNG MÃ TCVN3, DẤU CÂU, CHỐNG TỪ MỒ CÔI & CĂN CỘT NGÀY/GIỜ
# ============================================================================

_TCVN3_MAP = {
    # Chữ hoa TCVN3
    "¡": "Ă", "¢": "Â", "§": "Đ", "£": "Ê", "¤": "Ô", "¥": "Ơ", "¦": "Ư",
    # Chữ thường TCVN3
    "µ": "à", "¸": "á", "¶": "ả", "·": "ã", "¹": "ạ",
    "¨": "ă", "»": "ằ", "¾": "ắ", "¼": "ẳ", "½": "ẵ", "Æ": "ặ",
    "©": "â", "Ç": "ầ", "Ê": "ấ", "È": "ẩ", "É": "ẫ", "Ë": "ậ",
    "®": "đ",
    "Ì": "è", "Ð": "é", "Î": "ẻ", "Ï": "ẽ", "Ñ": "ẹ",
    "ª": "ê", "Ò": "ề", "Õ": "ế", "Ó": "ể", "Ô": "ễ", "Ö": "ệ",
    "×": "ì", "Ý": "í", "Ø": "ỉ", "Ü": "ĩ", "Þ": "ị",
    "ß": "ò", "ã": "ó", "á": "ỏ", "â": "õ", "ä": "ọ",
    "«": "ô", "å": "ồ", "è": "ố", "æ": "ổ", "ç": "ỗ", "é": "ộ",
    "¬": "ơ", "ê": "ờ", "í": "ớ", "ë": "ở", "ì": "ỡ", "î": "ợ",
    "ï": "ù", "ó": "ú", "ñ": "ủ", "ò": "ũ", "ô": "ụ",
    "­": "ư", "õ": "ừ", "ø": "ứ", "ö": "ử", "÷": "ữ", "ù": "ự",
    "ú": "ỳ", "ý": "ý", "û": "ỷ", "ü": "ỹ", "þ": "ỵ",
}

# Chỉ dùng các ký tự phi chữ cái đặc trưng của TCVN3 (không bao giờ trùng nguyên âm tiếng Việt Unicode như ì, ô, é, õ, Ê)
_TCVN3_SIGNATURE_RE = re.compile(r"[µ¶·¸¹¨»¾¼½®§ª«¬÷þ¡¢£¤¥¦]")


def _get_effective_run_font(run, para: Optional[Paragraph] = None) -> str:
    if run.font and run.font.name:
        return run.font.name
    rPr = run._r.find(qn("w:rPr"))
    if rPr is not None:
        rf = rPr.find(qn("w:rFonts"))
        if rf is not None:
            for attr in ("w:ascii", "w:hAnsi", "w:cs"):
                val = rf.get(qn(attr))
                if val:
                    return val
    if para is not None and para.style and para.style.font and para.style.font.name:
        return para.style.font.name
    return ""


def fix_tcvn3(text: str, font_name: Optional[str] = None) -> str:
    """Chuyển mã TCVN3 (.VnTime) sang Unicode — kể cả trường hợp chữ TCVN3 bị đổi font sang Times New Roman (vd: 'Bµi:')."""
    if not text:
        return text
    if font_name and font_name.lower().strip().startswith(".vn"):
        return "".join(_TCVN3_MAP.get(ch, ch) for ch in text)
    if _TCVN3_SIGNATURE_RE.search(text):
        def _conv_token(m):
            tok = m.group(0)
            if _TCVN3_SIGNATURE_RE.search(tok):
                return "".join(_TCVN3_MAP.get(ch, ch) for ch in tok)
            return tok
        return re.sub(r"\S+", _conv_token, text)
    return text


def _get_effective_run_bi(run, para: Optional[Paragraph] = None, font_name: str = "") -> Tuple[bool, bool]:
    """Xác định chính xác trạng thái Đậm/Nghiêng thực tế của run (kể cả kế thừa Style hoặc tên font 'Times New Roman Bold')."""
    b_val = run.bold if run is not None else None
    i_val = run.italic if run is not None else None

    if b_val is None or i_val is None:
        st = getattr(run, "style", None) if run is not None else None
        visited = set()
        while st is not None and id(st) not in visited:
            visited.add(id(st))
            sf = getattr(st, "font", None)
            if sf is not None:
                if b_val is None and sf.bold is not None:
                    b_val = bool(sf.bold)
                if i_val is None and sf.italic is not None:
                    i_val = bool(sf.italic)
            st = getattr(st, "base_style", None)

    if (b_val is None or i_val is None) and para is not None:
        st = getattr(para, "style", None)
        visited = set()
        while st is not None and id(st) not in visited:
            visited.add(id(st))
            sf = getattr(st, "font", None)
            if sf is not None:
                if b_val is None and sf.bold is not None:
                    b_val = bool(sf.bold)
                if i_val is None and sf.italic is not None:
                    i_val = bool(sf.italic)
            st = getattr(st, "base_style", None)

    fl = (font_name or "").lower()
    if b_val is None and ("bold" in fl or fl.endswith("h")):
        b_val = True
    if i_val is None and ("italic" in fl or "oblique" in fl):
        i_val = True

    return bool(b_val), bool(i_val)


def _strip_single_period(s: str) -> str:
    """Chỉ xóa 01 dấu chấm đơn ở cuối tiêu đề; TUYỆT ĐỐI bảo toàn chuỗi dấu chấm dẫn ('..', '...', '........')."""
    st = (s or "").strip()
    if st.endswith(".") and not st.endswith(".."):
        return st[:-1].rstrip()
    return st


def _strip_heading_punct(s: str) -> str:
    """Xóa dấu ':' và tối đa 01 dấu '.' đơn ở cuối tiêu đề; TUYỆT ĐỐI bảo toàn chuỗi chấm dẫn ('...')."""
    st = (s or "").strip()
    while st:
        if st.endswith(":"):
            st = st[:-1].rstrip()
        elif st.endswith(".") and not st.endswith(".."):
            st = st[:-1].rstrip()
        else:
            break
    return st


def _upper_keep_parens(s: str) -> str:
    """Chuyển tiêu đề cột sang CHỮ HOA nhưng giữ nguyên chữ hoa/thường bên trong ngoặc đơn (vd: '(Từ... đến...)')."""
    parts = re.split(r"(\([^\)]*\))", s or "")
    out = []
    for p in parts:
        if p.startswith("(") and p.endswith(")"):
            out.append(re.sub(r"(\.{3,})(?=[A-Za-zÀ-ỹĐđ])", r"\1 ", p))
        else:
            out.append(p.upper())
    return "".join(out)


def _is_dot_leader_only(s: str) -> bool:
    return bool(re.fullmatch(r"[\.\s…_]+", s)) and ("." in s or "…" in s or "_" in s)


def normalize_punctuation_and_spaces(text: str) -> str:
    """Chuẩn hóa dấu câu, khoảng trắng, ký hiệu đầu dòng và lỗi gõ thường gặp."""
    if not text:
        return ""
    s = text.replace("\u00a0", " ").replace("\t", " ").strip()
    s = s.replace("…", "...")
    if not s:
        return ""

    if _is_dot_leader_only(s):
        cnt = len(re.sub(r"\s+", "", s))
        return "." * min(max(cnt, 3), 118)

    # Đồng bộ gạch đầu dòng en-dash / em-dash sang '-'
    s = re.sub(r"^[–—−]\s*", "- ", s)

    # Sửa lỗi gõ TELEX & lỗi chính tả tiêu đề phổ biến: VDDHL2 -> VĐHL 2, đ/ c -> đ/c, 1số -> 1 số
    s = re.sub(r"\bVDDHL(?=\s*\d|\b)", "VĐHL", s, flags=re.IGNORECASE)
    s = re.sub(r"\bVấn\s*đề\s*huấn\s*luyên\b", "Vấn đề huấn luyện", s)
    s = re.sub(r"\bVẤN\s*ĐỀ\s*HUẤN\s*LUYÊN\b", "VẤN ĐỀ HUẤN LUYỆN", s)
    s = re.sub(r"\bhuân\s*luyện\b", "huấn luyện", s)
    s = re.sub(r"\bHUÂN\s*LUYỆN\b", "HUẤN LUYỆN", s)
    s = re.sub(r"\bMục\s*đich\b", "Mục đích", s)
    s = re.sub(r"\bMỤC\s*ĐICH\b", "MỤC ĐÍCH", s)
    s = re.sub(r"\bHan\s*chế\b", "Hạn chế", s)
    s = re.sub(r"\bThười\s*gian\b", "Thời gian", s)
    s = re.sub(r"\bbồ\s*dưỡng\s*cán\s*bộ\b", "bồi dưỡng cán bộ", s)
    s = re.sub(r"\bBiện\s*pháp\s*khác\s*phục\b", "Biện pháp khắc phục", s)
    s = re.sub(r"\bđ/\s+c\b", "đ/c", s, flags=re.IGNORECASE)
    s = re.sub(
        r"\b(\d+)((?=[a-zàáảãạăắằẳẵặâấầẩẫậđèéẻẽẹêếềểễệìíỉĩịòóỏõọôốồổỗộơớờởỡợùúủũụưứừửữựỳýỷỹỵ]*"
        r"[àáảãạăắằẳẵặâấầẩẫậđèéẻẽẹêếềểễệìíỉĩịòóỏõọôốồổỗộơớờởỡợùúủũụưứừửữựỳýỷỹỵ])"
        r"[a-zàáảãạăắằẳẵặâấầẩẫậđèéẻẽẹêếềểễệìíỉĩịòóỏõọôốồổỗộơớờởỡợùúủũụưứừửữựỳýỷỹỵ]{2,})\b",
        r"\1 \2",
        s,
    )

    # Xóa khoảng trắng thừa trước , . : ; ! ? ) và sau (
    s = re.sub(r"\s+([,:;!\?\)])", r"\1", s)
    s = re.sub(r"\s+\.(?!\.)", ".", s)
    s = re.sub(r"\(\s+", "(", s)

    # Đảm bảo đúng 1 khoảng trắng sau , ; ) ” và sau dấu : (bảo toàn số thập phân tiếng Việt 8,0 / 7,62mm và giờ 06:30)
    s = re.sub(r"([;\)”])([^\s\.,;:\)\?!\"”])", r"\1 \2", s)
    s = re.sub(r"(?<!\d),([^\s\.,;:\)\?!\"”])", r", \1", s)
    s = re.sub(r"(?<=\d),([^\s\d\.,;:\)\?!\"”])", r", \1", s)
    s = re.sub(r":([^\s\d\.,;:\)\"”])", r": \1", s)

    # Đảm bảo khoảng trắng sau dấu chấm hết câu khi dính liền chữ hoa tiếng Việt tiếp theo
    s = re.sub(
        r"(?<=[a-zàáảãạăắằẳẵặâấầẩẫậđèéẻẽẹêếềểễệìíỉĩịòóỏõọôốồổỗộơớờởỡợùúủũụưứừửữựỳýỷỹỵ])\."
        r"(?=[A-ZĐÁÀẢÃẠĂẮẰẲẴẶÂẤẦẨẪẬÉÈẺẼẸÊẾỀỂỄỆÍÌỈĨỊÓÒỎÕỌÔỐỒỔỖỘƠỚỜỞỠỢÚÙỦŨỤƯỨỪỬỮỰÝỲỶỸỴ])",
        ". ",
        s,
    )

    # Chuẩn hóa số La Mã đầu dòng thiếu dấu chấm (vd: "II NỘI DUNG", "V: ĐỊA ĐIỂM", "IV- TỔ CHỨC")
    s = re.sub(
        r"^(I|II|III|IV|V|VI|VII|VIII|IX|X|XI)(?:\s*[\-\:]\s*|\s+)"
        r"(?=(?:MỤC\s*ĐÍCH|NỘI\s*DUNG|THỜI\s*GIAN|TỔ\s*CHỨC|ĐỊA\s*ĐIỂM|BẢO\s*ĐẢM|VẬT\s*CHẤT|"
        r"THÀNH\s*PHẦN|TÌNH\s*HUỐNG|TÍN\s*HIỆU|MẬT\s*DANH|THỦ\s*TỤC|HẠ\s*KHOA\s*MỤC|PHỔ\s*BIẾN|"
        r"GIẢNG|THỰC\s*HÀNH|HƯỚNG\s*DẪN|NÊU\s*|XỬ\s*LÝ|LUYỆN\s*TẬP|NHẬN\s*XÉT|THÔNG\s*QUA|YÊU\s*CẦU|"
        r"Vấn\s*đề\s*huấn\s*luyện|[A-ZĐÁÀẢÃẠĂẮẰẲẴẶÂẤẦẨẪẬÉÈẺẼẸÊẾỀỂỄỆÍÌỈĨỊÓÒỎÕỌÔỐỒỔỖỘƠỚỜỞỠỢÚÙỦŨỤƯỨỪỬỮỰÝỲỶỸỴ]{2,}))",
        r"\1. ",
        s,
    )

    # Đảm bảo 1 khoảng trắng sau đề mục số/La Mã và sau -, +, *
    s = re.sub(r"^((?:[IVX]+|\d+)\.)([^\s\d\.])", r"\1 \2", s)
    s = re.sub(r"^([\-\+\*])([^\s\-\+\*])", r"\1 \2", s)

    # Chuẩn hóa VĐHL1: -> VĐHL 1:
    s = re.sub(r"^(VĐHL)\s*(\d+)\s*([:\.\-])\s*", r"VĐHL \2: ", s, flags=re.IGNORECASE)

    # Chuẩn hóa mốc thời gian bị cách sau dấu chấm: "01. 40" -> "01.40" (nhưng giữ nguyên "00. ...")
    s = re.sub(r"\b(\d{2})\.\s+(\d{2})\b", r"\1.\2", s)

    # Thu gọn chuỗi chấm dẫn quá dài gây tràn dòng vô ích
    s = re.sub(r"\.{5,}", lambda m: "." * min(len(m.group(0)), 68), s)

    s = re.sub(r" {2,}", " ", s).strip()
    return s


def _has_long_dots(text: str) -> bool:
    return bool(re.search(r"\.{4,}", text))


def _ensure_period(text: str) -> str:
    """Đảm bảo câu nội dung kết thúc bằng dấu chấm chuẩn (không thêm chồng lên dấu câu sẵn có hoặc dòng chấm dẫn)."""
    s = text.strip()
    if not s:
        return s
    # Chuẩn hóa ký hiệu kết thúc './.' ở cuối dòng thành '.' gọn gàng (hoặc giữ dấu chấm chuẩn)
    if s.endswith("./."):
        return s
    if s[-1] in ".:;?!…)" or s.endswith(("...", '."', '?"', '!"', ".”", "?”", "!”")):
        return s
    if re.search(r"\b\d{1,2}[\.:]\d{2}$", s):
        return s
    return s + "."


def _cap_sentence_start(text: str) -> str:
    """Viết hoa chữ cái đầu câu khi tách phần nội dung sau dấu ':' xuống dòng mới độc lập."""
    s = text.strip()
    if s and s[0].isalpha() and s[0].islower():
        return s[0].upper() + s[1:]
    return s


def prevent_orphan_word(text: str) -> str:
    """
    Chống từ mồ côi: gắn 2 từ cuối câu bằng khoảng trắng không ngắt (\u00a0) để
    KHÔNG BAO GIỜ có 1 từ đứng lẻ loi ở dòng cuối.
    Tự động bỏ qua dòng có Tab, dòng toàn dấu chấm hoặc từ cuối là chuỗi chấm dẫn '...'.
    """
    if not text or "\t" in text or _is_dot_leader_only(text) or _has_long_dots(text):
        return text
    lead = " " if text.startswith(" ") else ""
    core = text.strip()
    parts = core.split(" ")
    if len(parts) >= 4:
        if "..." in parts[-1] or "___" in parts[-1]:
            return text
        return lead + " ".join(parts[:-2]) + " " + parts[-2] + "\u00a0" + parts[-1]
    return text


def format_aligned_date_line(text: str) -> Optional[Tuple[str, str]]:
    """
    Phát hiện dòng ngày tháng trong mục Thời gian chuẩn bị (hỗ trợ cả ngày điền thật lẫn ngày chấm mẫu).
    Đặt dấu ':' SÁT chữ bên trái, chuẩn bị chuỗi bên phải để căn thẳng hàng bằng Tab Stop cố định.
    """
    m = re.match(
        r"^([^:]{3,115}?)\s*:\s*[\.\s]*"
        r"((?:\d{1,2}\s*(?:giờ|h)\s*\d{0,2}[\s,\.]*)?"
        r"ngày[\.\s\d\/\-]*(?:tháng[\.\s\d\/\-]*năm[\.\s\d]*|\d{1,2}\/\d{1,2}\/20\d{2})"
        r"(?:\s*\([^\)]+\))?[\.\s]*)$",
        text,
        flags=re.IGNORECASE,
    )
    if not m:
        return None

    left_label = m.group(1).strip()
    raw_date = _strip_single_period(m.group(2).strip())

    # Giữ nguyên đuôi "(nếu có)" nếu có
    note_suffix = ""
    m_note = re.search(r"(\([^\)]+\))\s*$", raw_date)
    if m_note:
        note_suffix = " " + m_note.group(1).strip()
        raw_date = raw_date[: m_note.start()].strip()

    # Giữ nguyên tiền tố giờ (vd: "15 giờ 00 ") nếu có
    hour_prefix = ""
    m_hr = re.match(r"^(\d{1,2}\s*(?:giờ|h)\s*\d{0,2})[\s,\.]*(ngày.*)$", raw_date, flags=re.IGNORECASE)
    if m_hr:
        hour_prefix = m_hr.group(1).strip() + ", "
        raw_date = m_hr.group(2).strip()

    # Trường hợp đã điền ngày/tháng thật (vd: Ngày 15 tháng 12 năm 2026 hoặc Ngày 15/12/2026)
    m_slash = re.match(r"^ngày\s*(\d{1,2})\/(\d{1,2})\/(20\d{2})$", raw_date, flags=re.IGNORECASE)
    if m_slash:
        d_s, mo_s, y_s = m_slash.group(1).zfill(2), m_slash.group(2).zfill(2), m_slash.group(3)
        prefix_word = "ngày" if hour_prefix else "Ngày"
        return left_label, f"{hour_prefix}{prefix_word} {d_s} tháng {mo_s} năm {y_s}{note_suffix}"

    m_parts = re.match(
        r"^ngày([\.\s\d]*)tháng([\.\s\d]*)năm([\.\s\d]*)$",
        raw_date,
        flags=re.IGNORECASE,
    )
    if m_parts:
        d_digits = re.search(r"\d{1,2}", m_parts.group(1))
        mo_digits = re.search(r"\d{1,2}", m_parts.group(2))
        y_digits = re.search(r"20\d{2}", m_parts.group(3))
        d_str = d_digits.group(0).zfill(2) if d_digits else "....."
        mo_str = mo_digits.group(0).zfill(2) if mo_digits else "....."
        y_str = y_digits.group(0) if y_digits else "202..."
        prefix_word = "ngày" if hour_prefix else "Ngày"
        return left_label, f"{hour_prefix}{prefix_word} {d_str} tháng {mo_str} năm {y_str}{note_suffix}"

    clean_raw = raw_date[0].upper() + raw_date[1:] if not hour_prefix and raw_date else raw_date
    return left_label, f"{hour_prefix}{clean_raw}{note_suffix}"


def format_aligned_time_line(text: str) -> Optional[Tuple[str, str]]:
    """
    Phát hiện dòng thời gian trong III. THỜI GIAN (cả có gạch đầu dòng '- Thời gian...: 00.40'
    lẫn dòng tổng 'Toàn bài: 01.40', 'Thời gian thông qua toàn bài: 01.00', và dòng mẫu '00. ... (15 - 20%)').
    Đặt dấu ':' SÁT chữ bên trái, chỉ Tab cột mốc số thời gian!
    """
    m = re.match(
        r"^((?:[\-\+]\s*)?[^:]{2,72}?)\s*:\s*"
        r"((?:\d{1,2}\s*[\.:h]\s*(?:\d{2}|\.{2,})|\d+\s*(?:giờ|phút|tiết)\b|\.{3,}\s*(?:giờ|phút)\b).*)$",
        text,
        flags=re.IGNORECASE,
    )
    if not m:
        return None
    left_label = m.group(1).strip()
    # Không can thiệp nếu là tiêu đề tiểu mục số (vd: "1. Thời gian chuẩn bị huấn luyện")
    if re.match(r"^\d+\s*[\.\-\)]", left_label):
        return None
    time_val = m.group(2).strip()
    time_val = re.sub(r"\b(\d{1,2})\s*[:h]\s*(\d{2})\b", lambda x: f"{x.group(1).zfill(2)}.{x.group(2)}", time_val)
    time_val = re.sub(r"\b(\d{1,2})\s*\.\s*(\d{2})\b", lambda x: f"{x.group(1).zfill(2)}.{x.group(2)}", time_val)
    return left_label, time_val


# ============================================================================
# 3. TIỆN ÍCH OOXML (SAO CHÉP QUAN HỆ MEDIA, ENTER THẬT, LỀ A4, BẢNG CHUẨN)
# ============================================================================

_REL_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"


def _copy_xml_with_rels(element, src_part, dst_part):
    """
    Sao chép sâu phần tử XML (<w:drawing>, <w:pict>, <w:p>, <w:tbl>...) và ánh xạ lại toàn bộ
    r:embed / r:id / r:link sang tài liệu đích để BẢO TOÀN 100% hình ảnh, sơ đồ chiến thuật, đối tượng nhúng.
    """
    cloned = copy.deepcopy(element)
    if src_part is None or dst_part is None or src_part is dst_part:
        return cloned

    for node in cloned.iter():
        for attr_name in list(node.attrib.keys()):
            if attr_name.startswith(f"{{{_REL_NS}}}") or attr_name in ("{urn:schemas-microsoft-com:office:office}relid",):
                old_rid = node.attrib.get(attr_name)
                if old_rid and old_rid in src_part.rels:
                    rel = src_part.rels[old_rid]
                    if rel.is_external:
                        new_rid = dst_part.relate_to(rel.target_ref, rel.reltype, is_external=True)
                    else:
                        new_rid = dst_part.relate_to(rel.target_part, rel.reltype)
                    node.attrib[attr_name] = new_rid
    return cloned


def _set_run_font(run, font_name: str = "Times New Roman", size_pt: float = 14.0,
                  bold: Optional[bool] = None, italic: Optional[bool] = None,
                  underline: Optional[bool] = None):
    run.font.name = font_name
    run.font.size = Pt(size_pt)
    if bold is not None:
        run.bold = bold
    if italic is not None:
        run.italic = italic
    if underline is not None:
        run.underline = underline
    rPr = run._r.get_or_add_rPr()
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = OxmlElement("w:rFonts")
        rPr.insert(0, rFonts)
    for attr in ("w:ascii", "w:hAnsi", "w:cs", "w:eastAsia"):
        rFonts.set(qn(attr), font_name)


def _apply_zero_spacing_pPr(p: Paragraph, line_spacing: float = 1.15):
    pf = p.paragraph_format
    pf.space_before = Pt(0)
    pf.space_after = Pt(0)
    pf.line_spacing = line_spacing


def _add_blank_enters(container, count: int, page_cfg: Dict[str, Any], size_pt: Optional[float] = None):
    """Tạo khoảng trống bằng dòng Enter thật (space_before = 0 pt, space_after = 0 pt)."""
    sz = size_pt or page_cfg["font_size_pt"]
    for _ in range(count):
        p = container.add_paragraph()
        _apply_zero_spacing_pPr(p, page_cfg["line_spacing"])
        pf = p.paragraph_format
        pf.first_line_indent = Cm(0)
        pf.left_indent = Cm(0)
        r = p.add_run("")
        _set_run_font(r, page_cfg["font_name"], sz)


def _add_p(container, text: str, page_cfg: Dict[str, Any],
           bold: bool = False, italic: bool = False, underline: bool = False,
           align=WD_ALIGN_PARAGRAPH.JUSTIFY,
           first_line_cm: float = 0.0,
           left_indent_cm: float = 0.0,
           size_pt: Optional[float] = None,
           page_break_before: bool = False,
           keep_with_next: bool = False,
           tab_stop_cm: Optional[float] = None,
           no_orphan: bool = True,
           extra_drawings: Optional[List[Any]] = None) -> Paragraph:
    p = container.add_paragraph()
    # Dòng chứa chuỗi chấm dẫn dài không dùng JUSTIFY để tránh kéo giãn chữ phía trước
    if align == WD_ALIGN_PARAGRAPH.JUSTIFY and _has_long_dots(text):
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    else:
        p.alignment = align
    pf = p.paragraph_format
    pf.first_line_indent = Cm(first_line_cm)
    pf.left_indent = Cm(left_indent_cm)
    pf.right_indent = Cm(0)
    pf.space_before = Pt(0)
    pf.space_after = Pt(0)
    pf.line_spacing = page_cfg["line_spacing"]
    pf.page_break_before = page_break_before
    pf.keep_with_next = keep_with_next
    if tab_stop_cm is not None:
        pf.tab_stops.add_tab_stop(Cm(tab_stop_cm), WD_TAB_ALIGNMENT.LEFT)

    final_txt = prevent_orphan_word(text) if (no_orphan and align == WD_ALIGN_PARAGRAPH.JUSTIFY) else text
    if final_txt or not extra_drawings:
        run = p.add_run(final_txt)
        _set_run_font(
            run,
            page_cfg["font_name"],
            size_pt or page_cfg["font_size_pt"],
            bold=bold,
            italic=italic,
            underline=underline if underline else None,
        )
    if extra_drawings:
        for dr_el in extra_drawings:
            if dr_el.tag.endswith("}oMath") or dr_el.tag.endswith("}oMathPara"):
                p._p.append(dr_el)
            else:
                r_img = p.add_run()
                r_img._r.append(dr_el)
    return p


def _add_p_mixed(container, segments: List[Tuple[str, bool, bool]], page_cfg: Dict[str, Any],
                 align=WD_ALIGN_PARAGRAPH.JUSTIFY,
                 first_line_cm: float = 0.0,
                 left_indent_cm: float = 0.0,
                 size_pt: Optional[float] = None,
                 page_break_before: bool = False,
                 keep_with_next: bool = False,
                 tab_stop_cm: Optional[float] = None,
                 no_orphan: bool = True,
                 extra_drawings: Optional[List[Any]] = None) -> Paragraph:
    full_txt = "".join(s[0] for s in segments)
    p = container.add_paragraph()
    if align == WD_ALIGN_PARAGRAPH.JUSTIFY and _has_long_dots(full_txt):
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    else:
        p.alignment = align
    pf = p.paragraph_format
    pf.first_line_indent = Cm(first_line_cm)
    pf.left_indent = Cm(left_indent_cm)
    pf.right_indent = Cm(0)
    pf.space_before = Pt(0)
    pf.space_after = Pt(0)
    pf.line_spacing = page_cfg["line_spacing"]
    pf.page_break_before = page_break_before
    pf.keep_with_next = keep_with_next
    if tab_stop_cm is not None:
        pf.tab_stops.add_tab_stop(Cm(tab_stop_cm), WD_TAB_ALIGNMENT.LEFT)

    sz = size_pt or page_cfg["font_size_pt"]
    non_empty = [(t, b, it) for (t, b, it) in segments if t]
    for idx, (txt, is_bold, is_italic) in enumerate(non_empty):
        if idx == len(non_empty) - 1 and no_orphan and p.alignment == WD_ALIGN_PARAGRAPH.JUSTIFY:
            txt = prevent_orphan_word(txt)
        r = p.add_run(txt)
        _set_run_font(r, page_cfg["font_name"], sz, bold=is_bold, italic=is_italic)
    if extra_drawings:
        for dr_el in extra_drawings:
            if dr_el.tag.endswith("}oMath") or dr_el.tag.endswith("}oMathPara"):
                p._p.append(dr_el)
            else:
                r_img = p.add_run()
                r_img._r.append(dr_el)
    return p


def _setup_page_and_header(doc: Document, page_cfg: Dict[str, Any]):
    """Thiết lập khổ A4, lề chuẩn, xóa giãn cách ảo trong docDefaults & Normal, đánh số trang Header ẩn trang đầu."""
    # Xóa hoàn toàn giãn cách đoạn ảo (space_after=8pt) mặc định của Word docDefaults
    styles_el = doc.styles.element
    doc_defaults = styles_el.find(qn("w:docDefaults"))
    if doc_defaults is not None:
        pPrDef = doc_defaults.find(qn("w:pPrDefault"))
        if pPrDef is None:
            pPrDef = OxmlElement("w:pPrDefault")
            doc_defaults.append(pPrDef)
        pPr = pPrDef.find(qn("w:pPr"))
        if pPr is None:
            pPr = OxmlElement("w:pPr")
            pPrDef.append(pPr)
        old_sp = pPr.find(qn("w:spacing"))
        if old_sp is not None:
            pPr.remove(old_sp)
        line_val = int(round(page_cfg["line_spacing"] * 240))
        pPr.append(parse_xml(f'<w:spacing {nsdecls("w")} w:before="0" w:after="0" w:line="{line_val}" w:lineRule="auto"/>'))

    normal = doc.styles["Normal"]
    normal.font.name = page_cfg["font_name"]
    normal.font.size = Pt(page_cfg["font_size_pt"])
    normal.paragraph_format.space_before = Pt(0)
    normal.paragraph_format.space_after = Pt(0)
    normal.paragraph_format.line_spacing = page_cfg["line_spacing"]
    n_rPr = normal.element.get_or_add_rPr()
    n_rFonts = n_rPr.find(qn("w:rFonts"))
    if n_rFonts is None:
        n_rFonts = OxmlElement("w:rFonts")
        n_rPr.insert(0, n_rFonts)
    for attr in ("w:ascii", "w:hAnsi", "w:cs", "w:eastAsia"):
        n_rFonts.set(qn(attr), page_cfg["font_name"])

    for sec in doc.sections:
        sec.orientation = WD_ORIENT.PORTRAIT
        sec.page_width = Cm(page_cfg["width_cm"])
        sec.page_height = Cm(page_cfg["height_cm"])
        sec.top_margin = Cm(page_cfg["top_cm"])
        sec.bottom_margin = Cm(page_cfg["bottom_cm"])
        sec.left_margin = Cm(page_cfg["left_cm"])
        sec.right_margin = Cm(page_cfg["right_cm"])
        sec.header_distance = Cm(1.25)
        sec.footer_distance = Cm(1.25)
        sec.different_first_page_header_footer = True

        # Đảm bảo Header trang đầu trống tuyệt đối
        f_hdr = sec.first_page_header
        f_hdr.is_linked_to_previous = False
        if f_hdr.paragraphs:
            f_hdr.paragraphs[0].text = ""

        # Đánh số trang căn giữa ở Header từ trang 2 trở đi
        header = sec.header
        header.is_linked_to_previous = False
        hp = header.paragraphs[0] if header.paragraphs else header.add_paragraph()
        hp.text = ""
        hp.alignment = WD_ALIGN_PARAGRAPH.CENTER
        _apply_zero_spacing_pPr(hp, 1.0)
        run = hp.add_run()
        _set_run_font(run, page_cfg["font_name"], 13.5, bold=False)
        for tag, val in (("begin", None), (None, " PAGE "), ("separate", None), ("end", None)):
            if tag:
                el = OxmlElement("w:fldChar")
                el.set(qn("w:fldCharType"), tag)
            else:
                el = OxmlElement("w:instrText")
                el.set(qn("xml:space"), "preserve")
                el.text = val
            run._r.append(el)


def _set_table_borders_and_Padding(table, sz: str = "4", color: str = "000000"):
    tblPr = table._tbl.tblPr
    for tag in ("w:tblBorders", "w:tblCellMar"):
        old = tblPr.find(qn(tag))
        if old is not None:
            tblPr.remove(old)
    tblPr.append(parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'<w:top w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'<w:left w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'<w:bottom w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'<w:right w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'<w:insideH w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'<w:insideV w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'</w:tblBorders>'
    ))
    # Lề ô gọn chuẩn (0.14 cm trái/phải, 0.10 cm trên/dưới) để không bẻ gãy từ trong các cột hẹp như "Đơn vị", "Điểm"
    tblPr.append(parse_xml(
        f'<w:tblCellMar {nsdecls("w")}>'
        f'<w:top w:w="56" w:type="dxa"/>'
        f'<w:left w:w="80" w:type="dxa"/>'
        f'<w:bottom w:w="56" w:type="dxa"/>'
        f'<w:right w:w="80" w:type="dxa"/>'
        f'</w:tblCellMar>'
    ))


def _set_table_grid_only(table, widths_cm: List[float]):
    """Thiết lập tblLayout=fixed và tblGrid chuẩn (tôn trọng các ô có gridSpan > 1)."""
    table.autofit = False
    tblPr = table._tbl.tblPr
    old_lay = tblPr.find(qn("w:tblLayout"))
    if old_lay is not None:
        tblPr.remove(old_lay)
    tblPr.append(parse_xml(f'<w:tblLayout {nsdecls("w")} w:type="fixed"/>'))

    old_w = tblPr.find(qn("w:tblW"))
    if old_w is not None:
        tblPr.remove(old_w)
    total_dxa = sum(int(round(w * 567)) for w in widths_cm)
    tblPr.append(parse_xml(f'<w:tblW {nsdecls("w")} w:w="{total_dxa}" w:type="dxa"/>'))

    if table._tbl.tblGrid is not None:
        table._tbl.remove(table._tbl.tblGrid)
    grid = OxmlElement("w:tblGrid")
    for w in widths_cm:
        gc = OxmlElement("w:gridCol")
        gc.set(qn("w:w"), str(int(round(w * 567))))
        grid.append(gc)
    table._tbl.insert(1, grid)

    # Cập nhật tcW chuẩn cho từng <w:tc> dựa trên gridSpan thực tế của ô đó
    for tr in table._tbl.tr_lst:
        col_cursor = 0
        for tc in tr.tc_lst:
            tcPr = tc.get_or_add_tcPr()
            gs_el = tcPr.find(qn("w:gridSpan"))
            span = int(gs_el.get(qn("w:val"))) if gs_el is not None else 1
            span_w_cm = sum(widths_cm[col_cursor: col_cursor + span]) if col_cursor < len(widths_cm) else 2.0
            col_cursor += span
            tcW = tcPr.find(qn("w:tcW"))
            if tcW is None:
                tcW = OxmlElement("w:tcW")
                tcPr.append(tcW)
            tcW.set(qn("w:w"), str(int(round(span_w_cm * 567))))
            tcW.set(qn("w:type"), "dxa")


def _mark_header_row(row_or_tr):
    tr = row_or_tr._tr if hasattr(row_or_tr, "_tr") else row_or_tr
    trPr = tr.get_or_add_trPr()
    if trPr.find(qn("w:tblHeader")) is None:
        trPr.append(OxmlElement("w:tblHeader"))
    if trPr.find(qn("w:cantSplit")) is None:
        trPr.append(OxmlElement("w:cantSplit"))


def _mark_cant_split(row_or_tr):
    tr = row_or_tr._tr if hasattr(row_or_tr, "_tr") else row_or_tr
    trPr = tr.get_or_add_trPr()
    if trPr.find(qn("w:cantSplit")) is None:
        trPr.append(OxmlElement("w:cantSplit"))


def _set_tc_border_overrides(tc, hide_top: bool = False, hide_bottom: bool = False):
    """Ẩn đường kẻ ngang nội bộ giữa các mục con (I, 1, 2, 3...) thuộc cùng 1 khối lớn trong bảng 5 cột có cột ngoài TT."""
    if not hide_top and not hide_bottom:
        return
    tcPr = tc.get_or_add_tcPr()
    tcBorders = tcPr.find(qn("w:tcBorders"))
    if tcBorders is None:
        tcBorders = OxmlElement("w:tcBorders")
        tcPr.append(tcBorders)
    if hide_top:
        old = tcBorders.find(qn("w:top"))
        if old is not None:
            tcBorders.remove(old)
        el = OxmlElement("w:top")
        el.set(qn("w:val"), "none")
        tcBorders.append(el)
    if hide_bottom:
        old = tcBorders.find(qn("w:bottom"))
        if old is not None:
            tcBorders.remove(old)
        el = OxmlElement("w:bottom")
        el.set(qn("w:val"), "none")
        tcBorders.append(el)


def _attach_header_rows_to_first_data_row(table):
    """Gắn keepNext cho mọi <w:p> (kể cả ô vMerge=continue) của các hàng tiêu đề bảng để tiêu đề không bao giờ đứng mồ côi cuối trang."""
    for tr in table._tbl.tr_lst:
        trPr = tr.find(qn("w:trPr"))
        if trPr is not None and trPr.find(qn("w:tblHeader")) is not None:
            for p_el in tr.iter(qn("w:p")):
                pPr = p_el.find(qn("w:pPr"))
                if pPr is None:
                    pPr = OxmlElement("w:pPr")
                    p_el.insert(0, pPr)
                if pPr.find(qn("w:keepNext")) is None:
                    pPr.append(OxmlElement("w:keepNext"))


def _set_tc_vcenter(tc):
    tcPr = tc.get_or_add_tcPr()
    old = tcPr.find(qn("w:vAlign"))
    if old is not None:
        tcPr.remove(old)
    tcPr.append(parse_xml(f'<w:vAlign {nsdecls("w")} w:val="center"/>'))


# ============================================================================
# 4. ĐỌC XML THEO ĐÚNG THỨ TỰ, GIẢI MÃ ĐÁNH SỐ TỰ ĐỘNG (<w:numPr>), TÁCH 3 KHỐI & METADATA
# ============================================================================

def _int_to_roman(n: int) -> str:
    if n <= 0:
        return str(n)
    vals = [(1000, "M"), (900, "CM"), (500, "D"), (400, "CD"),
            (100, "C"), (90, "XC"), (50, "L"), (40, "XL"),
            (10, "X"), (9, "IX"), (5, "V"), (4, "IV"), (1, "I")]
    out = []
    for v, sym in vals:
        while n >= v:
            out.append(sym)
            n -= v
    return "".join(out)


def _int_to_alpha(n: int, upper: bool = False) -> str:
    if n <= 0:
        return str(n)
    chars = []
    cur = n
    while cur > 0:
        cur -= 1
        chars.append(chr((65 if upper else 97) + (cur % 26)))
        cur //= 26
    return "".join(reversed(chars))


def _format_num_value(val: int, num_fmt: str) -> str:
    nf = (num_fmt or "decimal").strip()
    if nf == "upperRoman":
        return _int_to_roman(val)
    if nf == "lowerRoman":
        return _int_to_roman(val).lower()
    if nf == "upperLetter":
        return _int_to_alpha(val, upper=True)
    if nf == "lowerLetter":
        return _int_to_alpha(val, upper=False)
    if nf == "decimalZero":
        return f"{val:02d}"
    if nf in ("bullet", "none"):
        return ""
    return str(val)


def _build_num_prefix_map(src_doc: Document) -> Dict[Any, str]:
    """
    Giải mã chính xác toàn bộ đánh số tự động OOXML (<w:numPr> + word/numbering.xml + style numPr)
    theo đúng thứ tự XML của tài liệu, trả về ánh xạ <w:p> -> tiền tố ('1.', 'I.', 'a)', '-'...).
    Nhờ tạo 1 lần duy nhất cho toàn file (khóa trực tiếp bằng node XML lxml), mọi lượt đọc
    đều nhận cùng 1 kết quả và tuyệt đối không bị đánh mất số tự động Word!
    """
    num_el = None
    try:
        for rel in src_doc.part.rels.values():
            if rel.reltype.endswith("/numbering"):
                num_el = rel.target_part.element
                break
    except Exception:
        num_el = None

    if num_el is None:
        return {}

    VAL = qn("w:val")
    abstracts: Dict[str, Dict[int, Dict[str, Any]]] = {}
    for an in num_el.findall(qn("w:abstractNum")):
        aid = an.get(qn("w:abstractNumId"))
        if aid is None:
            continue
        lvls: Dict[int, Dict[str, Any]] = {}
        for lv in an.findall(qn("w:lvl")):
            il_s = lv.get(qn("w:ilvl"))
            if il_s is None or not il_s.isdigit():
                continue
            il = int(il_s)
            st_el = lv.find(qn("w:start"))
            nf_el = lv.find(qn("w:numFmt"))
            lt_el = lv.find(qn("w:lvlText"))
            lr_el = lv.find(qn("w:lvlRestart"))
            st_v = int(st_el.get(VAL)) if (st_el is not None and (st_el.get(VAL) or "").lstrip("-").isdigit()) else 1
            lr_v = int(lr_el.get(VAL)) if (lr_el is not None and (lr_el.get(VAL) or "").isdigit()) else il
            lvls[il] = {
                "start": st_v,
                "numFmt": nf_el.get(VAL) if nf_el is not None else "decimal",
                "lvlText": lt_el.get(VAL) if lt_el is not None else f"%{il + 1}.",
                "lvlRestart": lr_v,
            }
        abstracts[aid] = lvls

    num_defs: Dict[str, Dict[int, Dict[str, Any]]] = {}
    for nm in num_el.findall(qn("w:num")):
        nid = nm.get(qn("w:numId"))
        aid_el = nm.find(qn("w:abstractNumId"))
        if nid is None or aid_el is None:
            continue
        aid = aid_el.get(VAL)
        base_lvls = {k: dict(v) for k, v in abstracts.get(aid, {}).items()}
        for ov in nm.findall(qn("w:lvlOverride")):
            il_s = ov.get(qn("w:ilvl"))
            if il_s is None or not il_s.isdigit():
                continue
            il = int(il_s)
            cur_d = base_lvls.get(il, {"start": 1, "numFmt": "decimal", "lvlText": f"%{il + 1}.", "lvlRestart": il})
            so_el = ov.find(qn("w:startOverride"))
            if so_el is not None and (so_el.get(VAL) or "").lstrip("-").isdigit():
                cur_d["start"] = int(so_el.get(VAL))
            ov_lv = ov.find(qn("w:lvl"))
            if ov_lv is not None:
                st_el = ov_lv.find(qn("w:start"))
                nf_el = ov_lv.find(qn("w:numFmt"))
                lt_el = ov_lv.find(qn("w:lvlText"))
                if st_el is not None and (st_el.get(VAL) or "").lstrip("-").isdigit():
                    cur_d["start"] = int(st_el.get(VAL))
                if nf_el is not None and nf_el.get(VAL):
                    cur_d["numFmt"] = nf_el.get(VAL)
                if lt_el is not None and lt_el.get(VAL) is not None:
                    cur_d["lvlText"] = lt_el.get(VAL)
            base_lvls[il] = cur_d
        num_defs[nid] = base_lvls

    # Ánh xạ styleId -> (numId, ilvl) để bắt cả trường hợp đánh số gán qua Paragraph Style
    style_num: Dict[str, Tuple[str, int]] = {}
    try:
        styles_el = src_doc.styles.element
        for st_el in styles_el.findall(qn("w:style")):
            sid = st_el.get(qn("w:styleId"))
            spPr = st_el.find(qn("w:pPr"))
            if sid and spPr is not None:
                np = spPr.find(qn("w:numPr"))
                if np is not None:
                    nid_el = np.find(qn("w:numId"))
                    il_el = np.find(qn("w:ilvl"))
                    if nid_el is not None and nid_el.get(VAL):
                        il_v = int(il_el.get(VAL)) if (il_el is not None and (il_el.get(VAL) or "").isdigit()) else 0
                        style_num[sid] = (nid_el.get(VAL), il_v)
    except Exception:
        pass

    counters: Dict[str, Dict[int, int]] = {}
    prefix_map: Dict[Any, str] = {}

    for p_el in src_doc.element.body.iter(qn("w:p")):
        pPr = p_el.find(qn("w:pPr"))
        if pPr is None:
            continue
        nid, ilvl = None, 0
        np = pPr.find(qn("w:numPr"))
        if np is not None:
            nid_el = np.find(qn("w:numId"))
            il_el = np.find(qn("w:ilvl"))
            if nid_el is not None and nid_el.get(VAL):
                nid = nid_el.get(VAL)
                if il_el is not None and (il_el.get(VAL) or "").isdigit():
                    ilvl = int(il_el.get(VAL))
        if nid is None:
            ps_el = pPr.find(qn("w:pStyle"))
            if ps_el is not None and ps_el.get(VAL) in style_num:
                nid, ilvl = style_num[ps_el.get(VAL)]
        if not nid or nid == "0" or nid not in num_defs:
            continue

        # Bỏ qua đoạn trống hoàn toàn
        p_txt = "".join(t.text for t in p_el.iter(qn("w:t")) if t.text).strip()
        if not p_txt:
            continue

        lvls = num_defs[nid]
        lvl_cfg = lvls.get(ilvl) or lvls.get(0)
        if not lvl_cfg:
            continue

        nf = lvl_cfg["numFmt"]
        lt = lvl_cfg["lvlText"] or ""
        if nf == "none":
            continue
        if nf == "bullet":
            lt_s = lt.strip()
            if lt_s in ("-", "+", "*"):
                prefix_map[p_el] = lt_s
            else:
                prefix_map[p_el] = "+" if ilvl >= 1 else "-"
            continue

        c_map = counters.setdefault(nid, {})
        if ilvl not in c_map:
            c_map[ilvl] = lvl_cfg["start"]
        else:
            c_map[ilvl] += 1

        # Reset các cấp sâu hơn khi cấp cha tăng
        for deeper in list(c_map.keys()):
            if deeper > ilvl:
                d_cfg = lvls.get(deeper, {})
                if d_cfg.get("lvlRestart", deeper) != 0:
                    del c_map[deeper]

        def _repl_pct(m):
            ref_i = int(m.group(1)) - 1
            ref_cfg = lvls.get(ref_i, lvl_cfg)
            ref_val = c_map.get(ref_i, ref_cfg["start"])
            return _format_num_value(ref_val, ref_cfg["numFmt"])

        rendered = re.sub(r"%(\d+)", _repl_pct, lt).strip()
        if rendered:
            prefix_map[p_el] = rendered

    return prefix_map


def _extract_lines_from_p_xml(p_el, src_doc: Document, num_prefix_map: Optional[Dict[Any, str]] = None) -> List[Dict[str, Any]]:
    """
    Đọc trực tiếp XML <w:p>, tôn trọng đánh số tự động (<w:numPr>), ngắt dòng mềm Shift+Enter (<w:br/>), Tab (<w:tab/>),
    đậm/nghiêng từ run, style & tên font ('Times New Roman Bold'), giữ nguyên hình ảnh/sơ đồ/công thức.
    """
    para = Paragraph(p_el, src_doc)
    segments: List[List[Tuple[str, bool, bool]]] = [[]]
    drawings: List[Any] = []
    has_page_break = False

    # Kiểm tra pageBreakBefore ở pPr
    pPr = p_el.find(qn("w:pPr"))
    if pPr is not None and pPr.find(qn("w:pageBreakBefore")) is not None:
        has_page_break = True
    if pPr is not None and pPr.find(qn("w:sectPr")) is not None:
        has_page_break = True

    for child in p_el.iterchildren():
        ctag = child.tag.split("}")[-1]
        if ctag in ("oMath", "oMathPara"):
            drawings.append(child)
        elif ctag == "r":
            run = None
            for r_obj in para.runs:
                if r_obj._r is child:
                    run = r_obj
                    break
            f_name = _get_effective_run_font(run, para) if run else ""
            r_bold, r_italic = _get_effective_run_bi(run, para, f_name) if run else (False, False)

            for rchild in child.iterchildren():
                rctag = rchild.tag.split("}")[-1]
                if rctag == "t" and rchild.text:
                    fixed = fix_tcvn3(rchild.text, f_name)
                    segments[-1].append((fixed, r_bold, r_italic))
                elif rctag == "tab":
                    segments[-1].append((" ", r_bold, r_italic))
                elif rctag == "br":
                    br_type = rchild.get(qn("w:type"))
                    if br_type == "page":
                        has_page_break = True
                    else:
                        segments.append([])
                elif rctag in ("drawing", "pict", "object"):
                    drawings.append(rchild)
        elif ctag == "hyperlink":
            for sub_r in child.findall(qn("w:r")):
                txt_parts = [t.text for t in sub_r.findall(qn("w:t")) if t.text]
                if txt_parts:
                    segments[-1].append((fix_tcvn3("".join(txt_parts)), False, False))

    # Gắn tiền tố đánh số tự động Word (<w:numPr>) vào đầu đoạn đầu tiên nếu văn bản chưa tự chứa tiền tố đó
    if num_prefix_map:
        num_pref = num_prefix_map.get(p_el)
        if num_pref and segments and segments[0]:
            first_raw = "".join(x[0] for x in segments[0]).lstrip()
            if first_raw and not first_raw.startswith(num_pref):
                # Tránh lặp nếu văn bản đã có dạng tương đương (vd '1.' vs '1)')
                already_num = (
                    (num_pref.rstrip(".)").isdigit() and bool(re.match(r"^\d+[\.\-\)]\s*", first_raw)))
                    or (num_pref in ("-", "+", "*") and first_raw[0] in ("-", "+", "*", "–", "—"))
                    or (bool(re.fullmatch(r"[IVX]+\.", num_pref)) and bool(re.match(r"^[IVX]+\.\s*", first_raw)))
                )
                if not already_num:
                    fb0 = next((b for t0, b, _ in segments[0] if t0.strip()), False)
                    fi0 = next((it0 for t0, _, it0 in segments[0] if t0.strip()), False)
                    segments[0].insert(0, (num_pref + " ", fb0, fi0))

    orig_center = (para.alignment == WD_ALIGN_PARAGRAPH.CENTER)
    items: List[Dict[str, Any]] = []
    for idx, seg in enumerate(segments):
        raw_txt = "".join(x[0] for x in seg)
        raw_trim = raw_txt.strip()
        att_drawings = drawings if idx == len(segments) - 1 else []

        # Tách đoạn dòng chấm viết tay dài nhiều dòng (vd 350 dấu '…' dưới '* Mạnh:', '* Yếu:') thành các dòng chấm chuẩn 118 ký tự
        if raw_trim and _is_dot_leader_only(raw_trim):
            approx_dots = raw_trim.count("…") * 3 + raw_trim.count(".") + raw_trim.count("_")
            if approx_dots >= 165:
                n_dot_lines = min(4, max(2, round(approx_dots / 250)))
                for dl_i in range(n_dot_lines):
                    items.append({
                        "type": "para",
                        "text": "." * 118,
                        "bold": False,
                        "italic": False,
                        "kind": "full_dot_line",
                        "drawings": att_drawings if dl_i == n_dot_lines - 1 else [],
                        "has_page_break": has_page_break and idx == 0 and dl_i == 0,
                        "orig_center": False,
                    })
                continue

        cleaned = normalize_punctuation_and_spaces(raw_txt)
        if not cleaned and not att_drawings:
            continue
        non_ws = [(t, b, it) for (t, b, it) in seg if t.strip()]
        total_chars = sum(len(t.strip()) for t, _, _ in non_ws)
        bold_chars = sum(len(t.strip()) for t, b, _ in non_ws if b)
        ital_chars = sum(len(t.strip()) for t, _, it in non_ws if it)
        items.append({
            "type": "para",
            "text": cleaned,
            "bold": total_chars > 0 and (bold_chars / total_chars) >= 0.5,
            "italic": total_chars > 0 and (ital_chars / total_chars) >= 0.5,
            "kind": _classify_line(cleaned),
            "drawings": att_drawings,
            "has_page_break": has_page_break and idx == 0,
            "orig_center": orig_center,
        })

    if not items and drawings:
        items.append({
            "type": "para",
            "text": "",
            "bold": False,
            "italic": False,
            "kind": "drawing_only",
            "drawings": drawings,
            "has_page_break": has_page_break,
        })
    return items


def _extract_textbox_strings(el, src_doc: Document, num_prefix_map: Optional[Dict[int, str]] = None) -> List[str]:
    """Đọc văn bản bên trong các TextBox (<w:txbxContent>) nếu trang bìa/phê duyệt gốc vẽ bằng khung."""
    lines = []
    for txbx in el.iter(qn("w:txbxContent")):
        for p_el in txbx.findall(qn("w:p")):
            for it in _extract_lines_from_p_xml(p_el, src_doc, num_prefix_map=num_prefix_map):
                if it["text"]:
                    lines.append(it["text"])
    return lines


def _is_body_start_text(text: str) -> bool:
    if not text:
        return False
    return bool(
        _match_top_part(text)
        or re.match(r"^Buổi\s+\d+\b", text, re.IGNORECASE)
        or re.match(r"^Ý\s*ĐỊNH\s*(?:HUẤN\s*LUYỆN|THÔNG\s*QUA|KIỂM\s*TRA)\b", text, re.IGNORECASE)
        or re.match(r"^I\.\s*(?:MỤC\s*ĐÍCH|TÌNH\s*HUỐNG\s*CHUNG|THỦ\s*TỤC\s*THAO\s*TRƯỜNG|NỘI\s*DUNG|PHỔ\s*BIẾN)", text, re.IGNORECASE)
    )


def _is_approval_marker_text(text: str) -> bool:
    if not text:
        return False
    return bool(
        re.match(r"^PHÊ\s*DUYỆT\b", text, re.IGNORECASE)
        or re.match(r"^CỦA\s+(?:TIỂU\s*ĐOÀN|ĐẠI\s*ĐỘI|LỮ\s*ĐOÀN|TRUNG\s*ĐOÀN|PHÓ)\b", text, re.IGNORECASE)
        or re.match(r"^1\.\s*Phê\s*duyệt\s*(?:giáo\s*án|kế\s*hoạch)\b", text, re.IGNORECASE)
        or re.match(r"^2\.\s*Địa\s*điểm\s*phê\s*duyệt\b", text, re.IGNORECASE)
    )


def _is_cover_marker_text(text: str) -> bool:
    if not text:
        return False
    return bool(
        re.fullmatch(r"GIÁO\s*ÁN", text, re.IGNORECASE)
        or re.fullmatch(r"KẾ\s*HOẠCH", text, re.IGNORECASE)
        or re.match(r"^GIÁO\s*ÁN\s+HUẤN\s*LUYỆN\b", text, re.IGNORECASE)
        or re.match(r"^THÔNG\s*QUA\s*GIÁO\s*ÁN\b", text, re.IGNORECASE)
    )


def _partition_document_zones(src_doc: Document, num_prefix_map: Optional[Dict[int, str]] = None) -> Tuple[List[Any], List[Any], List[Any], List[str], List[str]]:
    """
    Phân vùng chính xác các phần tử cấp 1 của body (<w:p>, <w:tbl>) thành:
      (cover_xml_els, approval_xml_els, body_xml_els, cover_texts, approval_texts)
    Đảm bảo trang bìa & trang phê duyệt có sẵn KHÔNG BAO GIỜ bị trộn nhầm vào Phần một!
    """
    children = [c for c in src_doc.element.body.iterchildren() if c.tag.split("}")[-1] in ("p", "tbl")]
    if not children:
        return [], [], [], [], []

    el_texts: List[List[str]] = []
    for c in children:
        tag = c.tag.split("}")[-1]
        txts: List[str] = []
        if tag == "p":
            for it in _extract_lines_from_p_xml(c, src_doc, num_prefix_map=num_prefix_map):
                if it["text"]:
                    txts.append(it["text"])
            txts.extend(_extract_textbox_strings(c, src_doc, num_prefix_map=num_prefix_map))
        elif tag == "tbl":
            for p_el in c.iter(qn("w:p")):
                for it in _extract_lines_from_p_xml(p_el, src_doc, num_prefix_map=num_prefix_map):
                    if it["text"]:
                        txts.append(it["text"])
        el_texts.append(txts)

    # Tìm vị trí bắt đầu Nội dung chính (Phần một / Buổi 1 / I. MỤC ĐÍCH...)
    body_start_idx = None
    for i, txts in enumerate(el_texts):
        if any(_is_body_start_text(t) for t in txts):
            body_start_idx = i
            break

    # Nếu không tìm thấy tiêu đề Phần một/I. MỤC ĐÍCH (vd file nháp chỉ có đoạn văn hoặc bảng Phần 2)
    if body_start_idx is None:
        # Kiểm tra xem file có chỉ chứa Bìa/Phê duyệt ở đầu rồi đến bảng không
        appr_only_idx = None
        for i, txts in enumerate(el_texts[:40]):
            if any(_is_approval_marker_text(t) for t in txts):
                appr_only_idx = i
                break
        if appr_only_idx is None:
            return [], [], children, [], []
        body_start_idx = len(children)

    pre_els = children[:body_start_idx]
    pre_txts = el_texts[:body_start_idx]
    body_els = children[body_start_idx:]

    if not pre_els:
        return [], [], body_els, [], []

    # Trong vùng trước body_start_idx, tìm ranh giới Trang Bìa và Trang Phê duyệt
    appr_start = None
    for i, txts in enumerate(pre_txts):
        if any(_is_approval_marker_text(t) for t in txts):
            # Lùi lại 1 dòng nếu dòng ngay trước là "Ngày ... tháng ... năm ..." của trang phê duyệt
            appr_start = i
            for back in range(max(0, i - 2), i):
                if any(re.match(r"^Ngày[\.\s\d]*tháng", t, re.IGNORECASE) for t in pre_txts[back]):
                    appr_start = back
                    break
            break

    if appr_start is not None:
        cover_els = pre_els[:appr_start]
        appr_els = pre_els[appr_start:]
        cover_flat = [t for sub in pre_txts[:appr_start] for t in sub]
        appr_flat = [t for sub in pre_txts[appr_start:] for t in sub]
        # Kiểm tra cover_els có thực sự có chữ không (bỏ đoạn rỗng thừa)
        if not cover_flat:
            cover_els = []
        return cover_els, appr_els, body_els, cover_flat, appr_flat

    # Không có Trang Phê duyệt, kiểm tra xem pre_els có phải Trang Bìa không
    pre_flat = [t for sub in pre_txts for t in sub]
    has_cover = any(_is_cover_marker_text(t) for t in pre_flat) or any(
        re.match(r"^(?:TIỂU\s*ĐOÀN|ĐẠI\s*ĐỘI|LỮ\s*ĐOÀN|TRUNG\s*ĐỘI|BTL)\b", t, re.IGNORECASE) for t in pre_flat[:5]
    )
    if has_cover:
        return pre_els, [], body_els, pre_flat, []

    # Nếu chỉ là vài dòng ghi chú/tiêu đề lẻ trước Phần một thì gộp vào body để không mất chữ nào
    return [], [], children, [], []


_RANK_RE = re.compile(
    r"\b(Thiếu\s*úy|Trung\s*úy|Thượng\s*úy|Đại\s*úy|Thiếu\s*tá|Trung\s*tá|Thượng\s*tá|Đại\s*tá|"
    r"Hạ\s*sĩ|Trung\s*sĩ|Thượng\s*sĩ|Chuẩn\s*úy)\b",
    re.IGNORECASE,
)

_ROLE_LINE_RE = re.compile(
    r"^(TRUNG\s*ĐỘI\s*TRƯỞNG|PHÓ\s*ĐẠI\s*ĐỘI\s*TRƯỞNG|ĐẠI\s*ĐỘI\s*TRƯỞNG|"
    r"PHÓ\s*TIỂU\s*ĐOÀN\s*TRƯỞNG|TIỂU\s*ĐOÀN\s*TRƯỞNG|TRỢ\s*LÝ\s*[A-ZĐÁÀẢÃẠĂẮẰẲẴẶÂẤẦẨẪẬÉÈẺẼẸÊẾỀỂỄỆÍÌỈĨỊÓÒỎÕỌÔỐỒỔỖỘƠỚỜỞỠỢÚÙỦŨỤƯỨỪỬỮỰÝỲỶỸỴ\s]+|"
    r"CHÍNH\s*TRỊ\s*VIÊN(?:\s*PHÓ)?)$"
)


def _clean_extracted_val(val: str) -> str:
    v = val.strip()
    if _is_dot_leader_only(v):
        return ""
    return v


def _extract_doc_metadata(
    cover_texts: List[str],
    appr_texts: List[str],
    profile: Dict[str, Any],
    fallback_title: str,
) -> Dict[str, str]:
    """
    Trích xuất thông minh thông tin thật từ Trang Bìa & Trang Phê duyệt gốc (nếu có)
    để khi chuẩn hóa Bìa / Phê duyệt tuyệt đối KHÔNG làm mất tên đơn vị, tên bài, cấp bậc, họ tên cán bộ!
    """
    meta = {
        "unit_upper": "",
        "unit_maker": "",
        "de_muc": "",
        "bai": "",
        "demuc_bai": "",
        "mon_hoc": "",
        "chuyen_nganh": "",
        "muc": "",
        "noi_dung_kh": "",
        "maker_role": "",
        "maker_name": "",
        "approver_role": "",
        "approver_name": "",
        "cua": "",
        "tq_dia_diem": "",
        "tq_thoi_gian": "",
        "pd_dia_diem": "",
        "pd_thoi_gian": "",
        "approval_date": "",
    }

    # 1. Quét Trang Bìa gốc
    unit_candidates = []
    for idx, line in enumerate(cover_texts):
        if idx < 5 and re.match(r"^(?:BTL|SƯ\s*ĐOÀN|LỮ\s*ĐOÀN|TRUNG\s*ĐOÀN|TIỂU\s*ĐOÀN|ĐẠI\s*ĐỘI|TRUNG\s*ĐỘI)\b", line, re.IGNORECASE):
            if not re.search(r"TRƯỞNG|VIÊN|TRỢ\s*LÝ", line, re.IGNORECASE):
                unit_candidates.append(line.strip())
                continue
        m_dmb = re.match(r"^Đề\s*mục\s*\(\s*Bài\s*\)\s*:\s*(.+)$", line, re.IGNORECASE)
        if m_dmb:
            meta["demuc_bai"] = _clean_extracted_val(m_dmb.group(1))
            continue
        m_dm = re.match(r"^Đề\s*mục\s*:\s*(.+)$", line, re.IGNORECASE)
        if m_dm:
            meta["de_muc"] = _clean_extracted_val(m_dm.group(1))
            continue
        m_b = re.match(r"^Bài(?:\s*\(Chuyên\s*đề\))?\s*:\s*(.+)$", line, re.IGNORECASE)
        if m_b:
            meta["bai"] = _clean_extracted_val(m_b.group(1))
            continue
        m_mh = re.match(r"^Môn\s*học\s*:\s*(.+)$", line, re.IGNORECASE)
        if m_mh:
            meta["mon_hoc"] = _clean_extracted_val(m_mh.group(1))
            continue
        m_cn = re.match(r"^CHUYÊN\s*NGÀNH\s*:?\s*(.+)$", line, re.IGNORECASE)
        if m_cn and "HUẤN LUYỆN" not in line.upper():
            meta["chuyen_nganh"] = _clean_extracted_val(m_cn.group(1))
            continue
        m_muc = re.match(r"^Mục\s*:\s*(.+)$", line, re.IGNORECASE)
        if m_muc:
            meta["muc"] = _clean_extracted_val(m_muc.group(1))
            continue
        m_nd = re.match(r"^Nội\s*dung\s*:\s*(.+)$", line, re.IGNORECASE)
        if m_nd:
            meta["noi_dung_kh"] = _clean_extracted_val(m_nd.group(1))
            continue

        clean_role = re.sub(r"^VD\s*:\s*", "", line).strip()
        if _ROLE_LINE_RE.match(clean_role):
            meta["maker_role"] = clean_role
            continue
        if idx >= len(cover_texts) - 4 and _RANK_RE.search(line) and "Của:" not in line:
            meta["maker_name"] = re.sub(r"^(?:Cấp\s*bậc,?\s*họ\s*tên|VD)\s*:\s*", "", line, flags=re.IGNORECASE).strip()

    if len(unit_candidates) >= 2:
        meta["unit_upper"], meta["unit_maker"] = unit_candidates[0], unit_candidates[1]
    elif len(unit_candidates) == 1:
        meta["unit_maker"] = unit_candidates[0]

    # 2. Quét Trang Phê duyệt gốc
    in_2a, in_2b = False, False
    for idx, line in enumerate(appr_texts):
        if idx <= 3 and re.match(r"^Ngày[\.\s\d]*tháng", line, re.IGNORECASE):
            d_res = format_aligned_date_line("Ngày phê duyệt: " + line)
            if d_res:
                meta["approval_date"] = d_res[1]
            continue
        m_cua_role = re.match(r"^CỦA\s+(.+)$", line, re.IGNORECASE)
        if m_cua_role:
            val = _clean_extracted_val(m_cua_role.group(1))
            if val:
                meta["approver_role"] = val.upper()
            continue
        if not meta["demuc_bai"]:
            m_dmb = re.match(r"^Đề\s*mục\s*\(\s*Bài\s*\)\s*:\s*(.+)$", line, re.IGNORECASE)
            if m_dmb:
                meta["demuc_bai"] = _clean_extracted_val(m_dmb.group(1))
        if not meta["de_muc"]:
            m_dm = re.match(r"^Đề\s*mục\s*:\s*(.+)$", line, re.IGNORECASE)
            if m_dm:
                meta["de_muc"] = _clean_extracted_val(m_dm.group(1))
        if not meta["bai"]:
            m_b = re.match(r"^Bài\s*:\s*(.+)$", line, re.IGNORECASE)
            if m_b:
                meta["bai"] = _clean_extracted_val(m_b.group(1))
        if not meta["muc"]:
            m_muc = re.match(r"^Mục\s*:\s*(.+)$", line, re.IGNORECASE)
            if m_muc:
                meta["muc"] = _clean_extracted_val(m_muc.group(1))
        m_cua = re.match(r"^Của\s*:\s*(.+)$", line, re.IGNORECASE)
        if m_cua:
            meta["cua"] = _clean_extracted_val(m_cua.group(1))
            continue

        if re.match(r"^a[\)\.]\s*Thông\s*qua", line, re.IGNORECASE):
            in_2a, in_2b = True, False
            continue
        if re.match(r"^b[\)\.]\s*Phê\s*duyệt", line, re.IGNORECASE):
            in_2a, in_2b = False, True
            continue
        if re.match(r"^3\.\s*Nội\s*dung", line, re.IGNORECASE):
            in_2a, in_2b = False, False
            continue
        if in_2a:
            m_dd = re.match(r"^Địa\s*điểm\s*:\s*(.+)$", line, re.IGNORECASE)
            if m_dd and "ghi địa điểm" not in m_dd.group(1).lower():
                meta["tq_dia_diem"] = _clean_extracted_val(m_dd.group(1))
            m_tg = re.match(r"^Thời\s*gian\s*:\s*(.+)$", line, re.IGNORECASE)
            if m_tg and "ghi thời gian" not in m_tg.group(1).lower():
                meta["tq_thoi_gian"] = _clean_extracted_val(m_tg.group(1))
        elif in_2b:
            m_dd = re.match(r"^Địa\s*điểm\s*:\s*(.+)$", line, re.IGNORECASE)
            if m_dd and "ghi địa điểm" not in m_dd.group(1).lower():
                meta["pd_dia_diem"] = _clean_extracted_val(m_dd.group(1))
            m_tg = re.match(r"^Thời\s*gian\s*:\s*(.+)$", line, re.IGNORECASE)
            if m_tg and "ghi thời gian" not in m_tg.group(1).lower():
                meta["pd_thoi_gian"] = _clean_extracted_val(m_tg.group(1))

        if idx >= len(appr_texts) - 4 and _RANK_RE.search(line) and "Của:" not in line:
            meta["approver_name"] = line.strip()

    # Làm sạch tên bài fallback từ tên file (loại bỏ hậu tố _ChuanHoa_... nếu chuẩn hóa lại nhiều lần)
    clean_fb = re.sub(r"(?:_ChuanHoa_[A-Z0-9_]+|_\d+)$", "", fallback_title, flags=re.IGNORECASE).strip(" _-")
    meta["fallback_title"] = clean_fb or "............................................"
    return meta


# ============================================================================
# 5. KHỐI 1: TRANG BÌA (MẪU 1A) & KHỐI 2: TRANG PHÊ DUYỆT (CV 1035/BTM-QH)
# ============================================================================

def _build_cover_page(doc: Document, profile: Dict[str, Any], meta: Dict[str, str], page_cfg: Dict[str, Any]):
    """Dựng Trang Bìa chuẩn Mẫu 1a Lữ đoàn 96 đúng riêng từng dạng trong 11 dạng giáo án (nằm gọn trong 1 trang A4)."""
    rules = get_profile_rules(profile)
    u_upper = meta["unit_upper"] or profile["unit_upper"]
    u_maker = meta["unit_maker"] or profile["unit_maker"]
    m_role = meta["maker_role"] or profile["maker_role"]
    m_name = meta["maker_name"] or ".............................."
    c_style = profile.get("cover_style", "demuc_ngoac_bai")
    doc_type = profile.get("cover_doc_type", "GIÁO ÁN")

    # Dạng I–IV: dòng 1 (Đơn vị cấp trên) IN ĐẬM; Dạng V–XI: dòng 1 CHỮ THƯỜNG, dòng 2 IN ĐẬM gạch chân!
    _add_p(doc, u_upper.upper(), page_cfg, bold=bool(rules["cover_unit_upper_bold"]),
           align=WD_ALIGN_PARAGRAPH.CENTER, no_orphan=False)
    _add_p(doc, u_maker.upper(), page_cfg, bold=True, underline=True,
           align=WD_ALIGN_PARAGRAPH.CENTER, no_orphan=False)

    _add_blank_enters(doc, 9, page_cfg)

    _add_p(doc, doc_type, page_cfg, bold=True, align=WD_ALIGN_PARAGRAPH.CENTER, size_pt=14.0, no_orphan=False)
    _add_p(doc, profile["cover_title"], page_cfg, bold=True, align=WD_ALIGN_PARAGRAPH.CENTER, size_pt=14.0, no_orphan=False)

    extra_lines = 0
    fb = meta["fallback_title"]
    dots_short = "............................................"

    if c_style == "demuc_bai":
        dm = meta["de_muc"] or dots_short
        bai = meta["bai"] or meta["demuc_bai"] or fb
        _add_p(doc, f"Đề mục: {dm}", page_cfg, bold=True, align=WD_ALIGN_PARAGRAPH.CENTER, no_orphan=False)
        _add_p(doc, f"Bài: {bai}", page_cfg, bold=True, align=WD_ALIGN_PARAGRAPH.CENTER, no_orphan=False)
        extra_lines = 2
    elif c_style == "demuc_ngoac_bai":
        dmb = meta["demuc_bai"] or meta["bai"] or meta["de_muc"] or fb
        _add_p(doc, f"Đề mục (Bài): {dmb}", page_cfg, bold=True, align=WD_ALIGN_PARAGRAPH.CENTER, no_orphan=False)
        extra_lines = 1
    elif c_style == "chuyennganh_muc":
        cn = meta["chuyen_nganh"] or "..."
        muc = meta["muc"] or meta["bai"] or fb
        _add_p(doc, f"CHUYÊN NGÀNH {cn}".upper(), page_cfg, bold=True, align=WD_ALIGN_PARAGRAPH.CENTER, no_orphan=False)
        _add_p(doc, f"MỤC: {muc}", page_cfg, bold=True, align=WD_ALIGN_PARAGRAPH.CENTER, no_orphan=False)
        extra_lines = 2
    elif c_style == "monhoc_bai":
        mh = meta["mon_hoc"] or dots_short
        bai = meta["bai"] or meta["demuc_bai"] or fb
        val_b = bool(rules.get("cover_monhoc_val_bold", False))
        _add_p_mixed(doc, [("Môn học: ", True, False), (mh, val_b, False)], page_cfg,
                     align=WD_ALIGN_PARAGRAPH.CENTER, no_orphan=False)
        _add_p_mixed(doc, [("Bài (Chuyên đề): ", True, False), (bai, val_b, False)], page_cfg,
                     align=WD_ALIGN_PARAGRAPH.CENTER, no_orphan=False)
        extra_lines = 2
    elif c_style == "khtqga":
        nd = meta["noi_dung_kh"] or "HUẤN LUYỆN ...................."
        bai = meta["bai"] or meta["demuc_bai"] or fb
        _add_p(doc, f"NỘI DUNG: {nd}", page_cfg, bold=False, align=WD_ALIGN_PARAGRAPH.CENTER, no_orphan=False)
        _add_p(doc, f"Bài: {bai}", page_cfg, bold=True, align=WD_ALIGN_PARAGRAPH.CENTER, no_orphan=False)
        extra_lines = 2
    elif c_style in ("bai_optional", "demuc_bai_optional"):
        if meta["de_muc"]:
            _add_p(doc, f"Đề mục: {meta['de_muc']}", page_cfg, bold=True, align=WD_ALIGN_PARAGRAPH.CENTER, no_orphan=False)
            extra_lines += 1
        if meta["bai"] or meta["demuc_bai"]:
            _add_p(doc, f"Bài: {meta['bai'] or meta['demuc_bai']}", page_cfg, bold=True, align=WD_ALIGN_PARAGRAPH.CENTER, no_orphan=False)
            extra_lines += 1
    elif c_style == "ktt":
        extra_lines = 0

    bottom_blanks = max(6, 12 - extra_lines)
    _add_blank_enters(doc, bottom_blanks, page_cfg)

    if c_style == "khtqga" and not meta["maker_name"]:
        _add_p(doc, "Ngày ..... tháng ..... năm 202...", page_cfg, bold=True, align=WD_ALIGN_PARAGRAPH.CENTER, no_orphan=False)
    else:
        _add_p(doc, m_role.upper(), page_cfg, bold=True, align=WD_ALIGN_PARAGRAPH.CENTER, no_orphan=False)
        _add_p(doc, m_name, page_cfg, bold=True, align=WD_ALIGN_PARAGRAPH.CENTER, no_orphan=False)


def _build_approval_page(doc: Document, profile: Dict[str, Any], meta: Dict[str, str],
                         page_cfg: Dict[str, Any], page_break: bool = True):
    """
    Dựng Trang Phê duyệt chuẩn Công văn số 1035/BTM-QH ngày 30/5/2019 riêng cho từng dạng trong 11 dạng:
      - Dạng X (KHTQGA): '1. Phê duyệt kế hoạch:', mục 2 chỉ có 'Tại: ...' (không 2a/2b), mục 3 có 04 dòng chấm trực tiếp (không 3a/3b), mục 4 có 03 dòng chấm.
      - Các dạng I–IX, XI: đủ 2a/2b (gồm Địa điểm, Thời gian, Ngày... ở 2b), đúng 04 dòng ở 3a, 04 dòng ở 3b, 03 dòng ở 4. Kết luận,
        và phân biệt chính xác Đề mục/Bài (I, V, VI), chỉ Bài (II), Đề mục (Bài) in đậm nghiêng (III), Đề mục (Bài) in đậm (IV), Mục/Bài (VII, VIII), chỉ Đề mục (IX), Kiểm tra tuần (XI).
      - Cân đối chặt chẽ nằm vừa khít trong đúng 01 trang A4.
    """
    rules = get_profile_rules(profile)
    appr_style = rules["approval_style"]
    fi = page_cfg["first_line_cm"]
    approver = (meta["approver_role"] or profile["approver"]).upper()
    appr_date = meta["approval_date"] or "Ngày ..... tháng ..... năm 202..."
    is_kh = (appr_style == "khtqga")

    _add_p(doc, appr_date, page_cfg, italic=True, align=WD_ALIGN_PARAGRAPH.CENTER,
           page_break_before=page_break, no_orphan=False)
    _add_p(doc, "PHÊ DUYỆT", page_cfg, bold=True, align=WD_ALIGN_PARAGRAPH.CENTER, no_orphan=False)
    _add_p(doc, f"CỦA {approver}", page_cfg, bold=True, underline=True, align=WD_ALIGN_PARAGRAPH.CENTER, no_orphan=False)

    lbl_1 = "1. Phê duyệt kế hoạch:" if is_kh else "1. Phê duyệt giáo án:"
    _add_p(doc, lbl_1, page_cfg, bold=True, align=WD_ALIGN_PARAGRAPH.LEFT, first_line_cm=fi, no_orphan=False)

    appr_title = rules.get("approval_title") or profile["cover_title"]
    _add_p(doc, appr_title, page_cfg, bold=True, align=WD_ALIGN_PARAGRAPH.CENTER, no_orphan=False)

    fb = meta["fallback_title"]
    dots_wide = "........................................................................"

    if appr_style == "khtqga":
        nd_val = meta["noi_dung_kh"] or "Huấn luyện .........................................................."
        bai_val = meta["bai"] or meta["demuc_bai"] or fb
        _add_p(doc, f"Nội dung: {nd_val}", page_cfg, bold=False, align=WD_ALIGN_PARAGRAPH.LEFT, first_line_cm=fi, no_orphan=False)
        _add_p_mixed(doc, [("Bài: ", True, False), (bai_val, False, False)], page_cfg,
                     align=WD_ALIGN_PARAGRAPH.LEFT, first_line_cm=fi, no_orphan=False)
    elif appr_style == "muc_bai":
        muc_val = meta["muc"] or meta["mon_hoc"] or dots_wide
        bai_val = meta["bai"] or meta["demuc_bai"] or fb
        _add_p_mixed(doc, [("Mục: ", True, False), (muc_val, False, False)], page_cfg, align=WD_ALIGN_PARAGRAPH.LEFT, first_line_cm=fi, no_orphan=False)
        _add_p_mixed(doc, [("Bài: ", True, False), (bai_val, False, False)], page_cfg, align=WD_ALIGN_PARAGRAPH.LEFT, first_line_cm=fi, no_orphan=False)
    elif appr_style == "demuc_bai":
        dm_val = meta["de_muc"] or dots_wide
        bai_val = meta["bai"] or meta["demuc_bai"] or fb
        _add_p_mixed(doc, [("Đề mục: ", True, False), (dm_val, False, False)], page_cfg, align=WD_ALIGN_PARAGRAPH.LEFT, first_line_cm=fi, no_orphan=False)
        _add_p_mixed(doc, [("Bài: ", True, False), (bai_val, False, False)], page_cfg, align=WD_ALIGN_PARAGRAPH.LEFT, first_line_cm=fi, no_orphan=False)
    elif appr_style == "demuc_only":
        dm_val = meta["de_muc"] or meta["demuc_bai"] or meta["bai"] or fb
        _add_p_mixed(doc, [("Đề mục: ", True, False), (dm_val, False, False)], page_cfg, align=WD_ALIGN_PARAGRAPH.LEFT, first_line_cm=fi, no_orphan=False)
    elif appr_style == "bai_only":
        bai_val = meta["bai"] or meta["demuc_bai"] or fb
        _add_p_mixed(doc, [("Bài: ", True, False), (bai_val, False, False)], page_cfg, align=WD_ALIGN_PARAGRAPH.LEFT, first_line_cm=fi, no_orphan=False)
    elif appr_style == "demuc_ngoac_bai_bi":
        dmb_val = meta["demuc_bai"] or meta["bai"] or meta["de_muc"] or fb
        _add_p_mixed(doc, [("Đề mục (Bài): ", True, True), (dmb_val, False, False)], page_cfg, align=WD_ALIGN_PARAGRAPH.LEFT, first_line_cm=fi, no_orphan=False)
    elif appr_style == "ktt":
        _add_p(doc, "Kiểm tra tuần ..... tháng .....", page_cfg, bold=True, align=WD_ALIGN_PARAGRAPH.CENTER, no_orphan=False)
    else:
        dmb_val = meta["demuc_bai"] or meta["bai"] or meta["de_muc"] or fb
        _add_p_mixed(doc, [("Đề mục (Bài): ", True, False), (dmb_val, False, False)], page_cfg, align=WD_ALIGN_PARAGRAPH.LEFT, first_line_cm=fi, no_orphan=False)

    cua_default = (
        f"{meta['maker_name']} - {meta['maker_role'].title()}"
        if (meta["maker_name"] and meta["maker_role"])
        else (meta["maker_name"] or "..............................................................................")
    )
    cua_val = meta["cua"] or cua_default
    _add_p(doc, f"Của: {cua_val}", page_cfg, bold=False, align=WD_ALIGN_PARAGRAPH.LEFT, first_line_cm=fi, no_orphan=False)

    dot_line = "." * 118  # Phủ kín đúng chiều rộng vùng in 16.0 cm trên 1 dòng chuẩn CV 1035/BTM-QH

    if is_kh:
        # Mẫu đặc thù Dạng X (Kế hoạch thông qua giáo án): không có 2a/2b và không có 3a/3b
        _add_p(doc, "2. Địa điểm phê duyệt", page_cfg, bold=True, align=WD_ALIGN_PARAGRAPH.LEFT, first_line_cm=fi, no_orphan=False)
        tai_dd = meta["pd_dia_diem"] or meta["tq_dia_diem"] or "................................................................................"
        _add_p(doc, f"Tại: {tai_dd}", page_cfg, bold=False, align=WD_ALIGN_PARAGRAPH.LEFT, first_line_cm=fi, no_orphan=False)

        _add_p(doc, "3. Nội dung phê duyệt", page_cfg, bold=True, align=WD_ALIGN_PARAGRAPH.LEFT, first_line_cm=fi, no_orphan=False)
        for _ in range(4):
            _add_p(doc, dot_line, page_cfg, bold=False, align=WD_ALIGN_PARAGRAPH.LEFT, first_line_cm=0, no_orphan=False)

        _add_p(doc, "4. Kết luận", page_cfg, bold=True, align=WD_ALIGN_PARAGRAPH.LEFT, first_line_cm=fi, no_orphan=False)
        for _ in range(3):
            _add_p(doc, dot_line, page_cfg, bold=False, align=WD_ALIGN_PARAGRAPH.LEFT, first_line_cm=0, no_orphan=False)
    else:
        _add_p(doc, "2. Địa điểm phê duyệt", page_cfg, bold=True, align=WD_ALIGN_PARAGRAPH.LEFT, first_line_cm=fi, no_orphan=False)
        _add_p(doc, "a) Thông qua tại thực địa:", page_cfg, bold=False, align=WD_ALIGN_PARAGRAPH.LEFT, first_line_cm=fi, no_orphan=False)
        tq_dd = meta["tq_dia_diem"] or "............................................................................"
        tq_tg = meta["tq_thoi_gian"] or "Từ ..... đến ..... ngày ..... tháng ..... năm 202..."
        _add_p(doc, f"Địa điểm: {tq_dd}", page_cfg, bold=False, align=WD_ALIGN_PARAGRAPH.LEFT, first_line_cm=fi, no_orphan=False)
        _add_p(doc, f"Thời gian: {tq_tg}", page_cfg, bold=False, align=WD_ALIGN_PARAGRAPH.LEFT, first_line_cm=fi, no_orphan=False)

        _add_p(doc, "b) Phê duyệt tại:", page_cfg, bold=False, align=WD_ALIGN_PARAGRAPH.LEFT, first_line_cm=fi, no_orphan=False)
        pd_dd = meta["pd_dia_diem"] or "............................................................................"
        pd_tg = meta["pd_thoi_gian"] or "Từ ..... đến ....."
        _add_p(doc, f"Địa điểm: {pd_dd}", page_cfg, bold=False, align=WD_ALIGN_PARAGRAPH.LEFT, first_line_cm=fi, no_orphan=False)
        _add_p(doc, f"Thời gian: {pd_tg}", page_cfg, bold=False, align=WD_ALIGN_PARAGRAPH.LEFT, first_line_cm=fi, no_orphan=False)
        _add_p(doc, "Ngày ..... tháng ..... năm 202...", page_cfg, bold=False, align=WD_ALIGN_PARAGRAPH.LEFT, first_line_cm=fi, no_orphan=False)

        _add_p(doc, "3. Nội dung phê duyệt", page_cfg, bold=True, align=WD_ALIGN_PARAGRAPH.LEFT, first_line_cm=fi, no_orphan=False)
        _add_p(doc, "a) Phần nội dung của giáo án:", page_cfg, bold=False, align=WD_ALIGN_PARAGRAPH.LEFT, first_line_cm=fi, no_orphan=False)
        for _ in range(4):
            _add_p(doc, dot_line, page_cfg, bold=False, align=WD_ALIGN_PARAGRAPH.LEFT, first_line_cm=0, no_orphan=False)

        _add_p(doc, "b) Phần thực hành huấn luyện:", page_cfg, bold=False, align=WD_ALIGN_PARAGRAPH.LEFT, first_line_cm=fi, no_orphan=False)
        for _ in range(4):
            _add_p(doc, dot_line, page_cfg, bold=False, align=WD_ALIGN_PARAGRAPH.LEFT, first_line_cm=0, no_orphan=False)

        _add_p(doc, "4. Kết luận", page_cfg, bold=True, align=WD_ALIGN_PARAGRAPH.LEFT, first_line_cm=fi, no_orphan=False)
        for _ in range(3):
            _add_p(doc, dot_line, page_cfg, bold=False, align=WD_ALIGN_PARAGRAPH.LEFT, first_line_cm=0, no_orphan=False)

    # Khối ký tên người phê duyệt căn giữa ở nửa bên phải trang (left_indent = 7.5 cm)
    _add_p(doc, approver, page_cfg, bold=True, align=WD_ALIGN_PARAGRAPH.CENTER, left_indent_cm=7.5, no_orphan=False)
    _add_p(doc, "(Ký tên)", page_cfg, italic=True, align=WD_ALIGN_PARAGRAPH.CENTER, left_indent_cm=7.5, no_orphan=False)
    _add_blank_enters(doc, 2, page_cfg)
    appr_signer = meta["approver_name"] or "........................................"
    _add_p(doc, appr_signer, page_cfg, bold=True, align=WD_ALIGN_PARAGRAPH.CENTER, left_indent_cm=7.5, no_orphan=False)


# ============================================================================
# 6. PHÂN LOẠI ĐỀ MỤC & ĐỌC BẢNG GỐC BẢO TOÀN 100% GRIDSPAN / VMERGE / HÌNH ẢNH
# ============================================================================

_PART_RE = re.compile(r"^Phần\s+(một|hai|ba|1|2|3)\b(?:\s*[:\-\.]?\s*(.*))?$", re.IGNORECASE)
_PART_SUBTITLE_RE = re.compile(
    r"^(?:Ý\s*ĐỊNH\s*(?:HUẤN\s*LUYỆN|THÔNG\s*QUA|KIỂM\s*TRA)|"
    r"THỰC\s*HÀNH\s*(?:HUẤN\s*LUYỆN|THÔNG\s*QUA|ÔN\s*LUYỆN[\s,]*KIỂM\s*TRA)|"
    r"KIỂM\s*TRA\s*KẾT\s*THÚC\s*HUẤN\s*LUYỆN|NHẬN\s*XÉT\s*KẾT\s*THÚC\s*HUẤN\s*LUYỆN)$",
    re.IGNORECASE,
)


def _match_top_part(text: str):
    """
    Khớp chính xác tiêu đề Phần cấp cao nhất ('Phần một: ...', 'Phần hai: ...', 'Phần ba: ...').
    Riêng dạng dùng chữ số ('Phần 1: ...', 'Phần 2: ...') CHỈ coi là Phần cấp cao khi không có đuôi
    hoặc đuôi là tiêu đề chuẩn ('Ý ĐỊNH HUẤN LUYỆN', 'THỰC HÀNH HUẤN LUYỆN'...) — tuyệt đối không nhầm
    'Phần 1: Hành, trú quân' / 'Phần 2: ...' bên trong Phần hai Dạng V (ĐNCT Pháo binh)!
    """
    m = _PART_RE.match((text or "").strip())
    if not m:
        return None
    lbl = m.group(1).lower()
    rest = _strip_single_period((m.group(2) or "").strip())
    if lbl in ("1", "2", "3"):
        if rest and not _PART_SUBTITLE_RE.match(rest):
            return None
    return m

# Bắt mọi đề mục số La Mã (I. .. XI.) kèm phần nội dung có thể bị dính sau dấu ':'
_ROMAN_ANY_RE = re.compile(
    r"^(I|II|III|IV|V|VI|VII|VIII|IX|X|XI)\.\s+([^:]+?)(?:\s*:\s*(.*))?$"
)

# Đề mục chữ cái lớn (A. NỘI DUNG HUẤN LUYỆN, B. HƯỚNG DẪN LUYỆN TẬP, A. Mục đích, B. Yêu cầu...)
_UPPER_LETTER_HEADING_RE = re.compile(
    r"^([A-D])\.\s+([^:]+?)(?:\s*:\s*(.*))?$"
)

# Đề mục con chuẩn bằng chữ số Ả Rập (mở rộng đầy đủ cho cả 11 dạng giáo án Lữ đoàn 96)
_KNOWN_SUB_PREFIX_RE = re.compile(
    r"^(?:Mục\s*đích|Yêu\s*cầu|Nội\s*dung|Thời\s*gian|Tổ\s*chức|Phương\s*pháp|"
    r"Cán\s*bộ\s*huấn\s*luyện|Phân\s*đội|Bảo\s*đảm\s*an\s*toàn|Bồi\s*dưỡng\s*cán\s*bộ|"
    r"Đội\s*mẫu|Sinh\s*hoạt|Huấn\s*luyện|Lên\s*lớp|Thực\s*hành|Luyện\s*tập|Ôn\s*luyện|Kiểm\s*tra|"
    r"Đối\s*với|Đối\s*tượng|Thành\s*phần|Địa\s*điểm|Quy\s*định|K[íý],?\s*tín\s*hiệu|Phổ\s*biến|"
    r"Tập\s*hợp|Hạ\s*đạt|Điểm\s*đứng|Tình\s*hình|Nhiệm\s*vụ|Đội\s*hình|Ý\s*nghĩa|Câu\s*hỏi|Đáp\s*án|"
    r"Điểm\s*mạnh|Điểm\s*yếu|Hạn\s*chế|Nguyên\s*nhân|Biện\s*pháp|Tài\s*liệu|Vật\s*chất|"
    r"Hội\s*ý|Nhận\s*xét|CTV\s*chỉ\s*thị|Chỉ\s*huy\s*triển\s*khai|Động\s*tác|Chuẩn\s*bị)\b",
    re.IGNORECASE,
)

# Tiểu mục chữ cái thường a), b), c), d), đ), e), g)
_ALPHA_SUB_RE = re.compile(r"^([a-eđgh])\s*[\.\)]\s*(.+)$")


def _classify_line(text: str) -> str:
    if not text:
        return "empty"
    if _match_top_part(text):
        return "part"
    if re.match(r"^Phần\s+\d+\s*(?::|$)", text, re.IGNORECASE):
        return "phan_sub"
    if re.fullmatch(r"KẾT\s*QUẢ\s*KIỂM\s*TRA", text, re.IGNORECASE):
        return "kqkt_title"
    if (
        re.fullmatch(r"Nhận\s*xét\s*kết\s*thúc\s*(?:buổi\s*)?(?:huấn\s*luyện|kiểm\s*tra)", text, re.IGNORECASE)
        or _PART_SUBTITLE_RE.match(text.strip())
    ):
        return "centered_subbanner"
    if re.match(r"^Buổi\s+\d+\s*[:\.]?", text, re.IGNORECASE):
        return "session_title"
    if re.match(r"^Vấn\s*đề\s*huấn\s*luy[ệê]n\s*\d+\b", text, re.IGNORECASE):
        return "vdhl_banner"
    if re.match(r"^(?:I|II|III|IV|V|VI|VII|VIII|IX|X|XI)\.\s+", text):
        return "roman"
    if re.match(r"^[A-D]\.\s+", text):
        return "upper_alpha"
    if re.match(r"^VĐHL\s*\d+", text, re.IGNORECASE):
        return "vdhl"
    if re.match(r"^\d+\s*[\.\-\)]\s+", text):
        return "num_item"
    if _ALPHA_SUB_RE.match(text):
        return "alpha_sub"
    return "body"


def _dedup_spacer_blocks(blocks: List[List[Dict[str, Any]]]) -> List[List[Dict[str, Any]]]:
    """Loại bỏ các khối văn bản lặp y hệt nhau do người soạn copy-paste kèm hàng chục dòng Enter để dàn trang thủ công."""
    out: List[List[Dict[str, Any]]] = []
    seen_sigs = set()
    for b in blocks:
        if not b:
            continue
        sig = "\n".join(x["text"].strip().lower() for x in b if x.get("text"))
        # Chỉ giữ các khối khác nhau (hoặc mốc giờ ngắn như 00.20, 00.15)
        if len(sig) <= 12:
            if not out or sig != "\n".join(x["text"].strip().lower() for x in out[-1] if x.get("text")):
                out.append(b)
        else:
            if sig not in seen_sigs:
                seen_sigs.add(sig)
                out.append(b)
    return out


def _read_tc_paras_and_blocks(tc, src_doc: Document, num_prefix_map: Optional[Dict[int, str]] = None) -> Tuple[List[Dict[str, Any]], List[List[Dict[str, Any]]], int]:
    """
    Đọc các đoạn văn trong 1 ô <w:tc>:
      - Với ô ngắn (<= 25 đoạn): giữ lại tối đa 2 dòng trống căn lề nội bộ (vd căn mốc 00.25 / 00.20 ngang với I. / II. ở bảng ôn luyện), cắt bỏ dòng trống thừa cuối ô.
      - Với ô siêu dài (> 25 đoạn có nhiều Enter thủ công): gom thành các khối (blocks) để khử lặp và tách hàng thông minh.
    """
    p_els = tc.findall(qn("w:p"))
    raw_seq: List[Optional[List[Dict[str, Any]]]] = []
    empty_count = 0
    for p_el in p_els:
        extracted = _extract_lines_from_p_xml(p_el, src_doc, num_prefix_map=num_prefix_map)
        if not extracted:
            empty_count += 1
            raw_seq.append(None)
        else:
            raw_seq.append(extracted)

    # Cắt bỏ toàn bộ dòng trống thừa ở cuối ô
    while raw_seq and raw_seq[-1] is None:
        raw_seq.pop()

    # Tách thành các khối ngăn cách bởi >= 3 dòng Enter trống liên tiếp
    blocks: List[List[Dict[str, Any]]] = []
    cur_block: List[Dict[str, Any]] = []
    gap = 0
    for entry in raw_seq:
        if entry is None:
            gap += 1
            if gap >= 3 and cur_block:
                blocks.append(cur_block)
                cur_block = []
        else:
            gap = 0
            cur_block.extend(entry)
    if cur_block:
        blocks.append(cur_block)

    # Với ô ngắn có căn dòng nhẹ (như cột Thời gian bảng 6 cột ôn luyện hoặc cột TT bảng 5 cột)
    if len(p_els) <= 25 and empty_count <= 10:
        non_empty_entries = [e for e in raw_seq if e is not None]
        # Chỉ giữ dòng trống ĐẦU Ô khi toàn bộ nội dung trong ô là ký hiệu/mốc thời gian ngắn (<= 10 ký tự, vd '00.25', '00.20', 'A', '1')
        # để căn ngang với đề mục cột bên cạnh; các ô văn bản/tiêu đề bình thường luôn cắt dòng Enter thừa đầu ô để không lệch đỉnh ô.
        is_short_marker_cell = (
            len(non_empty_entries) >= 2
            and all(sum(len(x.get("text", "")) for x in e) <= 10 for e in non_empty_entries)
        )
        idx_start = 0
        if not is_short_marker_cell:
            while idx_start < len(raw_seq) and raw_seq[idx_start] is None:
                idx_start += 1
        max_sp = 3 if is_short_marker_cell else 2
        cell_paras: List[Dict[str, Any]] = []
        consec_sp = 0
        for entry in raw_seq[idx_start:]:
            if entry is None:
                consec_sp += 1
                if consec_sp <= max_sp:
                    cell_paras.append({"type": "para", "text": "", "bold": False, "italic": False, "kind": "spacer", "drawings": []})
            else:
                consec_sp = 0
                cell_paras.extend(entry)
        return cell_paras, blocks, empty_count

    # Với ô dài có hàng chục/trăm dòng Enter dàn trang thủ công: khử lặp các khối copy-paste
    deduped = _dedup_spacer_blocks(blocks)
    flat_paras = [p for b in deduped for p in b]
    return flat_paras, blocks, empty_count


def _try_split_mega_lecture_row(tr_cells: List[Dict[str, Any]]) -> List[List[Dict[str, Any]]]:
    """
    Tự động chuẩn hóa hàng bảng gộp dài nhiều trang (dùng hàng trăm Enter để đẩy mốc thời gian 00.20 / 00.15):
    Tách thành các hàng bảng chuẩn theo từng mục La Mã lớn (I., II....) giống hệt Bảng 10 giáo án mẫu KTCN PB,
    giúp mốc thời gian, phương pháp và vật chất luôn căn thẳng đỉnh từng mục mà không còn khoảng trắng thừa.
    """
    if len(tr_cells) != 5 or any(c["grid_span"] != 1 or c["v_merge"] is not None for c in tr_cells):
        return [tr_cells]
    if tr_cells[2].get("empty_count", 0) < 15:
        return [tr_cells]

    c1_paras = tr_cells[1]["paras"]
    roman_indices = [
        idx for idx, p in enumerate(c1_paras)
        if re.match(r"^(?:I|II|III|IV|V|VI)\.\s+", p.get("text", ""))
    ]
    if len(roman_indices) < 2:
        return [tr_cells]

    pre_paras = c1_paras[: roman_indices[0]]
    sec_slices: List[List[Dict[str, Any]]] = []
    for k, r_idx in enumerate(roman_indices):
        end_idx = roman_indices[k + 1] if k + 1 < len(roman_indices) else len(c1_paras)
        sec_slices.append(c1_paras[r_idx:end_idx])

    # Thu thập danh sách các mốc thời gian thực tế trong cột Thời gian (Col 2)
    # Chỉ tách hàng gộp nhiều trang khi cột Thời gian thực sự chứa >= 2 mốc thời gian (vd 00.35 / 00.20 / 00.15)
    time_entries = [p for p in tr_cells[2]["paras"] if p.get("text", "").strip()]
    if len(time_entries) < 2:
        return [tr_cells]
    pp_blocks = _dedup_spacer_blocks(tr_cells[3].get("blocks") or [tr_cells[3]["paras"]])
    vc_blocks = _dedup_spacer_blocks(tr_cells[4].get("blocks") or [tr_cells[4]["paras"]])

    out_rows: List[List[Dict[str, Any]]] = []
    time_cursor = 0

    # Nếu có dòng tiêu đề lớn đầu ô (vd: "B | NỘI DUNG HUẤN LUYỆN") kèm mốc thời gian tổng (00.35) + mốc từng mục (00.20, 00.15)
    if pre_paras:
        banner_time = []
        if len(time_entries) >= len(sec_slices) + 1:
            banner_time = [time_entries[0]]
            time_cursor = 1
        out_rows.append([
            {"start_col": 0, "grid_span": 1, "v_merge": None, "tc_w_cm": 0.0, "paras": tr_cells[0]["paras"]},
            {"start_col": 1, "grid_span": 1, "v_merge": None, "tc_w_cm": 0.0, "paras": pre_paras},
            {"start_col": 2, "grid_span": 1, "v_merge": None, "tc_w_cm": 0.0, "paras": banner_time},
            {"start_col": 3, "grid_span": 1, "v_merge": None, "tc_w_cm": 0.0, "paras": []},
            {"start_col": 4, "grid_span": 1, "v_merge": None, "tc_w_cm": 0.0, "paras": []},
        ])

    for s_idx, s_paras in enumerate(sec_slices):
        c0_p = tr_cells[0]["paras"] if (not pre_paras and s_idx == 0) else []
        c2_p = [time_entries[time_cursor + s_idx]] if (time_cursor + s_idx) < len(time_entries) else []
        c3_p = pp_blocks[min(s_idx, len(pp_blocks) - 1)] if pp_blocks else []
        c4_p = vc_blocks[min(s_idx, len(vc_blocks) - 1)] if vc_blocks else []
        out_rows.append([
            {"start_col": 0, "grid_span": 1, "v_merge": None, "tc_w_cm": 0.0, "paras": c0_p},
            {"start_col": 1, "grid_span": 1, "v_merge": None, "tc_w_cm": 0.0, "paras": s_paras},
            {"start_col": 2, "grid_span": 1, "v_merge": None, "tc_w_cm": 0.0, "paras": c2_p},
            {"start_col": 3, "grid_span": 1, "v_merge": None, "tc_w_cm": 0.0, "paras": c3_p},
            {"start_col": 4, "grid_span": 1, "v_merge": None, "tc_w_cm": 0.0, "paras": c4_p},
        ])

    return out_rows


def _read_table_xml_item(tbl_el, src_doc: Document, num_prefix_map: Optional[Dict[int, str]] = None) -> Dict[str, Any]:
    """
    Đọc cấu trúc bảng trực tiếp từ XML <w:tr>/<w:tc> (KHÔNG dùng row.cells làm nhân bản ô gộp!),
    bảo toàn nguyên vẹn gridSpan, vMerge, nhiều đoạn văn / Shift+Enter và hình ảnh/sơ đồ trong ô.
    """
    orig_grid_cm: List[float] = []
    if tbl_el.tblGrid is not None:
        for gc in tbl_el.tblGrid.findall(qn("w:gridCol")):
            w_val = gc.get(qn("w:w"))
            if w_val and w_val.isdigit():
                orig_grid_cm.append(int(w_val) / 567.0)

    rows_tc: List[List[Dict[str, Any]]] = []
    max_logical_cols = len(orig_grid_cm)

    for r_idx, tr in enumerate(tbl_el.tr_lst):
        col_cursor = 0
        tr_cells: List[Dict[str, Any]] = []
        for tc in tr.tc_lst:
            tcPr = tc.tcPr
            grid_span = 1
            v_merge = None  # None | "restart" | "continue"
            tc_w_cm = 0.0
            if tcPr is not None:
                gs_el = tcPr.find(qn("w:gridSpan"))
                if gs_el is not None and gs_el.get(qn("w:val")):
                    grid_span = max(1, int(gs_el.get(qn("w:val"))))
                vm_el = tcPr.find(qn("w:vMerge"))
                if vm_el is not None:
                    vm_val = vm_el.get(qn("w:val"))
                    v_merge = "restart" if vm_val == "restart" else "continue"
                w_el = tcPr.find(qn("w:tcW"))
                if w_el is not None and w_el.get(qn("w:w")) and w_el.get(qn("w:w")).lstrip("-").isdigit():
                    if w_el.get(qn("w:type")) in (None, "dxa"):
                        tc_w_cm = max(0.0, int(w_el.get(qn("w:w"))) / 567.0)

            cell_paras: List[Dict[str, Any]] = []
            blocks: List[List[Dict[str, Any]]] = []
            empty_cnt = 0
            if v_merge != "continue":
                cell_paras, blocks, empty_cnt = _read_tc_paras_and_blocks(tc, src_doc, num_prefix_map=num_prefix_map)

            tr_cells.append({
                "start_col": col_cursor,
                "grid_span": grid_span,
                "v_merge": v_merge,
                "tc_w_cm": tc_w_cm,
                "paras": cell_paras,
                "blocks": blocks,
                "empty_count": empty_cnt,
            })
            col_cursor += grid_span
        max_logical_cols = max(max_logical_cols, col_cursor)
        if r_idx > 0:
            rows_tc.extend(_try_split_mega_lecture_row(tr_cells))
        else:
            rows_tc.append(tr_cells)

    # Nhận diện bảng KẾT QUẢ KIỂM TRA (phân biệt mẫu 2 tầng Điểm|XL với mẫu 1 tầng có cột CHỨC VỤ riêng)
    hdr_blob = " ".join(
        p["text"].upper()
        for r in rows_tc[:2]
        for c in r
        for p in c["paras"]
    )
    is_kqkt = (max_logical_cols >= 7 and ("HỌ VÀ TÊN" in hdr_blob or "HỌ TÊN" in hdr_blob or "KẾT QUẢ KIỂM TRA" in hdr_blob))
    is_kqkt_standard_2tier = is_kqkt and ("ĐIỂM" in hdr_blob and ("XL" in hdr_blob or "XẾP LOẠI" in hdr_blob)) and "CHỨC VỤ" not in hdr_blob

    return {
        "type": "table",
        "cols": max(1, max_logical_cols),
        "orig_grid_cm": orig_grid_cm,
        "rows": rows_tc,
        "is_kqkt": is_kqkt,
        "is_kqkt_standard_2tier": is_kqkt_standard_2tier,
    }


def _extract_body_parts(body_els: List[Any], src_doc: Document, num_prefix_map: Optional[Dict[int, str]] = None) -> Dict[str, Any]:
    """Tách các phần tử thân giáo án thành part1, part2, part3 theo đúng thứ tự XML."""
    raw_items: List[Dict[str, Any]] = []
    for child in body_els:
        tag = child.tag.split("}")[-1]
        if tag == "p":
            raw_items.extend(_extract_lines_from_p_xml(child, src_doc, num_prefix_map=num_prefix_map))
        elif tag == "tbl":
            tbl_item = _read_table_xml_item(child, src_doc, num_prefix_map=num_prefix_map)
            has_content = any(
                (c["paras"] or c["v_merge"] == "continue")
                for row in tbl_item["rows"]
                for c in row
            )
            if has_content:
                raw_items.append(tbl_item)

    # Gộp dòng "Phần một" / "Phần hai" / "Phần ba" đứng lẻ với dòng tiêu đề HOA ngay sau nó (vd dạng 10 KHTQGA)
    merged_items: List[Dict[str, Any]] = []
    skip_next = False
    for i, it in enumerate(raw_items):
        if skip_next:
            skip_next = False
            continue
        if it["type"] == "para" and it["kind"] == "part":
            m_pt = _match_top_part(it["text"])
            if m_pt and not (m_pt.group(2) or "").strip() and i + 1 < len(raw_items):
                nxt = raw_items[i + 1]
                if nxt["type"] == "para" and _PART_SUBTITLE_RE.match(nxt["text"].strip()):
                    p_num = m_pt.group(1)
                    it = dict(it)
                    it["text"] = f"Phần {p_num}: {nxt['text'].strip().upper()}"
                    skip_next = True
        merged_items.append(it)

    part1, part2, part3 = [], [], []
    cur = "part1"
    for it in merged_items:
        if it["type"] == "para" and it["kind"] == "part":
            t = it["text"]
            if re.match(r"^Phần\s+(?:một|1)\b", t, re.IGNORECASE):
                cur = "part1"
            elif re.match(r"^Phần\s+(?:hai|2)\b", t, re.IGNORECASE):
                cur = "part2"
            elif re.match(r"^Phần\s+(?:ba|3)\b", t, re.IGNORECASE):
                cur = "part3"
        (part1 if cur == "part1" else part2 if cur == "part2" else part3).append(it)

    # Nếu giáo án của Phó ĐĐT / Trung đội trưởng không có Phần một (bắt đầu thẳng Phần hai) thì part1 rỗng, part2 có dữ liệu -> chuẩn!
    # Trích xuất thông tin tóm tắt gọn đúng trọng tâm từ Phần một (dùng khi chuyển văn bản thuần Phần hai sang bảng)
    meta_p1 = {"to_chuc": [], "phuong_phap": [], "dia_diem": [], "bao_dam": []}
    sec = None
    in_pp_thuc_hanh = False
    in_bd_vat_chat = True
    for it in part1:
        if it["type"] != "para":
            continue
        txt_raw = it["text"]
        tl = txt_raw.lower()
        if re.match(r"^iv\.\s*tổ\s*chức", tl):
            sec = "iv"
            continue
        if re.match(r"^v\.\s*địa\s*điểm", tl):
            m_r = _ROMAN_ANY_RE.match(txt_raw)
            if m_r and m_r.group(3):
                meta_p1["dia_diem"].append(m_r.group(3).strip())
            sec = "dia_diem"
            continue
        if re.match(r"^v?i{1,2}\.\s*(?:vật\s*chất\s*)?bảo\s*đảm", tl):
            sec = "bao_dam"
            in_bd_vat_chat = True
            continue
        if re.match(r"^[ivx]+\.\s+", tl) and sec:
            sec = None
            continue
        if sec == "iv":
            if re.match(r"^1[\.\-\)]\s*tổ\s*chức", tl):
                m_c = re.match(r"^1[\.\-\)]\s*tổ\s*chức\s*:\s*(.+)$", txt_raw, re.IGNORECASE)
                if m_c and not _is_dot_leader_only(m_c.group(1)):
                    meta_p1["to_chuc"].append(_ensure_period(m_c.group(1).strip()))
                sec = "to_chuc"
            elif re.match(r"^2[\.\-\)]\s*phương\s*pháp", tl):
                sec = "phuong_phap"
                in_pp_thuc_hanh = False
        elif sec == "to_chuc":
            if re.match(r"^2[\.\-\)]\s*phương\s*pháp", tl):
                sec = "phuong_phap"
                in_pp_thuc_hanh = False
            elif not _is_dot_leader_only(txt_raw):
                meta_p1["to_chuc"].append(txt_raw)
        elif sec == "phuong_phap":
            # Chỉ lấy phương pháp thực hành huấn luyện trên lớp, bỏ qua phần chuẩn bị soạn giáo án ở nhà
            if re.match(r"^a[\.\)]\s*chuẩn\s*bị", tl):
                in_pp_thuc_hanh = False
                continue
            if re.match(r"^b[\.\)]\s*thực\s*hành", tl):
                in_pp_thuc_hanh = True
                m_b = re.match(r"^b[\.\)]\s*thực\s*hành[^:]*:\s*(.+)$", txt_raw, re.IGNORECASE)
                if m_b and not _is_dot_leader_only(m_b.group(1)):
                    meta_p1["phuong_phap"].append(_ensure_period(m_b.group(1).strip()))
                continue
            if in_pp_thuc_hanh and not _is_dot_leader_only(txt_raw):
                meta_p1["phuong_phap"].append(txt_raw)
        elif sec == "bao_dam":
            # Chỉ lấy vật chất của CBHL & Phân đội (mục 1, 2), dừng trước mục 3. Bảo đảm an toàn / 4. Bồi dưỡng...
            if re.match(r"^[3-9][\.\-\)]\s*", tl):
                in_bd_vat_chat = False
                continue
            if re.match(r"^[12][\.\-\)]\s*", tl):
                in_bd_vat_chat = True
                m_vc = re.match(r"^[12][\.\-\)]\s*[^:]+:\s*(.+)$", txt_raw)
                if m_vc and not _is_dot_leader_only(m_vc.group(1)):
                    meta_p1["bao_dam"].append("- " + _ensure_period(m_vc.group(1).strip()))
                continue
            if in_bd_vat_chat and not _is_dot_leader_only(txt_raw):
                meta_p1["bao_dam"].append(txt_raw)
        elif sec == "dia_diem" and not _is_dot_leader_only(txt_raw):
            meta_p1["dia_diem"].append(txt_raw)

    has_any_kqkt = any(
        it["type"] == "table" and it.get("is_kqkt")
        for it in (part1 + part2 + part3)
    )

    return {
        "part1": part1,
        "part2": part2,
        "part3": part3,
        "meta": meta_p1,
        "has_any_kqkt": has_any_kqkt,
    }


# ============================================================================
# 7. RENDER BẢNG ĐƯỢC BẢO TOÀN HOẶC TẠO MỚI CHUẨN 11 DẠNG GIÁO ÁN
# ============================================================================

def _classify_table_role(tbl_item: Dict[str, Any], profile: Dict[str, Any]) -> str:
    """Phân loại chính xác vai trò từng bảng theo đủ 11 dạng trong 'giáo án mẫu.docx' để áp đúng đậm/nhạt và cột TT ngoài."""
    if tbl_item.get("is_kqkt"):
        return "kqkt"
    rows = tbl_item.get("rows") or []
    cols = tbl_item.get("cols", 0)
    hdr0 = " ".join(p["text"].upper() for c in (rows[0] if rows else []) for p in c["paras"])
    c0_hdr = " ".join(p["text"].upper() for p in rows[0][0]["paras"]).strip() if (rows and rows[0]) else ""
    pid = profile.get("id", "")
    rules = get_profile_rules(profile)

    if cols == 6 and ("PHỤ TRÁCH" in hdr0 or "KÝ" in hdr0 or "TÍN HIỆU" in hdr0 or "ĐỊA ĐIỂM" in hdr0):
        return "practice_6col"
    if cols == 5:
        if c0_hdr in ("TT", "STT", "SỐ TT") or (rules.get("p2_table_outer_tt") and "TỔ CHỨC" not in c0_hdr):
            return "tt_outer_5col"
        if "TỔ CHỨC" in c0_hdr or pid == "ktcdbb":
            return "ktcdbb_5col"
    if cols == 4:
        if "TÍN HIỆU" in hdr0:
            return "signal_4col"
        if "SƠ ĐỒ" in hdr0 or pid == "ctbcht":
            return "ctbcht_4col"
        if "HÀNH ĐỘNG" in hdr0 or "NHỮNG VẤN ĐỀ" in hdr0 or pid == "hldd":
            return "hldd_4col"
    if cols == 7 and ("QUÂN XANH" in hdr0 or "HÀNH ĐỘNG" in hdr0 or pid == "ltctpb"):
        return "ltctpb_7col"
    if cols == 3 and ("VĐHL" in hdr0 or "TỔ CHỨC" in hdr0 or pid == "cntt"):
        return "cntt_3col"
    if cols == 2 and ("MẬT DANH" in hdr0 or "CHỈ HUY" in hdr0):
        return "callsign_2col"
    return "generic"


def _extract_tt_heading_marker(p: Dict[str, Any], next_p: Optional[Dict[str, Any]], allow_num: bool = True) -> Optional[Tuple[str, str, str, str]]:
    """
    Phát hiện dòng tiêu đề trong cột NỘI DUNG của bảng 5 cột (có cột ngoài TT) cần rút ký hiệu đầu mục ra cột TT:
      - Trả về (level, marker, clean_title, inline_body) với level in ('roman', 'upper', 'num') hoặc None.
      - Nếu dòng số có nội dung giải thích dính sau dấu ':' (vd '1. Tính năng chiến đấu: Súng AK...'),
        tách sạch clean_title (IN ĐẬM) và inline_body (CHỮ THƯỜNG) để không bao giờ in đậm nhầm câu giải thích!
    """
    txt = (p.get("text") or "").strip()
    if not txt or _is_dot_leader_only(txt):
        return None
    m_rom = re.match(r"^(I|II|III|IV|V|VI|VII|VIII|IX|X)\.\s+(.+)$", txt)
    if m_rom:
        return "roman", m_rom.group(1), _strip_heading_punct(m_rom.group(2)), ""
    m_ua = re.match(r"^([A-D])\.\s+(.+)$", txt)
    if m_ua:
        return "upper", m_ua.group(1), _strip_heading_punct(m_ua.group(2)), ""
    if allow_num:
        m_num = re.match(r"^(\d{1,2})\s*(?:[\.\-\)]\s+|[\.](?!\d)|[\-\)](?!\d))(.+)$", txt)
        if m_num:
            num_i = int(m_num.group(1))
            rest = m_num.group(2).strip()
            if 1 <= num_i <= 30 and not re.match(r"^\d{1,2}\.\d{2}$", txt):
                m_col = re.match(r"^([^:]{2,58}?)\s*:\s*(.+)$", rest)
                if m_col and not _is_dot_leader_only(m_col.group(2)):
                    return "num", str(num_i), _strip_single_period(m_col.group(1)), m_col.group(2).strip()
                if len(rest) <= 105:
                    nxt_txt = (next_p.get("text") or "").strip() if next_p else ""
                    next_is_child = bool(nxt_txt) and (
                        nxt_txt.startswith(("-", "+", "*"))
                        or bool(_ALPHA_SUB_RE.match(nxt_txt))
                        or not re.match(r"^\d{1,2}\s*[\.\-\)]", nxt_txt)
                    )
                    if p.get("bold") or next_is_child or not rest.endswith(".") or _is_dot_leader_only(rest):
                        return "num", str(num_i), _strip_single_period(rest), ""
    return None


def _expand_single_tt_row(tr_cells: List[Dict[str, Any]]) -> List[List[Dict[str, Any]]]:
    """
    Chuẩn hóa 1 hàng bảng 5 cột (TT | NỘI DUNG | THỜI GIAN | PHƯƠNG PHÁP | VẬT CHẤT):
      - Rút các ký hiệu đầu mục (I, II, A, B, C, 1, 2, 3, 4, 5...) từ cột NỘI DUNG ra đúng cột ngoài TT (IN ĐẬM, căn giữa, bỏ dấu '.').
      - Khi một hàng chứa đầu mục lớn kèm các mục con số (vd I. ... -> 1. ..., 2. ..., 3. ..., 4. ..., 5. ...),
        tách thành các hàng con gắn chặt từng ký hiệu ở cột TT ngang hàng tuyệt đối với tiêu đề mục ở cột NỘI DUNG,
        đồng thời gộp dọc (vMerge) cột Thời gian / Phương pháp / Vật chất xuyên suốt khối đó.
    """
    if len(tr_cells) != 5 or any(c["grid_span"] != 1 or c["v_merge"] is not None for c in tr_cells):
        return [tr_cells]

    c0_paras = [dict(p) for p in tr_cells[0]["paras"]]
    c1_paras = [dict(p) for p in tr_cells[1]["paras"]]
    c2_paras = [dict(p) for p in tr_cells[2]["paras"]]
    c3_paras = [dict(p) for p in tr_cells[3]["paras"]]
    c4_paras = [dict(p) for p in tr_cells[4]["paras"]]

    # Chuẩn hóa ký hiệu có sẵn trong cột 0 (bỏ dấu '.' thừa như 'A.' -> 'A', 'I.' -> 'I', '1.' -> '1')
    for p in c0_paras:
        if p.get("text"):
            p["text"] = p["text"].strip().rstrip(".:")
            p["bold"] = True
            p["tt_marker"] = True

    # Nếu cột 0 đã tự xếp sẵn nhiều ký hiệu thủ công (như mẫu trống Table 10 có A, 1, 2): giữ nguyên 100%!
    if sum(1 for p in c0_paras if p.get("text", "").strip()) >= 2:
        out_r = [dict(c) for c in tr_cells]
        out_r[0] = dict(tr_cells[0], paras=c0_paras)
        return [out_r]

    c0_existing = " ".join(p["text"] for p in c0_paras if p.get("text", "").strip()).strip()
    if not c1_paras:
        out_r = [dict(c) for c in tr_cells]
        out_r[0] = dict(tr_cells[0], paras=c0_paras)
        return [out_r]

    # Tìm tất cả các vị trí đầu mục (La Mã, chữ cái lớn A-D, hoặc mục số 1, 2, 3...) nằm trong cột 1
    split_pts: List[Tuple[int, str, str, str, str]] = []
    for idx_p, p in enumerate(c1_paras):
        nxt_p = c1_paras[idx_p + 1] if idx_p + 1 < len(c1_paras) else None
        hit = _extract_tt_heading_marker(p, nxt_p, allow_num=True)
        if hit:
            lvl, mk, clean_title, inline_body = hit
            # Không rút nhầm chữ cái A/B nếu cột 0 đã mang chính ký hiệu đó rồi
            if idx_p == 0 and c0_existing and c0_existing.upper() == mk.upper():
                c1_paras[0] = dict(c1_paras[0], text=clean_title, inline_body=inline_body, bold=True, cell_heading=True, keep_next=(len(c1_paras) > 1))
                continue
            split_pts.append((idx_p, lvl, mk, clean_title, inline_body))

    if not split_pts:
        out_r = [dict(c) for c in tr_cells]
        out_r[0] = dict(tr_cells[0], paras=c0_paras)
        out_r[1] = dict(tr_cells[1], paras=c1_paras)
        return [out_r]

    # Tách cột 1 thành danh sách các khối con (marker, paras)
    sub_blocks: List[Tuple[str, List[Dict[str, Any]]]] = []
    first_idx = split_pts[0][0]
    if first_idx > 0:
        sub_blocks.append((c0_existing, c1_paras[:first_idx]))

    for k, (p_idx, lvl, mk, clean_title, inline_body) in enumerate(split_pts):
        end_idx = split_pts[k + 1][0] if k + 1 < len(split_pts) else len(c1_paras)
        body_tail = c1_paras[p_idx + 1: end_idx]
        head_p = dict(c1_paras[p_idx])
        head_p["text"] = clean_title
        head_p["inline_body"] = inline_body
        head_p["bold"] = True
        head_p["cell_heading"] = True
        head_p["keep_next"] = (not inline_body) or bool(body_tail)
        sub_blocks.append((mk, [head_p] + body_tail))

    if len(sub_blocks) == 1:
        mk0, ps0 = sub_blocks[0]
        final_mk = mk0 or c0_existing
        out_c0 = [{"type": "para", "text": final_mk, "bold": True, "italic": False, "kind": "tt_marker", "tt_marker": True, "drawings": []}] if final_mk else []
        out_r = [dict(c) for c in tr_cells]
        out_r[0] = dict(tr_cells[0], paras=out_c0)
        out_r[1] = dict(tr_cells[1], paras=ps0)
        return [out_r]

    # Tạo các hàng con gắn chặt từng ký hiệu đầu mục vào cột ngoài TT, gộp dọc cột Thời gian / Phương pháp / Vật chất
    # và ẩn đường kẻ ngang thừa giữa các mục con trong cùng 1 khối lớn (y hệt mẫu Table 10 giáo án mẫu!).
    out_rows: List[List[Dict[str, Any]]] = []
    n_sub = len(sub_blocks)
    for b_i, (mk, ps) in enumerate(sub_blocks):
        is_first = (b_i == 0)
        is_last = (b_i == n_sub - 1)
        vm = "restart" if is_first else "continue"
        # Nếu sub-row chỉ có 1 dòng tiêu đề mục lớn (như 'I | NHỮNG HIỆN TƯỢNG LỘ...'), giữ liền với mục '1' ngay dưới nó
        row_keep_with_next = (len(ps) == 1 and not is_last)
        c0_list = (
            [{"type": "para", "text": mk, "bold": True, "italic": False, "kind": "tt_marker", "tt_marker": True, "keep_next": row_keep_with_next, "drawings": []}]
            if mk else []
        )
        if row_keep_with_next and ps:
            ps = [dict(ps[0], keep_next=True)] + ps[1:]

        # Giữ nguyên khối ngắn ở cột Phương pháp / Vật chất (tránh bị xẻ đôi câu '* Cán bộ huấn luyện: ... | VD.' qua trang!)
        def _keep_block_together(plist: List[Dict[str, Any]]) -> List[Dict[str, Any]]:
            if not plist or len(plist) > 4:
                return plist
            out_pl = []
            for pi, item in enumerate(plist):
                d_it = dict(item, keep_lines=True)
                if pi < len(plist) - 1:
                    d_it["keep_next"] = True
                out_pl.append(d_it)
            return out_pl

        c3_first = _keep_block_together(c3_paras) if is_first else []
        c4_first = _keep_block_together(c4_paras) if is_first else []

        out_rows.append([
            {
                "start_col": 0, "grid_span": 1, "v_merge": None, "tc_w_cm": 0.0,
                "paras": c0_list, "hide_top": not is_first, "hide_bottom": not is_last,
            },
            {
                "start_col": 1, "grid_span": 1, "v_merge": None, "tc_w_cm": 0.0,
                "paras": ps, "hide_top": not is_first, "hide_bottom": not is_last,
            },
            {
                "start_col": 2, "grid_span": 1, "v_merge": vm, "tc_w_cm": 0.0,
                "paras": c2_paras if is_first else [],
            },
            {
                "start_col": 3, "grid_span": 1, "v_merge": vm, "tc_w_cm": 0.0,
                "paras": c3_first,
            },
            {
                "start_col": 4, "grid_span": 1, "v_merge": vm, "tc_w_cm": 0.0,
                "paras": c4_first,
            },
        ])
    return out_rows


def _normalize_tt_outer_rows(rows_tc: List[List[Dict[str, Any]]], header_rows: int) -> List[List[Dict[str, Any]]]:
    """Áp dụng chuẩn hóa cột ngoài TT cho toàn bộ các hàng dữ liệu của bảng 5 cột (KTCN Pháo binh / Kiểm tra tuần)."""
    out: List[List[Dict[str, Any]]] = list(rows_tc[:header_rows])
    for tr_cells in rows_tc[header_rows:]:
        out.extend(_expand_single_tt_row(tr_cells))
    return out


_PRACTICE_PHASE_HDR_RE = re.compile(
    r"^(?:I|II|III|IV)\.\s*(?:Hướng\s*dẫn|Thực\s*hành|Phổ\s*biến|Kiểm\s*tra)\b",
    re.IGNORECASE,
)


_KTT_COL1_BOLD_RE = re.compile(
    r"^(?:Tiêu\s*chuẩn\s*\d+\s*:|Nội\s*dung\s*(?:ôn\s*luyện|kiểm\s*tra)|Kiểm\s*tra\s*vật\s*chất|"
    r"-\s*Thông\s*báo\s*kết\s*quả|-\s*Nhận\s*xét|\+\s*(?:Mạnh|Yếu)\s*:?)",
    re.IGNORECASE,
)


def _fill_cell(cell, lines: List[Dict[str, Any]], page_cfg: Dict[str, Any],
               size_pt: float = 13.0, align=WD_ALIGN_PARAGRAPH.JUSTIFY,
               is_header_row: bool = False, allow_orphan_fix: bool = True,
               src_part=None, dst_part=None,
               table_role: str = "generic", col_idx: int = 0,
               profile_id: str = "", is_col_num_subrow: bool = False,
               force_keep_next: bool = False,
               rules: Optional[Dict[str, Any]] = None):
    """
    Đổ nội dung chuẩn hóa vào ô bảng đúng 100% bộ quy tắc riêng của từng dạng trong 11 dạng giáo án,
    đồng thời bảo toàn mọi đoạn văn, xuống dòng và sơ đồ/hình ảnh.
    """
    eff_rules = rules if rules is not None else DEFAULT_RULES
    if not lines:
        p0 = cell.paragraphs[0]
        p0.text = ""
        _apply_zero_spacing_pPr(p0, 1.12)
        if force_keep_next:
            p0.paragraph_format.keep_with_next = True
        return

    kqkt_style = eff_rules.get("p3_kqkt_header_style", "mixed_caps_name")
    if table_role == "kqkt":
        use_upper_hdr = kqkt_style in ("upper_cb_dv", "upper_full")
    elif table_role in ("practice_6col", "signal_4col", "callsign_2col"):
        use_upper_hdr = True
    elif table_role in ("ktcdbb_5col", "cntt_3col"):
        use_upper_hdr = False
    elif table_role in ("tt_outer_5col", "ctbcht_4col", "ltctpb_7col", "hldd_4col"):
        use_upper_hdr = bool(eff_rules.get("p2_table_header_upper", True))
    else:
        use_upper_hdr = bool(eff_rules.get("p2_table_header_upper", False))

    n_lines = len(lines)
    for i, it in enumerate(lines):
        p = cell.paragraphs[0] if i == 0 else cell.add_paragraph()
        txt = it.get("text", "")
        raw_drawings = it.get("drawings") or []
        cloned_drawings = [_copy_xml_with_rels(d, src_part, dst_part) for d in raw_drawings]

        eff_align = WD_ALIGN_PARAGRAPH.LEFT if (align == WD_ALIGN_PARAGRAPH.JUSTIFY and _has_long_dots(txt)) else align
        p.alignment = eff_align
        pf = p.paragraph_format
        pf.first_line_indent = Cm(0)
        pf.left_indent = Cm(0)
        pf.right_indent = Cm(0)
        pf.space_before = Pt(0)
        pf.space_after = Pt(0)
        pf.line_spacing = 1.12
        if it.get("keep_next") or (force_keep_next and i == n_lines - 1):
            pf.keep_with_next = True
        if it.get("keep_lines"):
            pf.keep_together = True

        use_orphan = allow_orphan_fix and (eff_align == WD_ALIGN_PARAGRAPH.JUSTIFY)

        if is_header_row:
            # Dòng đánh số cột (1 | 2 | 3 | 4...): KTCĐBB in đậm, CT BCHT & HLĐĐ chữ thường!
            if is_col_num_subrow:
                hdr_bold = bool(eff_rules.get("p2_table_col_num_bold", table_role == "ktcdbb_5col"))
                hdr_txt = txt
            else:
                hdr_bold = True
                hdr_txt = _upper_keep_parens(txt) if use_upper_hdr else txt
            r = p.add_run(hdr_txt)
            _set_run_font(r, page_cfg["font_name"], size_pt, bold=hdr_bold, italic=False)
        else:
            kind = it.get("kind", _classify_line(txt))
            if kind == "spacer":
                r = p.add_run("")
                _set_run_font(r, page_cfg["font_name"], size_pt, bold=False, italic=False)

            # ---- 1. CỘT NGOÀI TT CỦA BẢNG 5 CỘT (KTCN PB Table 10 / KTT Table 17): luôn IN ĐẬM, bỏ dấu '.' ----
            elif table_role == "tt_outer_5col" and col_idx == 0:
                mk_txt = txt.strip().rstrip(".:")
                r = p.add_run(mk_txt)
                _set_run_font(r, page_cfg["font_name"], size_pt, bold=True, italic=False)

            # ---- 1b. CỘT 0 CỦA BẢNG 4 CỘT CT BCHT (Table 5): 'VĐHL 1:' Thường, 'Thời gian:' IN NGHIÊNG, '00.30' Thường ----
            elif table_role == "ctbcht_4col" and col_idx == 0:
                m_ct_tg = re.match(r"^(Th[ơờ]i\s*gian\s*:)\s*(.*)$", txt, re.IGNORECASE)
                if m_ct_tg and eff_rules.get("p2_ctbcht_time_italic", True):
                    r1 = p.add_run(m_ct_tg.group(1))
                    _set_run_font(r1, page_cfg["font_name"], size_pt, bold=False, italic=True)
                    rest_tg = m_ct_tg.group(2).strip()
                    if rest_tg:
                        r2 = p.add_run(" " + rest_tg)
                        _set_run_font(r2, page_cfg["font_name"], size_pt, bold=False, italic=False)
                else:
                    r = p.add_run(txt)
                    _set_run_font(r, page_cfg["font_name"], size_pt, bold=False, italic=False)

            # ---- 2. CÁC CỘT CHỮ THƯỜNG 100% (KQKT, Thời gian, Vật chất, Phương pháp khi tắt đậm vai trò, Bảng 6/7 cột...) ----
            elif (
                table_role == "kqkt"
                or (table_role == "tt_outer_5col" and col_idx in (2, 4))
                or (table_role == "tt_outer_5col" and col_idx == 3 and not eff_rules.get("p2_table_method_role_bold", False))
                or (table_role == "ktcdbb_5col" and col_idx in (2, 4))
                or (table_role == "practice_6col" and col_idx >= 1)
                or (table_role == "ctbcht_4col" and col_idx in (1, 3))
                or (table_role == "ltctpb_7col")
                or (table_role == "hldd_4col" and col_idx >= 1)
                or (table_role == "cntt_3col" and col_idx in (0, 2))
            ):
                out_t = txt
                if table_role == "practice_6col" and col_idx == 4 and out_t and not _is_dot_leader_only(out_t):
                    out_t = _ensure_period(out_t)
                elif table_role == "tt_outer_5col" and col_idx == 3 and out_t and not _is_dot_leader_only(out_t):
                    m_r_clean = re.match(
                        r"^([\-\+\*]\s*(?:Cán\s*bộ\s*huấn\s*luyện|Người\s*học|Phân\s*đội|Chiến\s*s[ĩỹ]|CBHL)\s*:)\s*(.+)$",
                        out_t,
                        re.IGNORECASE,
                    )
                    if m_r_clean and not _is_dot_leader_only(m_r_clean.group(2)):
                        out_t = f"{m_r_clean.group(1)} {_ensure_period(_cap_sentence_start(m_r_clean.group(2).strip()))}"
                    elif out_t.startswith(("-", "+")):
                        out_t = _ensure_period(out_t)
                elif table_role in ("tt_outer_5col", "ktcdbb_5col") and col_idx == 4 and out_t.startswith(("-", "+")):
                    out_t = _ensure_period(out_t)
                out_t = prevent_orphan_word(out_t) if use_orphan else out_t
                # Chỉ giữ in đậm mốc tổng ở Table 3 KTCĐBB nếu file gốc in đậm mốc I/II; các bảng KTCN PB / KTT / KQKT luôn chữ thường!
                keep_t_bold = (
                    table_role == "practice_6col"
                    and col_idx == 1
                    and bool(eff_rules.get("p2_practice_time_summary_bold", False))
                    and bool(it.get("bold"))
                )
                r = p.add_run(out_t)
                _set_run_font(r, page_cfg["font_name"], size_pt, bold=keep_t_bold, italic=it.get("italic", False))

            # ---- 3. CỘT NỘI DUNG (Col 0) CỦA BẢNG 6 CỘT ÔN LUYỆN / LUYỆN TẬP (Table 3 & Table 11) ----
            elif table_role == "practice_6col" and col_idx == 0:
                # Theo mẫu Table 3 & Table 11: CHỈ in đậm 'I. Hướng dẫn ôn luyện/luyện tập' và 'II. Thực hành ôn luyện/luyện tập'.
                # Toàn bộ các mục con liệt kê nội dung bên dưới (1. Nghiên cứu..., I. Những hiện tượng lộ..., II. Những hoạt động...) đều CHỮ THƯỜNG!
                is_phase_hdr = bool(_PRACTICE_PHASE_HDR_RE.match(txt))
                if is_phase_hdr:
                    out_t = _strip_single_period(txt)
                    r = p.add_run(prevent_orphan_word(out_t) if use_orphan else out_t)
                    _set_run_font(r, page_cfg["font_name"], size_pt, bold=True, italic=False)
                else:
                    out_t = _ensure_period(txt) if (len(txt) >= 24 and not _is_dot_leader_only(txt)) else txt
                    r = p.add_run(prevent_orphan_word(out_t) if use_orphan else out_t)
                    _set_run_font(r, page_cfg["font_name"], size_pt, bold=False, italic=False)

            # ---- 4. CỘT 0 CỦA BẢNG 4 CỘT HỢP LUYỆN ĐẠI ĐỘI (Table 15) ----
            elif table_role == "hldd_4col" and col_idx == 0:
                if kind == "alpha_sub" or _is_dot_leader_only(txt) or re.match(r"^\d+[\.\)]\s*[\.\s…]*$", txt):
                    r = p.add_run(prevent_orphan_word(txt) if use_orphan else txt)
                    _set_run_font(r, page_cfg["font_name"], size_pt, bold=False, italic=False)
                elif kind in ("upper_alpha", "roman", "num_item") or (txt == txt.upper() and any(ch.isalpha() for ch in txt)):
                    r = p.add_run(prevent_orphan_word(txt) if use_orphan else txt)
                    _set_run_font(r, page_cfg["font_name"], size_pt, bold=True, italic=False)
                else:
                    r = p.add_run(prevent_orphan_word(txt) if use_orphan else txt)
                    _set_run_font(r, page_cfg["font_name"], size_pt, bold=False, italic=False)

            # ---- 5. CÁC CỘT NỘI DUNG / PHƯƠNG PHÁP CHÍNH (Table 10, Table 17, Table 2, Table 13, Table 5 Col 2...) ----
            elif it.get("cell_heading"):
                out_t = _strip_single_period(txt)
                inl_body = (it.get("inline_body") or "").strip()
                if inl_body:
                    r1 = p.add_run(f"{out_t}: ")
                    _set_run_font(r1, page_cfg["font_name"], size_pt, bold=True, italic=False)
                    b_txt = _ensure_period(inl_body)
                    r2 = p.add_run(prevent_orphan_word(b_txt) if use_orphan else b_txt)
                    _set_run_font(r2, page_cfg["font_name"], size_pt, bold=False, italic=False)
                else:
                    # Tiêu đề trong ô bảng luôn căn trái (hoặc giữ căn giữa) để không bị giãn chữ khi xuống dòng
                    if p.alignment == WD_ALIGN_PARAGRAPH.JUSTIFY:
                        p.alignment = WD_ALIGN_PARAGRAPH.LEFT
                    if n_lines > 1 and i == 0:
                        pf.keep_with_next = True
                    r = p.add_run(out_t)
                    _set_run_font(r, page_cfg["font_name"], size_pt, bold=not _is_dot_leader_only(out_t), italic=False)
            elif kind in ("roman", "upper_alpha", "kqkt_title", "centered_subbanner"):
                clean_h = _strip_single_period(txt) if kind == "roman" else txt
                if p.alignment == WD_ALIGN_PARAGRAPH.JUSTIFY:
                    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
                if n_lines > 1 and i < n_lines - 1:
                    pf.keep_with_next = True
                m_rom_dots = re.match(r"^((?:I|II|III|IV|V|VI|VII|VIII|IX|X|[A-D])\.)\s*(\.{3,})$", clean_h)
                if m_rom_dots:
                    r1 = p.add_run(m_rom_dots.group(1) + " ")
                    _set_run_font(r1, page_cfg["font_name"], size_pt, bold=True, italic=False)
                    r2 = p.add_run(m_rom_dots.group(2))
                    _set_run_font(r2, page_cfg["font_name"], size_pt, bold=False, italic=False)
                else:
                    r = p.add_run(clean_h)
                    _set_run_font(r, page_cfg["font_name"], size_pt, bold=True, italic=False)
            elif kind in ("vdhl", "vdhl_banner"):
                vd_bold = (table_role not in ("ctbcht_4col", "ltctpb_7col", "cntt_3col"))
                out_t = prevent_orphan_word(txt) if use_orphan else txt
                r = p.add_run(out_t)
                _set_run_font(r, page_cfg["font_name"], size_pt, bold=vd_bold, italic=False)
            elif kind == "num_item":
                m_num = re.match(r"^(\d+)\s*[\.\-\)]\s*(.+)$", txt)
                if m_num:
                    n_s, rest_s = m_num.group(1), m_num.group(2).strip()
                    m_colon = re.match(r"^([^:]{2,45}?)\s*:\s*(.+)$", rest_s)
                    if _is_dot_leader_only(rest_s):
                        r1 = p.add_run(f"{n_s}. ")
                        _set_run_font(r1, page_cfg["font_name"], size_pt, bold=bool(it.get("bold")), italic=False)
                        r2 = p.add_run(rest_s)
                        _set_run_font(r2, page_cfg["font_name"], size_pt, bold=False, italic=False)
                    elif m_colon and _KNOWN_SUB_PREFIX_RE.match(m_colon.group(1)) and not _is_dot_leader_only(m_colon.group(2)):
                        r1 = p.add_run(f"{n_s}. {m_colon.group(1).strip()}: ")
                        _set_run_font(r1, page_cfg["font_name"], size_pt, bold=True, italic=False)
                        b_txt = _ensure_period(m_colon.group(2).strip())
                        r2 = p.add_run(prevent_orphan_word(b_txt) if use_orphan else b_txt)
                        _set_run_font(r2, page_cfg["font_name"], size_pt, bold=False, italic=False)
                    elif _KNOWN_SUB_PREFIX_RE.match(rest_s) or (len(rest_s) <= 58 and (it.get("bold") or table_role == "ktcdbb_5col")):
                        out_t = f"{n_s}. {_strip_heading_punct(rest_s)}"
                        if n_lines > 1 and i < n_lines - 1:
                            pf.keep_with_next = True
                        r = p.add_run(prevent_orphan_word(out_t) if use_orphan else out_t)
                        _set_run_font(r, page_cfg["font_name"], size_pt, bold=True, italic=False)
                    else:
                        r1 = p.add_run(f"{n_s}. ")
                        _set_run_font(r1, page_cfg["font_name"], size_pt, bold=True, italic=False)
                        b_txt = _ensure_period(rest_s)
                        r2 = p.add_run(prevent_orphan_word(b_txt) if use_orphan else b_txt)
                        _set_run_font(r2, page_cfg["font_name"], size_pt, bold=False, italic=False)
                else:
                    r = p.add_run(txt)
                    _set_run_font(r, page_cfg["font_name"], size_pt, bold=it.get("bold", False))
            elif kind == "alpha_sub":
                m_a = _ALPHA_SUB_RE.match(txt)
                if m_a:
                    let_a, rest_a = m_a.group(1).lower(), m_a.group(2).strip()
                    if _is_dot_leader_only(rest_a):
                        out_a = f"{let_a}) {rest_a}"
                    elif ":" not in rest_a and len(rest_a) <= 68:
                        rest_a = _strip_single_period(rest_a) + ":"
                        out_a = f"{let_a}) {rest_a}"
                    elif ":" in rest_a and not rest_a.endswith(":") and not _is_dot_leader_only(rest_a.split(":", 1)[1]):
                        rest_a = _ensure_period(rest_a)
                        out_a = f"{let_a}) {rest_a}"
                    else:
                        out_a = f"{let_a}) {rest_a}"
                else:
                    out_a = txt
                r = p.add_run(prevent_orphan_word(out_a) if use_orphan else out_a)
                _set_run_font(r, page_cfg["font_name"], size_pt, bold=False, italic=False)
            else:
                # Tiêu đề IN HOA ở đầu ô bảng (vd: "THỦ TỤC THAO TRƯỜNG, PHỔ BIẾN Ý ĐỊNH HUẤN LUYỆN", "NỘI DUNG HUẤN LUYỆN")
                is_upper_cell_title = (
                    i == 0
                    and len(txt) <= 85
                    and txt == txt.upper()
                    and any(ch.isalpha() for ch in txt)
                    and not txt.startswith(("-", "+", "*"))
                )
                if is_upper_cell_title:
                    out_t = _strip_single_period(txt)
                    if p.alignment == WD_ALIGN_PARAGRAPH.JUSTIFY:
                        p.alignment = WD_ALIGN_PARAGRAPH.LEFT
                    if n_lines > 1:
                        pf.keep_with_next = True
                    r = p.add_run(out_t)
                    _set_run_font(r, page_cfg["font_name"], size_pt, bold=True, italic=False)
                else:
                    # Nhãn vai trò trong ô Phương pháp: CHỈ in đậm khi dạng đó bật p2_table_method_role_bold (Dạng III KTCĐBB)!
                    m_role_lbl = re.match(
                        r"^([\-\+\*]\s*(?:Cán\s*bộ\s*huấn\s*luyện|Người\s*học|Phân\s*đội|Chiến\s*s[ĩỹ]|CBHL)\s*:)\s*(.+)$",
                        txt,
                        re.IGNORECASE,
                    )
                    if m_role_lbl and not _is_dot_leader_only(m_role_lbl.group(2)):
                        role_b = bool(eff_rules.get("p2_table_method_role_bold", False))
                        r1 = p.add_run(m_role_lbl.group(1) + " ")
                        _set_run_font(r1, page_cfg["font_name"], size_pt, bold=role_b, italic=False)
                        b_txt = _ensure_period(_cap_sentence_start(m_role_lbl.group(2).strip()))
                        r2 = p.add_run(prevent_orphan_word(b_txt) if use_orphan else b_txt)
                        _set_run_font(r2, page_cfg["font_name"], size_pt, bold=False, italic=False)
                    elif profile_id == "ktt" and table_role == "tt_outer_5col" and col_idx == 1 and _KTT_COL1_BOLD_RE.match(txt):
                        # Đặc thù Dạng XI (Kiểm tra tuần Table 17 Col 1): in đậm các tiêu đề khối/nhận xét chuẩn mẫu Trang 87
                        m_ktt_col = re.match(r"^([^:]{2,36}:)\s*(.+)$", txt)
                        if m_ktt_col and not _is_dot_leader_only(m_ktt_col.group(2)):
                            r1 = p.add_run(m_ktt_col.group(1) + " ")
                            _set_run_font(r1, page_cfg["font_name"], size_pt, bold=True, italic=False)
                            r2 = p.add_run(prevent_orphan_word(m_ktt_col.group(2).strip()) if use_orphan else m_ktt_col.group(2).strip())
                            _set_run_font(r2, page_cfg["font_name"], size_pt, bold=False, italic=False)
                        else:
                            out_t = prevent_orphan_word(txt) if use_orphan else txt
                            r = p.add_run(out_t)
                            _set_run_font(r, page_cfg["font_name"], size_pt, bold=True, italic=False)
                    else:
                        out_t = _ensure_period(txt) if txt.startswith(("-", "+")) else txt
                        out_t = prevent_orphan_word(out_t) if use_orphan else out_t
                        # Chỉ giữ in đậm cho dòng tiêu đề ngắn ở đầu ô Col 1 (vd 'Tiêu chuẩn 1:' hoặc tiêu đề phân mục)
                        keep_b = bool(it.get("bold", False)) and len(txt) <= 45 and (
                            table_role == "tt_outer_5col" and col_idx == 1 and i == 0 and not txt.startswith(("-", "+", "*"))
                        )
                        r = p.add_run(out_t)
                        _set_run_font(r, page_cfg["font_name"], size_pt, bold=keep_b, italic=it.get("italic", False))

        for dr_el in cloned_drawings:
            if dr_el.tag.endswith("}oMath") or dr_el.tag.endswith("}oMathPara"):
                p._p.append(dr_el)
            else:
                r_img = p.add_run()
                r_img._r.append(dr_el)


def _compute_preserved_table_widths(tbl_item: Dict[str, Any], profile: Dict[str, Any], printable_cm: float = 16.0) -> List[float]:
    num_cols = tbl_item["cols"]
    if tbl_item.get("is_kqkt") and num_cols == 8:
        if tbl_item.get("is_kqkt_standard_2tier"):
            return list(KQKT_8COL_WIDTHS)
        # Nếu bảng KQKT 8 cột có cấu trúc cột riêng (vd có cột CHỨC VỤ ở cột 4, NỘI DUNG ở cột 6): co giãn đúng tỷ lệ gốc về 16.0 cm!
        orig_kq = [w for w in tbl_item.get("orig_grid_cm", []) if w > 0.2]
        if len(orig_kq) == 8 and sum(orig_kq) > 4.0:
            scale = printable_cm / sum(orig_kq)
            scaled = [max(0.95, round(w * scale, 2)) for w in orig_kq]
            diff = round(printable_cm - sum(scaled), 2)
            widest_idx = max(range(8), key=lambda k: scaled[k])
            scaled[widest_idx] = round(scaled[widest_idx] + diff, 2)
            return scaled
        return list(KQKT_8COL_WIDTHS)

    p_cols = profile.get("table_cols")
    if p_cols and len(p_cols) == num_cols:
        return [w for _, w in p_cols]

    prac_cols = profile.get("practice_cols")
    if prac_cols and len(prac_cols) == num_cols:
        return [w for _, w in prac_cols]

    # Tận dụng tỷ lệ độ rộng cột gốc nếu hợp lệ và co giãn chuẩn về đúng 16.0 cm
    orig = [w for w in tbl_item.get("orig_grid_cm", []) if w > 0.2]
    if len(orig) == num_cols and sum(orig) > 4.0:
        scale = printable_cm / sum(orig)
        scaled = [max(0.95, round(w * scale, 2)) for w in orig]
        diff = round(printable_cm - sum(scaled), 2)
        widest_idx = max(range(num_cols), key=lambda k: scaled[k])
        scaled[widest_idx] = round(scaled[widest_idx] + diff, 2)
        return scaled

    defaults = {
        8: KQKT_8COL_WIDTHS,
        7: [2.0, 1.4, 2.1, 2.75, 2.75, 2.75, 2.25],
        6: [3.1, 1.6, 2.1, 1.9, 5.2, 2.1],
        5: [1.3, 7.3, 1.8, 3.4, 2.2],
        4: [2.6, 3.4, 7.8, 2.2],
        3: [2.8, 9.2, 4.0],
        2: [8.0, 8.0],
    }
    if num_cols in defaults:
        return list(defaults[num_cols])
    w_each = round(printable_cm / num_cols, 2)
    res = [w_each] * num_cols
    res[-1] = round(printable_cm - sum(res[:-1]), 2)
    return res


def _detect_header_row_count(rows_tc: List[List[Dict[str, Any]]]) -> int:
    if not rows_tc:
        return 0
    if len(rows_tc) >= 2:
        r0_has_merge = any(c["grid_span"] > 1 or c["v_merge"] == "restart" for c in rows_tc[0])
        r1_has_cont = any(c["v_merge"] == "continue" for c in rows_tc[1])
        if r0_has_merge and (r1_has_cont or len(rows_tc[1]) >= len(rows_tc[0])):
            # Kiểm tra dòng 1 không phải dòng dữ liệu dài
            r1_max_len = max((sum(len(p["text"]) for p in c["paras"]) for c in rows_tc[1]), default=0)
            if r1_max_len <= 36:
                return 2
        # Kiểm tra dòng thứ 2 là dòng đánh số cột "1 | 2 | 3 | 4..."
        r1_txts = ["".join(p["text"] for p in c["paras"]).strip() for c in rows_tc[1]]
        if r1_txts and all(t.isdigit() and int(t) == idx + 1 for idx, t in enumerate(r1_txts)):
            return 2
    return 1


def _render_preserved_table(doc: Document, tbl_item: Dict[str, Any], profile: Dict[str, Any],
                            page_cfg: Dict[str, Any], src_part=None):
    """
    Tái tạo chính xác cấu trúc bảng gốc (giữ 100% ô gộp ngang gridSpan, ô gộp dọc vMerge,
    nhiều đoạn văn và sơ đồ/hình ảnh trong ô), chuẩn hóa cột ngoài TT (cho KTCN PB / KTT),
    đậm/nhạt đúng từng dạng bảng trong 'giáo án mẫu.docx', viền 0.5pt và độ rộng 16.0 cm.
    """
    rows_tc = tbl_item["rows"]
    if not rows_tc:
        return
    printable_cm = round(page_cfg["width_cm"] - page_cfg["left_cm"] - page_cfg["right_cm"], 2)
    widths = _compute_preserved_table_widths(tbl_item, profile, printable_cm)
    header_rows = _detect_header_row_count(rows_tc)
    table_role = _classify_table_role(tbl_item, profile)
    pid = profile.get("id", "")
    rules = get_profile_rules(profile)

    # Kiểm tra dòng tiêu đề thứ 2 có phải dòng đánh số cột '1 | 2 | 3 | 4...' không
    has_col_num_subrow = False
    if header_rows == 2 and len(rows_tc) >= 2:
        r1_txts = ["".join(p["text"] for p in c["paras"]).strip() for c in rows_tc[1]]
        if r1_txts and all(tx.isdigit() and int(tx) == k + 1 for k, tx in enumerate(r1_txts)):
            has_col_num_subrow = True

    # Chuẩn hóa cột ngoài TT cho bảng 5 cột (KTCN Pháo binh Table 10, Kiểm tra tuần Table 17)
    if table_role == "tt_outer_5col":
        rows_tc = _normalize_tt_outer_rows(rows_tc, header_rows)

    # Phát hiện bảng gọn có vMerge (vd bảng 6 cột C. THỰC HÀNH ÔN LUYỆN) để không xẻ đôi qua 2 trang
    data_rows = rows_tc[header_rows:]
    total_body_chars = sum(len(p["text"]) for r in data_rows for c in r for p in c["paras"])
    is_compact_table = (1 <= len(data_rows) <= 5 and total_body_chars <= 1600)

    # Khởi tạo bảng rỗng và tự xây <w:tr>/<w:tc> để kiểm soát tuyệt đối gridSpan & vMerge
    t = doc.add_table(rows=0, cols=len(widths))
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    _set_table_borders_and_Padding(t)

    from docx.table import _Cell

    for r_i, tr_cells in enumerate(rows_tc):
        tr = OxmlElement("w:tr")
        t._tbl.append(tr)
        is_hd = r_i < header_rows
        is_num_sub = (r_i == 1 and has_col_num_subrow)
        if is_hd:
            _mark_header_row(tr)
        else:
            row_chars = sum(len(p["text"]) for c in tr_cells for p in c["paras"])
            max_cell_p = max((len(c["paras"]) for c in tr_cells), default=0)
            if is_compact_table or (row_chars <= 380 and max_cell_p <= 5):
                _mark_cant_split(tr)

        # Nếu là bảng gọn và hàng này có vMerge="restart" (nối xuống hàng kế tiếp), giữ dính cả cụm vMerge trên cùng 1 trang
        keep_row_with_next = (
            not is_hd
            and is_compact_table
            and r_i + 1 < len(rows_tc)
            and any(c["v_merge"] == "restart" for c in tr_cells)
        )

        for c_info in tr_cells:
            tc = OxmlElement("w:tc")
            tcPr = tc.get_or_add_tcPr()
            span = c_info["grid_span"]
            start_col = c_info["start_col"]
            v_merge = c_info["v_merge"]

            if span > 1:
                gs = OxmlElement("w:gridSpan")
                gs.set(qn("w:val"), str(span))
                tcPr.append(gs)
            if v_merge == "restart":
                vm = OxmlElement("w:vMerge")
                vm.set(qn("w:val"), "restart")
                tcPr.append(vm)
            elif v_merge == "continue":
                vm = OxmlElement("w:vMerge")
                tcPr.append(vm)

            if c_info.get("hide_top") or c_info.get("hide_bottom"):
                _set_tc_border_overrides(
                    tc,
                    hide_top=bool(c_info.get("hide_top")),
                    hide_bottom=bool(c_info.get("hide_bottom")),
                )

            p_empty = OxmlElement("w:p")
            tc.append(p_empty)
            tr.append(tc)

            if v_merge == "continue":
                p_obj = Paragraph(p_empty, doc)
                _apply_zero_spacing_pPr(p_obj, 1.12)
                if keep_row_with_next:
                    p_obj.paragraph_format.keep_with_next = True
                continue

            cell_obj = _Cell(tc, t)
            span_w = sum(widths[start_col: start_col + span]) if start_col < len(widths) else 2.5

            if is_hd:
                _set_tc_vcenter(tc)
                _fill_cell(
                    cell_obj, c_info["paras"], page_cfg,
                    size_pt=12.5, align=WD_ALIGN_PARAGRAPH.CENTER,
                    is_header_row=True, allow_orphan_fix=False,
                    src_part=src_part, dst_part=doc.part,
                    table_role=table_role, col_idx=start_col,
                    profile_id=pid, is_col_num_subrow=is_num_sub,
                    rules=rules,
                )
            else:
                cell_txt = " ".join(p["text"] for p in c_info["paras"]).strip()
                # Dòng tiêu đề phân khu trong bảng (vd: "LÝ THUYẾT", "LUYỆN TẬP, THẢO LUẬN", "ÔN LUYỆN", "KIỂM TRA", "NỘI DUNG HUẤN LUYỆN")
                is_banner = (
                    len(c_info["paras"]) == 1
                    and cell_txt.isupper()
                    and 3 <= len(cell_txt) <= 38
                    and span_w > 3.5
                    and not cell_txt.startswith(("-", "+"))
                    and not c_info["paras"][0].get("cell_heading")
                )
                if is_banner:
                    c_align = WD_ALIGN_PARAGRAPH.CENTER
                    c_info_mod = [dict(c_info["paras"][0], bold=True)]
                elif (table_role == "tt_outer_5col" and start_col == 0) or (span_w <= 2.0 and len(cell_txt) <= 22):
                    c_align = WD_ALIGN_PARAGRAPH.CENTER
                    c_info_mod = c_info["paras"]
                elif span_w <= 3.5:
                    # Yêu cầu bắt buộc: cột hẹp <= 3.5 cm căn trái (LEFT) và tắt \u00a0
                    c_align = WD_ALIGN_PARAGRAPH.LEFT
                    c_info_mod = c_info["paras"]
                else:
                    c_align = WD_ALIGN_PARAGRAPH.JUSTIFY
                    c_info_mod = c_info["paras"]

                _fill_cell(
                    cell_obj, c_info_mod, page_cfg,
                    size_pt=13.0, align=c_align,
                    is_header_row=False, allow_orphan_fix=(span_w > 3.5),
                    src_part=src_part, dst_part=doc.part,
                    table_role=table_role, col_idx=start_col,
                    profile_id=pid, force_keep_next=keep_row_with_next,
                    rules=rules,
                )

    _set_table_grid_only(t, widths)
    _attach_header_rows_to_first_data_row(t)


def _build_kqkt_table8(doc: Document, page_cfg: Dict[str, Any], profile: Optional[Dict[str, Any]] = None):
    """Chèn bảng KẾT QUẢ KIỂM TRA 8 cột 2 tầng tiêu đề gộp ô đúng riêng từng dạng giáo án Lữ đoàn 96."""
    rules = get_profile_rules(profile)
    kq_style = rules.get("p3_kqkt_header_style", "mixed_caps_name")

    _add_blank_enters(doc, 1, page_cfg)
    _add_p(doc, "KẾT QUẢ KIỂM TRA", page_cfg, bold=True, align=WD_ALIGN_PARAGRAPH.CENTER,
           keep_with_next=True, no_orphan=False)

    t8 = doc.add_table(rows=7, cols=8)
    t8.alignment = WD_TABLE_ALIGNMENT.CENTER
    _set_table_borders_and_Padding(t8)
    _mark_header_row(t8.rows[0])
    _mark_header_row(t8.rows[1])

    for ci in (0, 1, 2, 3, 4, 7):
        t8.cell(0, ci).merge(t8.cell(1, ci))
    t8.cell(0, 5).merge(t8.cell(0, 6))

    if kq_style == "mixed_dldn":
        headers = {0: "TT", 1: "Họ và tên", 2: "Cấp bậc", 3: "Đơn vị", 4: "Nội dung kiểm tra", 5: "Kết quả kiểm tra", 7: "Ghi chú"}
        sub_hdrs = ((5, "Điểm"), (6, "XL"))
    elif kq_style == "upper_cb_dv":
        headers = {0: "TT", 1: "HỌ VÀ TÊN", 2: "CB", 3: "ĐV", 4: "NỘI DUNG KIỂM TRA", 5: "KẾT QUẢ KIỂM TRA", 7: "GHI CHÚ"}
        sub_hdrs = ((5, "ĐIỂM"), (6, "XẾP LOẠI"))
    elif kq_style == "upper_full":
        headers = {0: "TT", 1: "HỌ VÀ TÊN", 2: "CẤP BẬC", 3: "ĐƠN VỊ", 4: "NỘI DUNG KIỂM TRA", 5: "KẾT QUẢ KIỂM TRA", 7: "GHI CHÚ"}
        sub_hdrs = ((5, "ĐIỂM"), (6, "XẾP LOẠI"))
    else:
        headers = {0: "TT", 1: "HỌ VÀ TÊN", 2: "Cấp bậc", 3: "Đơn vị", 4: "Nội dung kiểm tra", 5: "Kết quả kiểm tra", 7: "Ghi chú"}
        sub_hdrs = ((5, "Điểm"), (6, "XL"))

    for ci, lbl in headers.items():
        c = t8.cell(0, ci)
        c.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        _fill_cell(c, [{"text": lbl, "bold": True}], page_cfg, size_pt=12.5,
                   align=WD_ALIGN_PARAGRAPH.CENTER, is_header_row=True, allow_orphan_fix=False,
                   table_role="kqkt", col_idx=ci, rules=rules)
        c.paragraphs[0].paragraph_format.keep_with_next = True

    sub_sz = 12.0 if kq_style in ("upper_cb_dv", "upper_full") else 12.5
    for ci, lbl in sub_hdrs:
        c = t8.cell(1, ci)
        c.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        _fill_cell(c, [{"text": lbl, "bold": True}], page_cfg, size_pt=sub_sz,
                   align=WD_ALIGN_PARAGRAPH.CENTER, is_header_row=True, allow_orphan_fix=False,
                   table_role="kqkt", col_idx=ci, rules=rules)
        c.paragraphs[0].paragraph_format.keep_with_next = True

    for r in range(2, 7):
        _fill_cell(t8.cell(r, 0), [{"text": f"0{r - 1}"}], page_cfg, size_pt=13.0,
                   align=WD_ALIGN_PARAGRAPH.CENTER, allow_orphan_fix=False, table_role="kqkt", col_idx=0, rules=rules)
        for ci in range(1, 8):
            _fill_cell(t8.cell(r, ci), [], page_cfg, size_pt=13.0,
                       align=WD_ALIGN_PARAGRAPH.LEFT, allow_orphan_fix=False, table_role="kqkt", col_idx=ci, rules=rules)

    _set_table_grid_only(t8, KQKT_8COL_WIDTHS)
    _attach_header_rows_to_first_data_row(t8)


def _build_dnctpb_signal_table4(doc: Document, lines: List[Dict[str, Any]], page_cfg: Dict[str, Any]):
    """Bảng 4 cột TÍN HIỆU HIỆP ĐỒNG (gộp ngang TÍN HIỆU -> VTĐ | HTĐ | PH) đặc thù của ĐNCT Pháo binh."""
    widths = [4.6, 3.8, 3.8, 3.8]
    data_rows = max(4, len(lines))
    t = doc.add_table(rows=2 + data_rows, cols=4)
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    _set_table_borders_and_Padding(t)
    _mark_header_row(t.rows[0])
    _mark_header_row(t.rows[1])

    t.cell(0, 0).merge(t.cell(1, 0))
    t.cell(0, 1).merge(t.cell(0, 3))

    t.cell(0, 0).vertical_alignment = WD_ALIGN_VERTICAL.CENTER
    _fill_cell(t.cell(0, 0), [{"text": "NỘI DUNG", "bold": True}], page_cfg, size_pt=12.5,
               align=WD_ALIGN_PARAGRAPH.CENTER, is_header_row=True, allow_orphan_fix=False)
    t.cell(0, 1).vertical_alignment = WD_ALIGN_VERTICAL.CENTER
    _fill_cell(t.cell(0, 1), [{"text": "TÍN HIỆU", "bold": True}], page_cfg, size_pt=12.5,
               align=WD_ALIGN_PARAGRAPH.CENTER, is_header_row=True, allow_orphan_fix=False)
    for ci, lbl in ((1, "VTĐ"), (2, "HTĐ"), (3, "PH")):
        t.cell(1, ci).vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        _fill_cell(t.cell(1, ci), [{"text": lbl, "bold": True}], page_cfg, size_pt=12.5,
                   align=WD_ALIGN_PARAGRAPH.CENTER, is_header_row=True, allow_orphan_fix=False)

    for idx in range(data_rows):
        row = t.rows[2 + idx]
        if idx < len(lines):
            parts = [x.strip() for x in re.split(r"[\|;]|(?:\s+-\s+)", lines[idx]["text"].lstrip("-+ ")) if x.strip()]
            for ci in range(4):
                val = [{"text": parts[ci]}] if ci < len(parts) else []
                _fill_cell(row.cells[ci], val, page_cfg, size_pt=13.0, align=WD_ALIGN_PARAGRAPH.LEFT)
        else:
            for ci in range(4):
                _fill_cell(row.cells[ci], [], page_cfg, size_pt=13.0, align=WD_ALIGN_PARAGRAPH.LEFT)

    _set_table_grid_only(t, widths)
    _attach_header_rows_to_first_data_row(t)


def _build_dnctpb_callsign_table2(doc: Document, lines: List[Dict[str, Any]], page_cfg: Dict[str, Any]):
    """Bảng 2 cột MẬT DANH CHỈ HUY đặc thù của ĐNCT Pháo binh."""
    widths = [8.0, 8.0]
    data_rows = max(4, len(lines))
    t = doc.add_table(rows=1 + data_rows, cols=2)
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    _set_table_borders_and_Padding(t)
    _mark_header_row(t.rows[0])

    for ci, lbl in ((0, "TÊN NGƯỜI CHỈ HUY VÀ ĐƠN VỊ"), (1, "MẬT DANH")):
        t.rows[0].cells[ci].vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        _fill_cell(t.rows[0].cells[ci], [{"text": lbl, "bold": True}], page_cfg, size_pt=12.5,
                   align=WD_ALIGN_PARAGRAPH.CENTER, is_header_row=True, allow_orphan_fix=False)

    for idx in range(data_rows):
        row = t.rows[1 + idx]
        if idx < len(lines):
            raw = lines[idx]["text"].lstrip("-+ ").strip()
            parts = [x.strip() for x in re.split(r"[:\|]|(?:\s+-\s+)", raw, maxsplit=1) if x.strip()]
            _fill_cell(row.cells[0], [{"text": parts[0]}] if parts else [], page_cfg, size_pt=13.0, align=WD_ALIGN_PARAGRAPH.LEFT)
            _fill_cell(row.cells[1], [{"text": parts[1]}] if len(parts) > 1 else [], page_cfg, size_pt=13.0, align=WD_ALIGN_PARAGRAPH.CENTER)
        else:
            _fill_cell(row.cells[0], [], page_cfg, size_pt=13.0)
            _fill_cell(row.cells[1], [], page_cfg, size_pt=13.0)

    _set_table_grid_only(t, widths)
    _attach_header_rows_to_first_data_row(t)


# ============================================================================
# 8. RENDER ĐOẠN VĂN CHUẨN HÓA ĐỒNG BỘ CHO CẢ PHẦN 1, PHẦN 2 VÀ PHẦN 3
# ============================================================================

def _detect_roman_section_type(heading_txt: str) -> str:
    h = heading_txt.upper().strip()
    if h.startswith("MỤC ĐÍCH"):
        return "muc_dich"
    if h.startswith("NỘI DUNG"):
        return "noi_dung"
    if h.startswith("THỜI GIAN"):
        return "thoi_gian"
    if h.startswith("TỔ CHỨC"):
        return "to_chuc_pp"
    if h.startswith("ĐỊA ĐIỂM"):
        return "dia_diem"
    if "BẢO ĐẢM" in h:
        return "bao_dam"
    if h.startswith("THÀNH PHẦN"):
        return "thanh_phan"
    if h.startswith("TÌNH HUỐNG CHUNG"):
        return "tinh_huong_chung"
    if h.startswith(("HẠ KHOA MỤC", "PHỔ BIẾN Ý ĐỊNH", "NÊU TÌNH HUỐNG", "LUYỆN TẬP")):
        return "flat_list_section"
    if h.startswith("NHẬN XÉT"):
        return "nhan_xet"
    return "other"


def _is_pure_date_hour_fragment(s: str) -> bool:
    """Kiểm tra phần dính sau '2. Thời gian thực hành huấn luyện:' có phải cụm '...giờ, ngày...tháng...năm...' thừa không."""
    st = s.strip().rstrip(".")
    if not st:
        return False
    return bool(
        re.fullmatch(
            r"[\.\s]*(?:từ[\.\s\d:hgiờđến,]+)?(?:[\.\d]{0,4}\s*(?:giờ|h)[\.\s\d,]*)?"
            r"ngày[\.\s\d\/\-]*tháng[\.\s\d\/\-]*(?:năm[\.\s\d]*)?",
            st,
            flags=re.IGNORECASE,
        )
    )


def _sub_heading_needs_colon(sub_title: str, cur_roman_sec: str, section_name: str,
                             profile: Optional[Dict[str, Any]]) -> Optional[bool]:
    """
    Trả về True (BẮT BUỘC có ':'), False (BẮT BUỘC bỏ ':'), hoặc None (không rõ -> theo ngữ cảnh)
    dựa trực tiếp trên bộ quy tắc riêng `rules` của từng dạng trong 11 dạng giáo án Lữ đoàn 96.
    """
    rules = get_profile_rules(profile)
    pid = (profile or {}).get("id", "")
    st_low = sub_title.lower().strip()

    # 1. Thời gian thực hành & Thời gian chuẩn bị
    if re.match(r"^thời\s*gian\s*thực\s*hành\b", st_low):
        return True
    if re.match(r"^thời\s*gian\s*chuẩn\s*bị\b", st_low):
        return bool(rules["p1_tg_chuanbi_colon"])

    # 2. Mục đích / Yêu cầu (V, VI, IX = True; các dạng khác = False)
    if re.match(r"^(?:mục\s*đích|yêu\s*cầu)\b", st_low):
        if section_name == "part3":
            return False
        return bool(rules["p1_muc_dich_colon"])

    # 3. VI. BẢO ĐẢM — đối chiếu theo tên nghiệp vụ (tuyệt đối không đoán theo số thứ tự!)
    if cur_roman_sec == "bao_dam":
        if re.search(r"bảo\s*đảm\s*an\s*toàn", st_low):
            return bool(rules["p1_baodam_3_colon"])
        if re.search(r"bồi\s*dưỡng\s*cán\s*bộ|đội\s*mẫu|phục\s*vụ|sinh\s*hoạt|hoạt\s*động\s*thao\s*trường", st_low):
            return bool(rules["p1_baodam_456_colon"])
        if re.search(r"cán\s*bộ\s*huấn\s*luyện|tài\s*liệu", st_low):
            return bool(rules["p1_baodam_1_colon"])
        if re.search(r"phân\s*đội|vật\s*chất", st_low):
            return bool(rules["p1_baodam_2_colon"])
        return None

    # 4. Phần 2 ĐLQLBĐ mục I. NỘI DUNG HUẤN LUYỆN: 1. Thời gian:, 2. Phương pháp:, 3. Ý nghĩa:, 4. Nội dung:
    if section_name == "part2" and pid == "dlqlbd" and cur_roman_sec == "noi_dung" and st_low in ("thời gian", "phương pháp", "ý nghĩa", "nội dung"):
        return True

    # 5. Phần 2 Dạng X (KHTQGA) III. NHẬN XÉT: dùng dấu '.' thay vì ':'
    if section_name == "part2" and cur_roman_sec == "nhan_xet" and rules.get("p2_nhanxet_keep_period"):
        return False

    # 6. Các tiểu mục số chuẩn luôn không có ':' (trừ trong Tình huống chung)
    if re.match(
        r"^(?:tổ\s*chức|phương\s*pháp(?:\s*(?:luyện\s*tập|sửa\s*tập|thảo\s*luận))?|"
        r"nội\s*dung\s*(?:luyện\s*tập|thảo\s*luận)|tập\s*hợp|quy\s*định|phổ\s*biến|"
        r"kiểm\s*tra\s*bài\s*cũ|hạ\s*đạt|động\s*tác|câu\s*hỏi|đáp\s*án)\b",
        st_low,
    ):
        if cur_roman_sec == "tinh_huong_chung":
            return True
        return False

    if cur_roman_sec in ("dia_diem", "thanh_phan", "tinh_huong_chung", "nhan_xet"):
        return True
    if re.match(r"^(?:điểm\s*mạnh|điểm\s*yếu|hạn\s*chế|nguyên\s*nhân|biện\s*pháp|điểm\s*đứng)\b", st_low):
        return True
    return None


def _render_structured_items(doc: Document, items: List[Dict[str, Any]], profile: Dict[str, Any],
                             page_cfg: Dict[str, Any], first_break: bool = False,
                             section_name: str = "part1", convert_tables: bool = True,
                             src_part=None):
    """
    Chuẩn hóa theo đúng bộ quy tắc riêng (`rules`) của từng dạng trong 11 dạng giáo án Lữ đoàn 96
    cho cả Phần 1, Phần 2 và Phần 3.
    """
    cur_roman_sec = "other"
    last_p1_roman = ""
    tg_sub = 0  # 1: Thời gian chuẩn bị | 2: Thời gian thực hành
    eff_time_tab_cm = page_cfg["time_tab_cm"]
    expect_part2_topic_banner = False
    pid = profile.get("id", "")
    rules = get_profile_rules(profile)
    item_style = profile.get("content_item_style", "number")
    fi = page_cfg["first_line_cm"]

    idx = 0
    n_items = len(items)
    while idx < n_items:
        it = items[idx]
        pb = (first_break and idx == 0)
        cur_pos = idx
        idx += 1

        if it["type"] == "table":
            expect_part2_topic_banner = False
            _render_preserved_table(doc, it, profile, page_cfg, src_part=src_part)
            if idx < n_items and items[idx]["type"] == "para":
                _add_blank_enters(doc, 1, page_cfg)
            continue

        raw_drawings = it.get("drawings") or []
        cloned_drawings = [_copy_xml_with_rels(d, src_part, doc.part) for d in raw_drawings]

        if it["kind"] == "drawing_only":
            _add_p(doc, "", page_cfg, align=WD_ALIGN_PARAGRAPH.CENTER, page_break_before=pb,
                   no_orphan=False, extra_drawings=cloned_drawings)
            continue

        if it["kind"] == "full_dot_line":
            _add_p(doc, it["text"], page_cfg, bold=False, align=WD_ALIGN_PARAGRAPH.LEFT,
                   first_line_cm=0, page_break_before=pb, no_orphan=False, extra_drawings=cloned_drawings)
            continue

        t = it["text"]
        tl = t.lower()

        # 1. Tiêu đề Phần một / Phần hai / Phần ba (hỗ trợ tiêu đề 2 dòng đặc thù Dạng X KHTQGA)
        if it["kind"] == "part":
            cur_roman_sec = "other"
            last_p1_roman = ""
            tg_sub = 0
            expect_part2_topic_banner = False
            m_pt = _match_top_part(t)
            if m_pt:
                p_lbl_raw = m_pt.group(1).lower()
                p_word = {"1": "một", "2": "hai", "3": "ba"}.get(p_lbl_raw, p_lbl_raw)
                rest_pt = _strip_single_period((m_pt.group(2) or "").strip())
                if rest_pt:
                    part_prefix = f"Phần {p_word}"
                    part_sub = rest_pt.upper()
                    norm_part = f"{part_prefix}: {part_sub}"
                else:
                    default_key = "part1_title" if p_word == "một" else "part2_title" if p_word == "hai" else "part3_title"
                    norm_part = profile.get(default_key) or f"Phần {p_word}"
                    if ":" in norm_part:
                        part_prefix, part_sub = [x.strip() for x in norm_part.split(":", 1)]
                    else:
                        part_prefix, part_sub = norm_part, ""
            else:
                norm_part = t
                part_prefix, part_sub = t, ""

            if rules.get("part_title_two_lines") and part_sub:
                _add_p(doc, part_prefix, page_cfg, bold=True, align=WD_ALIGN_PARAGRAPH.CENTER,
                       first_line_cm=0, page_break_before=pb, keep_with_next=True, no_orphan=False)
                _add_p(doc, part_sub.upper(), page_cfg, bold=True, align=WD_ALIGN_PARAGRAPH.CENTER,
                       first_line_cm=0, keep_with_next=True, no_orphan=False, extra_drawings=cloned_drawings)
            else:
                _add_p(doc, norm_part, page_cfg, bold=True, align=WD_ALIGN_PARAGRAPH.CENTER,
                       first_line_cm=0, page_break_before=pb, keep_with_next=True,
                       no_orphan=False, extra_drawings=cloned_drawings)
            _add_blank_enters(doc, 1, page_cfg)
            continue

        # 1a. Phân mục 'Phần 1: Hành, trú quân' / 'Phần 2: ...' bên trong Phần hai Dạng V (ĐNCT PB) — IN ĐẬM thụt đầu dòng, không ngắt trang
        if it["kind"] == "phan_sub":
            expect_part2_topic_banner = False
            _add_p(doc, _strip_single_period(t), page_cfg, bold=True, align=WD_ALIGN_PARAGRAPH.JUSTIFY,
                   first_line_cm=fi, page_break_before=pb, keep_with_next=True,
                   no_orphan=False, extra_drawings=cloned_drawings)
            continue

        # 1b. Tiêu đề căn giữa: KẾT QUẢ KIỂM TRA, Nhận xét kết thúc huấn luyện, Ý ĐỊNH HUẤN LUYỆN (dưới Buổi 1), Buổi 1:...
        if it["kind"] in ("kqkt_title", "centered_subbanner", "session_title"):
            expect_part2_topic_banner = False
            _add_p(doc, _strip_single_period(t), page_cfg, bold=True, align=WD_ALIGN_PARAGRAPH.CENTER,
                   first_line_cm=0, page_break_before=pb, keep_with_next=True,
                   no_orphan=False, extra_drawings=cloned_drawings)
            continue

        if it["kind"] == "vdhl_banner":
            m_vb = re.match(r"^(Vấn\s*đề\s*huấn\s*luy[ệê]n\s*\d+)\s*[:\-]?\s*(.*)$", t, re.IGNORECASE)
            vb_head = re.sub(r"luyên", "luyện", m_vb.group(1), flags=re.IGNORECASE) if m_vb else _strip_heading_punct(t)
            vb_tail = (m_vb.group(2) or "").strip() if m_vb else ""
            if vb_tail.startswith(".") and not vb_tail.startswith(".."):
                vb_tail = vb_tail[1:].strip()
            if section_name == "part2" and pid in ("dnctpb", "ltctpb"):
                full_vb = f"{vb_head}: {_strip_single_period(vb_tail)}" if vb_tail else vb_head
                _add_p(doc, full_vb, page_cfg, bold=False, align=WD_ALIGN_PARAGRAPH.JUSTIFY,
                       first_line_cm=fi, page_break_before=pb, no_orphan=False, extra_drawings=cloned_drawings)
            else:
                _add_p(doc, vb_head, page_cfg, bold=True, align=WD_ALIGN_PARAGRAPH.CENTER,
                       first_line_cm=0, page_break_before=pb, keep_with_next=True,
                       no_orphan=False, extra_drawings=cloned_drawings if not vb_tail else None)
                if vb_tail and not _is_dot_leader_only(vb_tail):
                    _add_p(doc, _strip_single_period(vb_tail).upper(), page_cfg, bold=True, align=WD_ALIGN_PARAGRAPH.CENTER,
                           first_line_cm=0, keep_with_next=True, no_orphan=False, extra_drawings=cloned_drawings)
                    expect_part2_topic_banner = False
                else:
                    expect_part2_topic_banner = True
            continue

        # 1c. Dòng tên chuyên đề/động tác IN HOA đứng ngay sau 'I. NỘI DUNG HUẤN LUYỆN' / 'Vấn đề huấn luyện N' ở Phần 2 văn xuôi
        if (
            expect_part2_topic_banner
            and section_name == "part2"
            and it["kind"] == "body"
            and not t.startswith(("-", "+", "*"))
            and (t == t.upper() or it.get("orig_center") or it.get("bold") or _is_dot_leader_only(t))
            and len(t) <= 180
        ):
            expect_part2_topic_banner = False
            banner_out = t if _is_dot_leader_only(t) else _strip_single_period(t)
            _add_p(doc, banner_out, page_cfg, bold=not _is_dot_leader_only(t), align=WD_ALIGN_PARAGRAPH.CENTER,
                   first_line_cm=0, page_break_before=pb, keep_with_next=True,
                   no_orphan=False, extra_drawings=cloned_drawings)
            continue
        expect_part2_topic_banner = False

        # 2. Tiêu đề số La Mã (I., II., III., IV., V., VI., VII...)
        m_rom = _ROMAN_ANY_RE.match(t)
        if m_rom:
            roman_num = m_rom.group(1).upper()
            heading_txt = _strip_heading_punct(m_rom.group(2))
            trailing = (m_rom.group(3) or "").strip()
            tg_sub = 0

            m_paren = re.match(r"^([^\(]+?)(\s*\([^\)]+\))$", heading_txt)
            if section_name in ("part1", "part3"):
                heading_out = (m_paren.group(1).upper() + m_paren.group(2)) if m_paren else heading_txt.upper()
            else:
                heading_out = heading_txt

            cur_roman_sec = _detect_roman_section_type(heading_txt)
            # Tự động sửa lỗi trùng số La Mã kinh điển ở Phần 1 (vd: III. THỜI GIAN -> III. TỔ CHỨC... -> IV.; VI. ĐỊA ĐIỂM sau IV. -> V.)
            if section_name == "part1":
                if cur_roman_sec == "to_chuc_pp" and roman_num == "III" and last_p1_roman == "III":
                    roman_num = "IV"
                elif cur_roman_sec == "dia_diem" and roman_num == "VI" and last_p1_roman == "IV":
                    roman_num = "V"
                last_p1_roman = roman_num

            if section_name == "part2" and cur_roman_sec == "noi_dung" and profile.get("part2_mode") == "prose":
                expect_part2_topic_banner = True

            # Phần 3 — III. THỜI GIAN theo quy tắc riêng từng dạng:
            #   - p3_tg_inline=True (IV CT BCHT, VII KTCN PB): giữ gọn 'III. THỜI GIAN: 00.10' trên 1 dòng (tự kéo mốc giờ ở dòng kế tiếp nếu nằm rời).
            #   - p3_tg_inline=False (I ĐLĐN, II ĐLQLBĐ, III KTCĐBB, VIII CNTT): luôn tách xuống dòng dưới!
            if section_name == "part3" and cur_roman_sec == "thoi_gian":
                if rules.get("p3_tg_inline"):
                    if not trailing and idx < n_items and items[idx]["type"] == "para":
                        nxt_t = items[idx]["text"].strip()
                        if (len(nxt_t) <= 22 and re.match(r"^(?:\d{1,2}\s*[\.:h]\s*(?:\d{2}|\.{2,})|\d+\s*(?:phút|giờ))", nxt_t, re.IGNORECASE)) or _is_dot_leader_only(nxt_t):
                            trailing = nxt_t
                            idx += 1
                    if trailing and (len(trailing) <= 22 or _is_dot_leader_only(trailing)):
                        t_clean = trailing if _is_dot_leader_only(trailing) else re.sub(
                            r"\b(\d{1,2})\s*[:h]\s*(\d{2})\b",
                            lambda x: f"{x.group(1).zfill(2)}.{x.group(2)}",
                            _strip_single_period(trailing),
                        )
                        _add_p_mixed(
                            doc,
                            [(f"{roman_num}. {heading_out}:", True, False), (f" {t_clean}", False, False)],
                            page_cfg, align=WD_ALIGN_PARAGRAPH.JUSTIFY, first_line_cm=fi,
                            page_break_before=pb, no_orphan=False, extra_drawings=cloned_drawings,
                        )
                        continue
                else:
                    _add_p(doc, f"{roman_num}. {heading_out}", page_cfg, bold=True,
                           align=WD_ALIGN_PARAGRAPH.JUSTIFY, first_line_cm=fi,
                           page_break_before=pb, keep_with_next=True, no_orphan=False,
                           extra_drawings=cloned_drawings if not trailing else None)
                    if trailing and not _is_dot_leader_only(trailing):
                        t_clean = re.sub(r"\b(\d{1,2})\s*[:h]\s*(\d{2})\b", lambda x: f"{x.group(1).zfill(2)}.{x.group(2)}", trailing)
                        out_tr = t_clean if re.match(r"^\d{1,2}[\.:]", t_clean) else _ensure_period(_cap_sentence_start(t_clean))
                        _add_p(doc, out_tr, page_cfg, bold=False,
                               align=WD_ALIGN_PARAGRAPH.JUSTIFY, first_line_cm=fi,
                               no_orphan=False, extra_drawings=cloned_drawings)
                    continue

            if m_paren and section_name == "part2":
                _add_p_mixed(
                    doc,
                    [(f"{roman_num}. {m_paren.group(1).strip()}", True, False), (m_paren.group(2), False, False)],
                    page_cfg, align=WD_ALIGN_PARAGRAPH.JUSTIFY, first_line_cm=fi,
                    page_break_before=pb, keep_with_next=True, no_orphan=False,
                    extra_drawings=cloned_drawings if not trailing else None,
                )
            else:
                _add_p(doc, f"{roman_num}. {heading_out}", page_cfg, bold=True,
                       align=WD_ALIGN_PARAGRAPH.JUSTIFY, first_line_cm=fi,
                       page_break_before=pb, keep_with_next=True, no_orphan=False,
                       extra_drawings=cloned_drawings if not trailing else None)

            if trailing and not _is_dot_leader_only(trailing):
                _add_p(doc, _ensure_period(_cap_sentence_start(trailing)), page_cfg, bold=False,
                       align=WD_ALIGN_PARAGRAPH.JUSTIFY, first_line_cm=fi,
                       extra_drawings=cloned_drawings)

            # Đặc thù Dạng 5 (ĐNCT Pháo binh): đóng bảng 4 cột Tín hiệu hiệp đồng & bảng 2 cột Mật danh chỉ huy nếu gốc là văn bản thuần
            if (
                section_name == "part1"
                and convert_tables
                and profile.get("has_signal_tables_part1")
                and re.match(r"^(?:TÍN\s*HIỆU\s*HIỆP\s*ĐỒNG|MẬT\s*DANH\s*CHỈ\s*HUY)", heading_txt, re.IGNORECASE)
            ):
                is_sig = heading_txt.upper().startswith("TÍN")
                if idx < n_items and items[idx]["type"] != "table":
                    collected = []
                    while idx < n_items and items[idx]["type"] == "para" and items[idx]["kind"] not in ("roman", "part"):
                        if not _is_dot_leader_only(items[idx]["text"]):
                            collected.append(items[idx])
                        idx += 1
                    if is_sig:
                        _build_dnctpb_signal_table4(doc, collected, page_cfg)
                    else:
                        _build_dnctpb_callsign_table2(doc, collected, page_cfg)
            continue

        # 2b. Đề mục chữ cái lớn (A. NỘI DUNG HUẤN LUYỆN, B. HƯỚNG DẪN LUYỆN TẬP, C. THỰC HÀNH ÔN LUYỆN, A. Mục đích, B. Yêu cầu)
        m_ua = _UPPER_LETTER_HEADING_RE.match(t)
        if m_ua:
            ua_let = m_ua.group(1).upper()
            ua_title = _strip_heading_punct(m_ua.group(2))
            ua_trail = (m_ua.group(3) or "").strip()
            if section_name == "part2" and "NỘI DUNG" in ua_title.upper() and profile.get("part2_mode") == "prose":
                expect_part2_topic_banner = True
            if pid == "khtqga" and ua_title.lower().startswith("yêu cầu"):
                cur_roman_sec = "flat_list_section"
            _add_p(doc, f"{ua_let}. {ua_title}", page_cfg, bold=True,
                   align=WD_ALIGN_PARAGRAPH.JUSTIFY, first_line_cm=fi,
                   page_break_before=pb, keep_with_next=True, no_orphan=False,
                   extra_drawings=cloned_drawings if not ua_trail else None)
            if ua_trail and not _is_dot_leader_only(ua_trail):
                _add_p(doc, _ensure_period(_cap_sentence_start(ua_trail)), page_cfg, bold=False,
                       align=WD_ALIGN_PARAGRAPH.JUSTIFY, first_line_cm=fi,
                       extra_drawings=cloned_drawings)
            continue

        # 3a. Mục con trong II. NỘI DUNG của Phần 1
        if section_name == "part1" and cur_roman_sec == "noi_dung" and not re.match(r"^[\-\+\*]?\s*trọng\s*tâm\b", tl):
            m_phan_sub = re.match(r"^(\d+)\s*[\.\-\)]\s*(Phần\s*\d+)\s*:\s*(.+)$", t, re.IGNORECASE)
            if m_phan_sub:
                p_num, p_lbl = m_phan_sub.group(1), m_phan_sub.group(2).strip()
                raw_pb = m_phan_sub.group(3).strip()
                p_body = raw_pb if _is_dot_leader_only(raw_pb) else _ensure_period(raw_pb)
                _add_p_mixed(
                    doc,
                    [(f"{p_num}. {p_lbl}:", True, False), (f" {p_body}", False, False)],
                    page_cfg, align=WD_ALIGN_PARAGRAPH.JUSTIFY, first_line_cm=fi,
                    page_break_before=pb, extra_drawings=cloned_drawings,
                )
                continue

            # Dạng V (ĐNCT PB) & Dạng VI (LTCT PB): '- Vấn đề huấn luyện 1: ...' (sửa cả thiếu dấu ':' như '- Vấn đề huấn luyện 1...........')
            m_dash_vdhl = re.match(r"^([\-\+])\s*(?:VĐHL|Vấn\s*đề\s*huấn\s*luy[ệê]n)\s*(\d+)\s*[:\-]?\s*(.*)$", t, re.IGNORECASE)
            if m_dash_vdhl and item_style == "phan_vdhl":
                v_num = m_dash_vdhl.group(2)
                raw_vb = (m_dash_vdhl.group(3) or "").strip()
                if raw_vb.startswith(".") and not raw_vb.startswith(".."):
                    raw_vb = raw_vb[1:].strip()
                vb_out = raw_vb if (not raw_vb or _is_dot_leader_only(raw_vb)) else _ensure_period(raw_vb)
                line_out = f"- Vấn đề huấn luyện {v_num}: {vb_out}" if vb_out else f"- Vấn đề huấn luyện {v_num}:"
                _add_p(
                    doc, line_out, page_cfg, bold=False,
                    align=WD_ALIGN_PARAGRAPH.JUSTIFY, first_line_cm=fi,
                    page_break_before=pb, extra_drawings=cloned_drawings,
                )
                continue

            m_ktt_sub = re.match(r"^(\d+)\s*[\.\-\)]\s*(Ôn\s*luyện|Kiểm\s*tra)\s*:\s*(.+)$", t, re.IGNORECASE)
            if m_ktt_sub and pid == "ktt":
                p_num, p_lbl = m_ktt_sub.group(1), m_ktt_sub.group(2).strip()
                raw_kb = m_ktt_sub.group(3).strip()
                p_body = raw_kb if _is_dot_leader_only(raw_kb) else _ensure_period(raw_kb)
                _add_p_mixed(
                    doc,
                    [(f"{p_num}. {p_lbl}:", True, False), (f" {p_body}", False, False)],
                    page_cfg, align=WD_ALIGN_PARAGRAPH.JUSTIFY, first_line_cm=fi,
                    page_break_before=pb, extra_drawings=cloned_drawings,
                )
                continue

            m_vdhl = re.match(r"^(?:VĐHL|Vấn\s*đề\s*huấn\s*luy[ệê]n)\s*(\d+)\s*[:\-]?\s*(.+)$", t, re.IGNORECASE)
            m_num = re.match(r"^(\d+)\s*[\.\-\)\:]\s*(.+)$", t)
            if m_vdhl or m_num:
                num_str = m_vdhl.group(1) if m_vdhl else m_num.group(1)
                raw_body = (m_vdhl.group(2) if m_vdhl else m_num.group(2)).strip()
                if m_vdhl and raw_body.startswith(".") and not raw_body.startswith(".."):
                    raw_body = raw_body[1:].strip()
                body_str = raw_body if _is_dot_leader_only(raw_body) else _ensure_period(raw_body)
                if item_style == "vdhl":
                    _add_p(
                        doc, f"VĐHL {num_str}: {body_str}", page_cfg, bold=False,
                        align=WD_ALIGN_PARAGRAPH.JUSTIFY, first_line_cm=fi,
                        page_break_before=pb, extra_drawings=cloned_drawings,
                    )
                elif item_style == "phan_vdhl" and m_vdhl:
                    _add_p(
                        doc, f"Vấn đề huấn luyện {num_str}: {body_str}", page_cfg, bold=False,
                        align=WD_ALIGN_PARAGRAPH.JUSTIFY, first_line_cm=fi,
                        page_break_before=pb, extra_drawings=cloned_drawings,
                    )
                else:
                    # 'number' hoặc 'phan_vdhl' với dòng đánh số '1., 2., 3., 4.' (vd dưới '* Chuyển trạng thái SSCĐ'): GIỮ NGUYÊN số đậm + nội dung thường!
                    _add_p_mixed(
                        doc,
                        [(f"{num_str}.", True, False), (f" {body_str}", False, False)],
                        page_cfg, align=WD_ALIGN_PARAGRAPH.JUSTIFY, first_line_cm=fi,
                        page_break_before=pb, extra_drawings=cloned_drawings,
                    )
                continue

        # 3b. Mục II. NỘI DUNG của Phần 3 theo đúng quy tắc `p3_qa_style` của từng dạng
        if section_name == "part3" and cur_roman_sec == "noi_dung":
            qa_style = rules.get("p3_qa_style", "num_bold_heading")
            if qa_style == "num_regular":
                m_p3_num = re.match(r"^(\d+)\s*[\.\-\)]\s*(.+)$", t)
                if m_p3_num:
                    n_q, b_q = m_p3_num.group(1), m_p3_num.group(2).strip()
                    out_q = f"{n_q}. {b_q}" if _is_dot_leader_only(b_q) else f"{n_q}. {_ensure_period(b_q)}"
                    _add_p(doc, out_q, page_cfg, bold=False, align=WD_ALIGN_PARAGRAPH.JUSTIFY,
                           first_line_cm=fi, page_break_before=pb, extra_drawings=cloned_drawings)
                    continue
            m_qa = re.match(r"^(?:(\d+)\s*[\.\-\)]\s*|[\-\+]\s*)?(Câu\s*hỏi(?:\s*\d+)?|Đáp\s*án)\s*:?\s*(.*)$", t, re.IGNORECASE)
            if m_qa and qa_style in ("dash_qa", "plain_qa", "cauhoi_num", "num_regular"):
                qa_lbl = m_qa.group(2).strip()
                qa_lbl = qa_lbl[0].upper() + qa_lbl[1:].lower()
                qa_body = (m_qa.group(3) or "").strip()
                bullet_pref = "- " if qa_style == "dash_qa" else ""
                if not qa_body and idx < n_items and items[idx]["type"] == "para" and items[idx]["kind"] == "body":
                    nxt_txt = items[idx]["text"].strip()
                    if not re.match(r"^(?:[\-\+]?\s*)?(?:Câu\s*hỏi|Đáp\s*án)\b", nxt_txt, re.IGNORECASE):
                        qa_body = nxt_txt
                        idx += 1
                out_qa = (
                    f"{bullet_pref}{qa_lbl}: {_ensure_period(qa_body)}"
                    if (qa_body and not _is_dot_leader_only(qa_body))
                    else f"{bullet_pref}{qa_lbl}: {qa_body}".rstrip()
                )
                _add_p(doc, out_qa, page_cfg, bold=False, align=WD_ALIGN_PARAGRAPH.JUSTIFY,
                       first_line_cm=fi, page_break_before=pb, extra_drawings=cloned_drawings)
                continue

        # 3c. Bỏ dòng ngày/giờ thừa đứng riêng ngay dưới '2. Thời gian thực hành huấn luyện:'
        if cur_roman_sec == "thoi_gian" and tg_sub == 2 and _is_pure_date_hour_fragment(t):
            continue

        # 4. Dòng Ngày ..... tháng ..... năm .... trong Thời gian chuẩn bị
        if not re.match(r"^\d+\s*[\.\-\)]", t):
            date_split = format_aligned_date_line(t)
            if date_split:
                left_lbl, right_date = date_split
                if cur_roman_sec == "thoi_gian" and tg_sub == 1 and rules.get("p1_tg_chuanbi_bullet", True) and not left_lbl.startswith(("-", "+")):
                    left_lbl = "- " + left_lbl
                if len(left_lbl) <= 34:
                    _add_p(
                        doc, f"{left_lbl}:\t{right_date}", page_cfg,
                        bold=False, italic=it["italic"],
                        align=WD_ALIGN_PARAGRAPH.LEFT,
                        first_line_cm=fi,
                        tab_stop_cm=page_cfg["date_tab_cm"],
                        page_break_before=pb,
                        no_orphan=False,
                        extra_drawings=cloned_drawings,
                    )
                else:
                    long_align = WD_ALIGN_PARAGRAPH.LEFT if len(left_lbl) <= 52 else WD_ALIGN_PARAGRAPH.JUSTIFY
                    _add_p(
                        doc, f"{left_lbl}: {right_date}", page_cfg,
                        bold=False, italic=it["italic"],
                        align=long_align,
                        first_line_cm=fi,
                        page_break_before=pb,
                        no_orphan=False,
                        extra_drawings=cloned_drawings,
                    )
                continue

        # 5. Dòng Thời gian trong III. THỜI GIAN -> dấu ':' nằm sát chữ bên trái, Tab cột số thời gian
        if cur_roman_sec == "thoi_gian" and not re.match(r"^\d+\s*[\.\-\)]", t):
            time_split = format_aligned_time_line(t)
            if time_split:
                left_lbl, time_val = time_split
                _add_p(
                    doc, f"{left_lbl}:\t{time_val}", page_cfg,
                    bold=False, italic=False,
                    align=WD_ALIGN_PARAGRAPH.LEFT,
                    first_line_cm=fi,
                    tab_stop_cm=eff_time_tab_cm,
                    page_break_before=pb,
                    no_orphan=False,
                    extra_drawings=cloned_drawings,
                )
                continue
            if t.endswith(":"):
                _add_p(
                    doc, t, page_cfg,
                    bold=False, italic=False,
                    align=WD_ALIGN_PARAGRAPH.LEFT,
                    first_line_cm=fi,
                    page_break_before=pb,
                    no_orphan=False,
                    extra_drawings=cloned_drawings,
                )
                continue

        # 5b. Trong IV. TỔ CHỨC VÀ PHƯƠNG PHÁP: nếu người soạn gõ nhầm 'a. Tổ chức:' / 'b. Phương pháp:' thì chuẩn hóa về '1. Tổ chức' / '2. Phương pháp'
        if cur_roman_sec == "to_chuc_pp":
            m_ab_tc = re.match(r"^[ab][\.\)]\s*(Tổ\s*chức|Phương\s*pháp)\b\s*[:\.]?\s*(.*)$", t, re.IGNORECASE)
            if m_ab_tc:
                lbl_tc = m_ab_tc.group(1).strip()
                num_tc = "1" if lbl_tc.lower().startswith("tổ") else "2"
                t = f"{num_tc}. {lbl_tc[0].upper() + lbl_tc[1:].lower()}" + (f": {m_ab_tc.group(2).strip()}" if m_ab_tc.group(2).strip() else "")

        # 6. Tiểu mục số (1., 2., 3...) — không bắt nhầm mốc thời gian/số thập phân đứng đầu dòng như '01.00', '00.30'!
        m_num_any = re.match(r"^(\d+)\s*(?:[\.\-\)]\s+|[\.](?!\d)|[\-\)](?!\d))(.+)$", t)
        if m_num_any:
            sub_num = m_num_any.group(1)
            rest_all = m_num_any.group(2).strip()

            # Theo dõi tiểu mục 1 / 2 trong III. THỜI GIAN
            if cur_roman_sec == "thoi_gian":
                if re.match(r"^Thời\s*gian\s*chuẩn\s*bị", rest_all, re.IGNORECASE):
                    tg_sub = 1
                elif re.match(r"^Thời\s*gian\s*thực\s*hành", rest_all, re.IGNORECASE):
                    tg_sub = 2
                    max_lbl_len = 0
                    look_i = idx
                    while look_i < n_items and items[look_i]["type"] == "para" and items[look_i]["kind"] not in ("roman", "part"):
                        ts = format_aligned_time_line(items[look_i]["text"])
                        if ts:
                            max_lbl_len = max(max_lbl_len, len(ts[0]))
                        look_i += 1
                    eff_time_tab_cm = 8.8 if (0 < max_lbl_len <= 36) else page_cfg["time_tab_cm"]

            # Danh sách liệt kê phẳng không in đậm (dưới 'II. HẠ KHOA MỤC', 'I. PHỔ BIẾN Ý ĐỊNH', 'III. NÊU TÌNH HUỐNG', 'V. LUYỆN TẬP', 'B. Yêu cầu' KHTQGA)
            if cur_roman_sec == "flat_list_section" and not it.get("bold"):
                out_flat = f"{sub_num}. {rest_all}" if _is_dot_leader_only(rest_all) else f"{sub_num}. {_ensure_period(rest_all)}"
                _add_p(
                    doc, out_flat, page_cfg, bold=False,
                    align=WD_ALIGN_PARAGRAPH.JUSTIFY, first_line_cm=fi,
                    page_break_before=pb, extra_drawings=cloned_drawings,
                )
                continue

            # Đặc thù Dạng X (KHTQGA) Phần 2 III. NHẬN XÉT KẾT THÚC...: 1. Hội ý chỉ huy., 2. Nhận xét., 3. CTV..., 4. Chỉ huy... Đậm giữ dấu '.'
            if section_name == "part2" and cur_roman_sec == "nhan_xet" and rules.get("p2_nhanxet_keep_period"):
                clean_nx = _strip_heading_punct(rest_all)
                _add_p(
                    doc, f"{sub_num}. {clean_nx}.", page_cfg, bold=True,
                    align=WD_ALIGN_PARAGRAPH.JUSTIFY, first_line_cm=fi,
                    page_break_before=pb, keep_with_next=True, no_orphan=False,
                    extra_drawings=cloned_drawings,
                )
                continue

            # Tiểu mục có phần chú thích không đậm trong ngoặc đơn (vd '1. Nội dung luyện tập (Trung đội trưởng chọn...)')
            m_title_paren = re.match(r"^([^\(:]{3,55}?)(\s*\([^\)]{12,}\))\s*[\.:]?\s*$", rest_all)
            if m_title_paren and "nếu có" not in m_title_paren.group(2).lower():
                _add_p_mixed(
                    doc,
                    [(f"{sub_num}. {m_title_paren.group(1).strip()}", True, False), (m_title_paren.group(2) + ".", False, False)],
                    page_cfg, align=WD_ALIGN_PARAGRAPH.JUSTIFY, first_line_cm=fi,
                    page_break_before=pb, keep_with_next=True, extra_drawings=cloned_drawings,
                )
                continue

            # Trường hợp có dấu ':' ngăn cách tiêu đề tiểu mục với nội dung phía sau
            m_colon_split = re.match(r"^([^:]{2,72}?)\s*:\s*(.*)$", rest_all)
            if m_colon_split and (_KNOWN_SUB_PREFIX_RE.match(m_colon_split.group(1)) or len(m_colon_split.group(1)) <= 48):
                sub_title = _strip_heading_punct(m_colon_split.group(1))
                trailing = m_colon_split.group(2).strip()

                # Bỏ cụm giờ/ngày tháng thừa ở '2. Thời gian thực hành huấn luyện:' và ở '1. Thời gian chuẩn bị' (trừ Dạng XI KTT)
                if cur_roman_sec == "thoi_gian" and tg_sub == 2 and _is_pure_date_hour_fragment(trailing):
                    trailing = ""
                elif cur_roman_sec == "thoi_gian" and tg_sub == 1 and not rules.get("p1_tg_chuanbi_keep_inline_date") and _is_pure_date_hour_fragment(trailing):
                    trailing = ""

                rule_colon = _sub_heading_needs_colon(sub_title, cur_roman_sec, section_name, profile)
                needs_colon = rule_colon if rule_colon is not None else True
                head_sfx = ":" if needs_colon else ""

                # Quy tắc riêng từng dạng cho mục số trong V. ĐỊA ĐIỂM:
                #   - I (ĐLĐN) & IV (CT BCHT): 'regular' (thường toàn dòng)
                #   - II (ĐLQLBĐ): 'num_bold_only' (chỉ đậm '1.', phần còn lại thường)
                #   - III, V, VI, IX: 'title_bold_colon' (đậm '1. Tiêu đề:', nội dung thường)
                if section_name == "part1" and cur_roman_sec == "dia_diem":
                    dd_style = rules.get("p1_dia_diem_num_style", "title_bold_colon")
                    tr_out = (
                        trailing if (not trailing or _is_dot_leader_only(trailing))
                        else _ensure_period(trailing)
                    )
                    if dd_style == "regular":
                        line_txt = f"{sub_num}. {sub_title}: {tr_out}" if tr_out else f"{sub_num}. {sub_title}:"
                        _add_p(doc, line_txt, page_cfg, bold=False, align=WD_ALIGN_PARAGRAPH.JUSTIFY,
                               first_line_cm=fi, page_break_before=pb, extra_drawings=cloned_drawings)
                    elif dd_style == "num_bold_only":
                        tail_s = f" {sub_title}: {tr_out}" if tr_out else f" {sub_title}:"
                        _add_p_mixed(doc, [(f"{sub_num}.", True, False), (tail_s, False, False)],
                                     page_cfg, align=WD_ALIGN_PARAGRAPH.JUSTIFY, first_line_cm=fi,
                                     page_break_before=pb, extra_drawings=cloned_drawings)
                    else:
                        if tr_out:
                            _add_p_mixed(doc, [(f"{sub_num}. {sub_title}:", True, False), (f" {tr_out}", False, False)],
                                         page_cfg, align=WD_ALIGN_PARAGRAPH.JUSTIFY, first_line_cm=fi,
                                         page_break_before=pb, extra_drawings=cloned_drawings)
                        else:
                            _add_p(doc, f"{sub_num}. {sub_title}:", page_cfg, bold=True, align=WD_ALIGN_PARAGRAPH.JUSTIFY,
                                   first_line_cm=fi, page_break_before=pb, keep_with_next=True, no_orphan=False,
                                   extra_drawings=cloned_drawings)
                    continue

                # Các mục ngắn điền trên cùng 1 dòng theo giáo án mẫu: V. THÀNH PHẦN (1. Thành phần, 2. Đối tượng), KTT 1. Thời gian chuẩn bị
                keep_inline = (
                    trailing
                    and (
                        _is_dot_leader_only(trailing)
                        or (cur_roman_sec == "thanh_phan" and len(trailing) <= 68)
                        or (cur_roman_sec == "thoi_gian" and tg_sub == 1 and rules.get("p1_tg_chuanbi_keep_inline_date"))
                    )
                )
                if keep_inline:
                    tr_out = trailing if (_is_dot_leader_only(trailing) or (cur_roman_sec == "thoi_gian" and rules.get("p1_tg_chuanbi_keep_inline_date"))) else _ensure_period(trailing)
                    _add_p_mixed(
                        doc,
                        [(f"{sub_num}. {sub_title}:", True, False), (f" {tr_out}", False, False)],
                        page_cfg, align=WD_ALIGN_PARAGRAPH.JUSTIFY, first_line_cm=fi,
                        page_break_before=pb, extra_drawings=cloned_drawings,
                    )
                else:
                    _add_p(
                        doc, f"{sub_num}. {sub_title}{head_sfx}", page_cfg, bold=True,
                        align=WD_ALIGN_PARAGRAPH.JUSTIFY, first_line_cm=fi,
                        page_break_before=pb, keep_with_next=True, no_orphan=False,
                        extra_drawings=cloned_drawings if not trailing else None,
                    )
                    if trailing and not _is_dot_leader_only(trailing):
                        _add_p(
                            doc, _ensure_period(_cap_sentence_start(trailing)), page_cfg, bold=False,
                            align=WD_ALIGN_PARAGRAPH.JUSTIFY, first_line_cm=fi,
                            extra_drawings=cloned_drawings,
                        )
                continue

            # Trường hợp tiểu mục số có chuỗi chấm dẫn điền liền sau tên mục (vd Dạng II Phần 2 III: '1. Nội dung........', '2. Thời gian........')
            m_num_dots = re.match(r"^([^:\.]{2,60}?)(\s*\.{3,})\s*$", rest_all)
            if m_num_dots and (_KNOWN_SUB_PREFIX_RE.match(m_num_dots.group(1).strip()) or it.get("bold")):
                hd_lbl = m_num_dots.group(1).strip()
                dots_tail = m_num_dots.group(2)
                _add_p_mixed(
                    doc,
                    [(f"{sub_num}. {hd_lbl}", True, False), (dots_tail, False, False)],
                    page_cfg, align=WD_ALIGN_PARAGRAPH.LEFT, first_line_cm=fi,
                    page_break_before=pb, no_orphan=False, extra_drawings=cloned_drawings,
                )
                continue

            # Trường hợp không có nội dung sau dấu ':'
            clean_title = _strip_heading_punct(rest_all)
            if _is_dot_leader_only(clean_title):
                _add_p(doc, f"{sub_num}. {rest_all}", page_cfg, bold=False,
                       align=WD_ALIGN_PARAGRAPH.LEFT, first_line_cm=fi,
                       page_break_before=pb, no_orphan=False, extra_drawings=cloned_drawings)
                continue

            if section_name == "part1" and cur_roman_sec == "dia_diem":
                dd_style = rules.get("p1_dia_diem_num_style", "title_bold_colon")
                if dd_style == "regular":
                    _add_p(doc, f"{sub_num}. {_ensure_period(clean_title)}", page_cfg, bold=False,
                           align=WD_ALIGN_PARAGRAPH.JUSTIFY, first_line_cm=fi,
                           page_break_before=pb, extra_drawings=cloned_drawings)
                    continue
                if dd_style == "num_bold_only":
                    _add_p_mixed(doc, [(f"{sub_num}.", True, False), (f" {_ensure_period(clean_title)}", False, False)],
                                 page_cfg, align=WD_ALIGN_PARAGRAPH.JUSTIFY, first_line_cm=fi,
                                 page_break_before=pb, extra_drawings=cloned_drawings)
                    continue

            is_known_heading = bool(_KNOWN_SUB_PREFIX_RE.match(clean_title)) and len(clean_title) <= 95
            next_is_child = (
                cur_pos + 1 < n_items
                and items[cur_pos + 1]["type"] == "para"
                and items[cur_pos + 1]["kind"] in ("body", "alpha_sub", "full_dot_line")
            )
            is_short_heading = len(clean_title) <= 62 and not rest_all.endswith(".") and (it.get("bold") or next_is_child)
            if is_known_heading or is_short_heading:
                rule_colon = _sub_heading_needs_colon(clean_title, cur_roman_sec, section_name, profile)
                # Khi dạng giáo án đã quy định rõ True/False thì luôn áp đúng quy tắc dạng đó (sửa dấu ':' thừa/thiếu trong file gốc!)
                needs_colon = rule_colon if rule_colon is not None else rest_all.endswith(":")
                head_sfx = ":" if needs_colon else ""
                _add_p(
                    doc, f"{sub_num}. {clean_title}{head_sfx}", page_cfg, bold=True,
                    align=WD_ALIGN_PARAGRAPH.JUSTIFY, first_line_cm=fi,
                    page_break_before=pb, keep_with_next=True, no_orphan=False,
                    extra_drawings=cloned_drawings,
                )
            else:
                if not it.get("bold"):
                    _add_p(
                        doc, f"{sub_num}. {_ensure_period(rest_all)}", page_cfg, bold=False,
                        align=WD_ALIGN_PARAGRAPH.JUSTIFY, first_line_cm=fi,
                        page_break_before=pb, extra_drawings=cloned_drawings,
                    )
                else:
                    _add_p_mixed(
                        doc,
                        [(f"{sub_num}.", True, False), (f" {_ensure_period(rest_all)}", False, False)],
                        page_cfg, align=WD_ALIGN_PARAGRAPH.JUSTIFY, first_line_cm=fi,
                        page_break_before=pb, extra_drawings=cloned_drawings,
                    )
            continue

        # 7. Tiểu mục chữ cái a), b), c), d), đ): KHÔNG IN ĐẬM, đổi 'a.' -> 'a)', áp đúng quy tắc dấu ':' theo từng dạng
        m_alpha = _ALPHA_SUB_RE.match(t)
        if m_alpha:
            letter = m_alpha.group(1).lower()
            rest = m_alpha.group(2).strip()
            if cur_roman_sec == "to_chuc_pp":
                alpha_needs_colon = bool(rules["p1_pp_alpha_colon"])
            elif section_name == "part2":
                alpha_needs_colon = bool(rules["p2_alpha_colon_when_standalone"])
            else:
                alpha_needs_colon = True

            m_split = re.match(r"^([^:]{2,58}?)\s*:\s*(.+)$", rest)
            if m_split:
                sub_lbl = _strip_single_period(m_split.group(1))
                raw_right = m_split.group(2).strip()
                if _is_dot_leader_only(raw_right):
                    _add_p(
                        doc, f"{letter}) {sub_lbl}: {raw_right}", page_cfg, bold=False,
                        align=WD_ALIGN_PARAGRAPH.LEFT, first_line_cm=fi,
                        page_break_before=pb, no_orphan=False, extra_drawings=cloned_drawings,
                    )
                elif re.match(r"^Bước\s*\d+$", sub_lbl, re.IGNORECASE) or re.match(r"^Qua\s+\d+\s+bước\b", raw_right, re.IGNORECASE):
                    _add_p(
                        doc, f"{letter}) {sub_lbl}: {_strip_single_period(raw_right)}", page_cfg, bold=False,
                        align=WD_ALIGN_PARAGRAPH.JUSTIFY, first_line_cm=fi,
                        page_break_before=pb, keep_with_next=True, no_orphan=False, extra_drawings=cloned_drawings,
                    )
                else:
                    sub_body = _ensure_period(_cap_sentence_start(raw_right))
                    a_sfx = ":" if alpha_needs_colon else ""
                    _add_p(
                        doc, f"{letter}) {sub_lbl}{a_sfx}", page_cfg, bold=False,
                        align=WD_ALIGN_PARAGRAPH.JUSTIFY, first_line_cm=fi,
                        page_break_before=pb, keep_with_next=True, no_orphan=False,
                    )
                    _add_p(
                        doc, sub_body, page_cfg, bold=False,
                        align=WD_ALIGN_PARAGRAPH.JUSTIFY, first_line_cm=fi,
                        extra_drawings=cloned_drawings,
                    )
            else:
                base_a = _strip_heading_punct(rest)
                if _is_dot_leader_only(base_a):
                    rest_out = rest
                elif len(base_a) <= 68:
                    rest_out = f"{base_a}:" if alpha_needs_colon else base_a
                else:
                    rest_out = _ensure_period(rest)
                _add_p(
                    doc, f"{letter}) {rest_out}", page_cfg, bold=False,
                    align=WD_ALIGN_PARAGRAPH.JUSTIFY, first_line_cm=fi,
                    page_break_before=pb, keep_with_next=True, no_orphan=False, extra_drawings=cloned_drawings,
                )
            continue

        # 8. Các dòng 'Thời gian: 00. ...' độc lập ở Phần 2 / Phần 3 theo đúng quy tắc `p2_standalone_tg_bold`
        m_tg_standalone = re.match(r"^(Thời\s*gian\s*:)\s*(.+)$", t, re.IGNORECASE)
        if m_tg_standalone and section_name in ("part2", "part3"):
            tg_val = _strip_single_period(m_tg_standalone.group(2))
            tg_mode = rules.get("p2_standalone_tg_bold", "bold_label")
            if tg_mode == "regular":
                _add_p(
                    doc, f"{m_tg_standalone.group(1)} {tg_val}", page_cfg, bold=False,
                    align=WD_ALIGN_PARAGRAPH.JUSTIFY, first_line_cm=fi,
                    page_break_before=pb, keep_with_next=True, no_orphan=False, extra_drawings=cloned_drawings,
                )
            elif tg_mode == "bold_all":
                _add_p(
                    doc, f"{m_tg_standalone.group(1)} {tg_val}", page_cfg, bold=True,
                    align=WD_ALIGN_PARAGRAPH.JUSTIFY, first_line_cm=fi,
                    page_break_before=pb, keep_with_next=True, no_orphan=False, extra_drawings=cloned_drawings,
                )
            else:
                _add_p_mixed(
                    doc,
                    [(m_tg_standalone.group(1), True, False), (f" {tg_val}", False, False)],
                    page_cfg, align=WD_ALIGN_PARAGRAPH.JUSTIFY, first_line_cm=fi,
                    page_break_before=pb, keep_with_next=True, no_orphan=False, extra_drawings=cloned_drawings,
                )
            continue

        m_vd = re.match(r"^(VD(?:\s*cụ\s*thể)?|Ví\s*dụ|Ghi\s*chú|Chú\s*ý|\*\s*Chú\s*ý)\s*:\s*(.*)$", t, re.IGNORECASE)
        if m_vd:
            lbl_vd = m_vd.group(1).strip() + ":"
            rest_vd = m_vd.group(2).strip()
            is_note = "chú" in lbl_vd.lower()
            if not rest_vd:
                _add_p(doc, lbl_vd, page_cfg, bold=True, italic=is_note,
                       align=WD_ALIGN_PARAGRAPH.JUSTIFY, first_line_cm=fi,
                       page_break_before=pb, no_orphan=False, extra_drawings=cloned_drawings)
            else:
                _add_p_mixed(
                    doc,
                    [(lbl_vd, True, is_note), (f" {_ensure_period(rest_vd)}", False, is_note)],
                    page_cfg, align=WD_ALIGN_PARAGRAPH.JUSTIFY, first_line_cm=fi,
                    page_break_before=pb, extra_drawings=cloned_drawings,
                )
            continue

        # 8b. Giữ căn giữa + đậm cho dòng tiêu đề ngắn vốn được căn giữa & in đậm trong file gốc
        if it.get("orig_center") and it.get("bold") and len(t) <= 75 and not t.startswith(("-", "+", "*")):
            _add_p(doc, _strip_single_period(t), page_cfg, bold=True, italic=it["italic"],
                   align=WD_ALIGN_PARAGRAPH.CENTER, first_line_cm=0,
                   page_break_before=pb, keep_with_next=True, no_orphan=False, extra_drawings=cloned_drawings)
            continue

        # 9. Toàn bộ nội dung thường (-, +, *, Trọng tâm, câu văn): xóa in đậm thừa, chuẩn dấu chấm, chống từ mồ côi
        if t.startswith("*") or _is_dot_leader_only(t) or t.endswith(":"):
            out_txt = t
        else:
            out_txt = _ensure_period(t)
        _add_p(
            doc, out_txt, page_cfg, bold=False, italic=it["italic"],
            align=WD_ALIGN_PARAGRAPH.JUSTIFY, first_line_cm=fi,
            page_break_before=pb, extra_drawings=cloned_drawings,
        )


# ============================================================================
# 9. ĐÓNG BẢNG PHẦN HAI TỪ VĂN BẢN THUẦN CHUẨN ĐẶC THÙ CHO TỪNG DẠNG TRONG 11 DẠNG
# ============================================================================

def _split_part2_sections_from_prose(part2_items: List[Dict[str, Any]], mode: str) -> Tuple[List[Dict[str, Any]], List[Dict[str, Any]], List[Dict[str, Any]]]:
    """
    Phân tách thông minh văn bản thuần của Phần hai thành:
      - pre_prose: các mục văn xuôi đứng TRƯỚC bảng chính (vd I. THỦ TỤC THAO TRƯỜNG..IV của CT BCHT / LTCT PB)
      - main_sections: danh sách các khối VĐHL / đề mục đưa vào bảng chính Phần hai
      - practice_lines: các dòng thuộc phần Luyện tập / Ôn luyện (dùng cho bảng 6 cột của KTCĐBB & KTCN PB)
    Đảm bảo KHÔNG RƠI RỚT bất kỳ dòng văn bản gốc nào!
    """
    body_paras = [
        it for it in part2_items
        if it["type"] == "para" and it.get("kind") != "part"
    ]

    pre_prose: List[Dict[str, Any]] = []
    main_paras: List[Dict[str, Any]] = []
    practice_paras: List[Dict[str, Any]] = []

    # Với CT BCHT và LTCT PB: giữ các mục Thủ tục thao trường / Hạ khoa mục / Phổ biến phương án ở dạng văn xuôi phía trên bảng
    in_pre = mode in ("table4_ctbcht", "table7_ltctpb")
    in_practice = False

    for it in body_paras:
        t = it["text"]
        if in_pre:
            if (
                re.match(r"^(?:V\.\s*THỰC\s*HÀNH|II\.\s*NỘI\s*DUNG\s*HUẤN\s*LUYỆN|VĐHL\s*\d+|Vấn\s*đề\s*huấn\s*luyện\s*\d+)", t, re.IGNORECASE)
            ):
                in_pre = False
                if re.match(r"^(?:V\.\s*THỰC\s*HÀNH|II\.\s*NỘI\s*DUNG\s*HUẤN\s*LUYỆN)", t, re.IGNORECASE):
                    pre_prose.append(it)
                    continue
            else:
                pre_prose.append(it)
                continue

        if mode in ("table5_ktcdbb", "table5_ktcnpb") and re.match(
            r"^(?:B\.\s*(?:TỔ\s*CHỨC|HƯỚNG\s*DẪN)\s*(?:LUYỆN\s*TẬP|ÔN\s*LUYỆN)|II\.\s*THỰC\s*HÀNH\s*ÔN\s*LUYỆN)",
            t,
            re.IGNORECASE,
        ):
            in_practice = True
            continue

        if in_practice:
            practice_paras.append(it)
        else:
            main_paras.append(it)

    if not main_paras and pre_prose:
        main_paras = pre_prose
        pre_prose = []

    # Nhóm main_paras thành từng khối theo VĐHL / mục La Mã / chữ cái lớn
    sections: List[Dict[str, Any]] = []
    cur: Dict[str, Any] = {"title": "", "time": "", "method": [], "lines": []}

    for it in main_paras:
        t = it["text"]
        m_tg = re.match(r"^[\-\+]?\s*Th[ơờ]i\s*gian\s*[:\-]\s*(.+)$", t, re.IGNORECASE)
        if m_tg:
            cur["time"] = (cur["time"] + "\n" + m_tg.group(1).strip()).strip()
            continue

        # Phân biệt CHỮ HOA (I., II., A., B.) với tiểu mục chữ thường (a., b.) để không xé lẻ tiểu mục a), b) sang hàng mới!
        is_new_sec = bool(
            re.match(r"^(?:VĐHL|Vấn\s*đề\s*huấn\s*luyện)\s*\d+", t, re.IGNORECASE)
            or re.match(r"^(?:I|II|III|IV|V|VI|VII|VIII|IX|X)\.\s+", t)
            or re.match(r"^[A-C]\.\s+", t)
        )
        if is_new_sec and (cur["lines"] or cur["title"]):
            sections.append(cur)
            cur = {"title": t, "time": "", "method": [], "lines": [it]}
        else:
            if not cur["title"] and is_new_sec:
                cur["title"] = t
            cur["lines"].append(it)

    if cur["lines"] or cur["title"]:
        sections.append(cur)

    return pre_prose, sections, practice_paras


def _build_practice_table6(doc: Document, profile: Dict[str, Any], practice_paras: List[Dict[str, Any]],
                           meta_p1: Dict[str, List[str]], page_cfg: Dict[str, Any]):
    """Xây bảng 6 cột Tổ chức luyện tập (KTCĐBB) hoặc Thực hành ôn luyện (KTCN PB)."""
    p_title = profile.get("practice_title", "B. TỔ CHỨC LUYỆN TẬP")
    p_cols = profile.get("practice_cols")
    if not p_cols:
        return

    _add_blank_enters(doc, 1, page_cfg)
    _add_p(doc, p_title, page_cfg, bold=True, align=WD_ALIGN_PARAGRAPH.JUSTIFY,
           first_line_cm=page_cfg["first_line_cm"], keep_with_next=True, no_orphan=False)

    # Trích dòng thời gian chung của phần luyện tập nếu có
    rules = get_profile_rules(profile)
    tg_mode = rules.get("p2_standalone_tg_bold", "bold_label")
    rem_paras = []
    for it in practice_paras:
        m_ptg = re.match(r"^(Th[ơờ]i\s*gian\s*:)\s*(.*)$", it["text"], re.IGNORECASE)
        if m_ptg and not rem_paras:
            if tg_mode == "bold_all":
                _add_p(doc, it["text"], page_cfg, bold=True, align=WD_ALIGN_PARAGRAPH.JUSTIFY,
                       first_line_cm=page_cfg["first_line_cm"], keep_with_next=True, no_orphan=False)
            elif tg_mode == "regular":
                _add_p(doc, it["text"], page_cfg, bold=False, align=WD_ALIGN_PARAGRAPH.JUSTIFY,
                       first_line_cm=page_cfg["first_line_cm"], keep_with_next=True, no_orphan=False)
            else:
                _add_p_mixed(doc, [(m_ptg.group(1), True, False), (f" {m_ptg.group(2).strip()}", False, False)],
                             page_cfg, align=WD_ALIGN_PARAGRAPH.JUSTIFY,
                             first_line_cm=page_cfg["first_line_cm"], keep_with_next=True, no_orphan=False)
        else:
            rem_paras.append(it)

    t6 = doc.add_table(rows=2, cols=len(p_cols))
    t6.alignment = WD_TABLE_ALIGNMENT.CENTER
    _set_table_borders_and_Padding(t6)
    _mark_header_row(t6.rows[0])

    for i, (h, _) in enumerate(p_cols):
        t6.rows[0].cells[i].vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        _fill_cell(t6.rows[0].cells[i], [{"text": h, "bold": True}], page_cfg,
                   size_pt=12.5, align=WD_ALIGN_PARAGRAPH.CENTER, is_header_row=True,
                   allow_orphan_fix=False, table_role="practice_6col", col_idx=i, rules=rules)

    dd_txt = meta_p1["dia_diem"][0] if meta_p1["dia_diem"] else "Bãi tập đơn vị"
    is_pb = (profile.get("id") == "ktcnpb")
    nd_lines = (
        [{"text": "I. Hướng dẫn ôn luyện", "bold": True}, {"text": "II. Thực hành ôn luyện", "bold": True}]
        if is_pb
        else [{"text": "I. Hướng dẫn luyện tập", "bold": True}, {"text": "II. Thực hành luyện tập", "bold": True}]
    )
    tcpp_lines = rem_paras if rem_paras else (
        [{"text": x} for x in meta_p1["phuong_phap"]] or [{"text": "- Phổ biến ý định, duy trì tiểu đội luyện tập và sửa tập."}]
    )

    row1 = t6.rows[1]
    _mark_cant_split(row1)
    pid = profile.get("id", "")
    _fill_cell(row1.cells[0], nd_lines, page_cfg, size_pt=13.0, align=WD_ALIGN_PARAGRAPH.LEFT, allow_orphan_fix=False, table_role="practice_6col", col_idx=0, profile_id=pid, rules=rules)
    _fill_cell(row1.cells[1], [{"text": "00.05"}, {"text": "00..."}], page_cfg, size_pt=13.0, align=WD_ALIGN_PARAGRAPH.CENTER, allow_orphan_fix=False, table_role="practice_6col", col_idx=1, profile_id=pid, rules=rules)
    _fill_cell(row1.cells[2], [{"text": "CBHL, bt', at'"}], page_cfg, size_pt=13.0, align=WD_ALIGN_PARAGRAPH.CENTER, allow_orphan_fix=False, table_role="practice_6col", col_idx=2, profile_id=pid, rules=rules)
    _fill_cell(row1.cells[3], [{"text": dd_txt}], page_cfg, size_pt=13.0, align=WD_ALIGN_PARAGRAPH.CENTER, allow_orphan_fix=False, table_role="practice_6col", col_idx=3, profile_id=pid, rules=rules)
    _fill_cell(row1.cells[4], tcpp_lines, page_cfg, size_pt=13.0, align=WD_ALIGN_PARAGRAPH.JUSTIFY, allow_orphan_fix=True, table_role="practice_6col", col_idx=4, profile_id=pid, rules=rules)
    _fill_cell(row1.cells[5], [{"text": "Còi kết hợp khẩu lệnh trực tiếp"}], page_cfg, size_pt=13.0, align=WD_ALIGN_PARAGRAPH.LEFT, allow_orphan_fix=False, table_role="practice_6col", col_idx=5, profile_id=pid, rules=rules)

    _set_table_grid_only(t6, [w for _, w in p_cols])
    _attach_header_rows_to_first_data_row(t6)


def _convert_part2_prose_to_profile_table(doc: Document, profile: Dict[str, Any], extracted: Dict[str, Any],
                                          page_cfg: Dict[str, Any], src_part=None):
    """Đóng gói văn bản thuần Phần hai vào đúng mẫu bảng đặc thù của từng dạng giáo án (3, 4, 5, 6, 7 cột)."""
    part2 = extracted["part2"]
    mode = profile.get("part2_mode", "prose")
    cols = profile.get("table_cols") or []
    widths = [w for _, w in cols]

    # Render tiêu đề Phần hai chuẩn
    p2_heading = next(
        (it["text"] for it in part2 if it["type"] == "para" and it["kind"] == "part"),
        profile.get("part2_title", "Phần hai: THỰC HÀNH HUẤN LUYỆN"),
    )
    _render_structured_items(
        doc, [{"type": "para", "text": p2_heading, "bold": True, "italic": False, "kind": "part"}],
        profile, page_cfg, first_break=True, section_name="part2", convert_tables=False, src_part=src_part,
    )

    pre_prose, secs, practice_paras = _split_part2_sections_from_prose(part2, mode)
    if pre_prose:
        _render_structured_items(doc, pre_prose, profile, page_cfg, first_break=False,
                                 section_name="part2", convert_tables=False, src_part=src_part)

    if mode == "table3_cntt" and not any("THỰC HÀNH HUẤN LUYỆN TỪNG VẤN ĐỀ" in x["text"].upper() for x in pre_prose):
        _add_p(doc, "I. THỰC HÀNH HUẤN LUYỆN TỪNG VẤN ĐỀ HUẤN LUYỆN", page_cfg, bold=True,
               align=WD_ALIGN_PARAGRAPH.JUSTIFY, first_line_cm=page_cfg["first_line_cm"],
               keep_with_next=True, no_orphan=False)

    if not secs:
        secs = [{"title": "VĐHL 1", "time": "00...", "method": [], "lines": []}]

    meta_p1 = extracted["meta"]
    tc_lines = [{"text": x} for x in meta_p1["to_chuc"][:3]] or [{"text": "Theo đội hình đơn vị."}]
    pp_lines = [{"text": x} for x in meta_p1["phuong_phap"][:4]] or [{"text": "- CBHL: Giảng giải, làm mẫu.\n- Người học: Nghe, quan sát, ghi chép."}]
    vc_lines = [{"text": x} for x in meta_p1["bao_dam"][:4]] or [{"text": "Giáo án, tài liệu, vật chất."}]

    # ---- Dạng 6: LTCT PB (Bảng 7 cột 2 tầng tiêu đề gộp ô THỜI GIAN -> TC | HL) ----
    if mode == "table7_ltctpb" and len(cols) == 7:
        tbl = doc.add_table(rows=2 + len(secs), cols=7)
        tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
        _set_table_borders_and_Padding(tbl)
        _mark_header_row(tbl.rows[0])
        _mark_header_row(tbl.rows[1])

        for ci in (0, 3, 4, 5, 6):
            tbl.cell(0, ci).merge(tbl.cell(1, ci))
        tbl.cell(0, 1).merge(tbl.cell(0, 2))

        top_lbls = {
            0: "VĐHL", 1: "THỜI GIAN", 3: "HÀNH ĐỘNG CỦA GIÁO VIÊN",
            4: "HÀNH ĐỘNG CỦA NGƯỜI CHỈ HUY", 5: "HÀNH ĐỘNG CỦA PHÂN ĐỘI", 6: "QUÂN XANH TẠO GIẢ",
        }
        for ci, lbl in top_lbls.items():
            tbl.cell(0, ci).vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            _fill_cell(tbl.cell(0, ci), [{"text": lbl, "bold": True}], page_cfg, size_pt=12.5,
                       align=WD_ALIGN_PARAGRAPH.CENTER, is_header_row=True, allow_orphan_fix=False)
        for ci, lbl in ((1, "TC"), (2, "HL (Từ... đến...)")):
            tbl.cell(1, ci).vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            _fill_cell(tbl.cell(1, ci), [{"text": lbl, "bold": True}], page_cfg, size_pt=12.5,
                       align=WD_ALIGN_PARAGRAPH.CENTER, is_header_row=True, allow_orphan_fix=False)

        for s_i, s in enumerate(secs):
            row = tbl.rows[2 + s_i]
            v_lbl = s["title"] or f"VĐHL {s_i + 1}"
            _fill_cell(row.cells[0], [{"text": v_lbl, "bold": False}], page_cfg, size_pt=13.0,
                       align=WD_ALIGN_PARAGRAPH.LEFT, allow_orphan_fix=False, table_role="ltctpb_7col", col_idx=0)
            _fill_cell(row.cells[1], [{"text": "00..."}], page_cfg, size_pt=13.0,
                       align=WD_ALIGN_PARAGRAPH.CENTER, allow_orphan_fix=False, table_role="ltctpb_7col", col_idx=1)
            _fill_cell(row.cells[2], [{"text": s["time"] or "00..."}], page_cfg, size_pt=13.0,
                       align=WD_ALIGN_PARAGRAPH.CENTER, allow_orphan_fix=False, table_role="ltctpb_7col", col_idx=2)
            _fill_cell(row.cells[3], s["lines"], page_cfg, size_pt=13.0,
                       align=WD_ALIGN_PARAGRAPH.LEFT, allow_orphan_fix=False, src_part=src_part, dst_part=doc.part, table_role="ltctpb_7col", col_idx=3)
            _fill_cell(row.cells[4], [], page_cfg, size_pt=13.0, align=WD_ALIGN_PARAGRAPH.LEFT, allow_orphan_fix=False, table_role="ltctpb_7col", col_idx=4)
            _fill_cell(row.cells[5], pp_lines[:2], page_cfg, size_pt=13.0, align=WD_ALIGN_PARAGRAPH.LEFT, allow_orphan_fix=False, table_role="ltctpb_7col", col_idx=5)
            _fill_cell(row.cells[6], [], page_cfg, size_pt=13.0, align=WD_ALIGN_PARAGRAPH.LEFT, allow_orphan_fix=False, table_role="ltctpb_7col", col_idx=6)

        _set_table_grid_only(tbl, widths)
        _attach_header_rows_to_first_data_row(tbl)
        return

    # ---- Dạng 7 (KTCN PB) & Dạng 11 (KTT) & mẫu tùy chỉnh có cột ngoài TT ----
    rules = get_profile_rules(profile)
    if (mode in ("table5_ktcnpb", "table5_ktt") or rules.get("p2_table_outer_tt")) and len(cols) == 5:
        syn_rows: List[List[Dict[str, Any]]] = [[
            {"start_col": ci, "grid_span": 1, "v_merge": None, "tc_w_cm": cols[ci][1],
             "paras": [{"type": "para", "text": cols[ci][0], "bold": True, "italic": False, "kind": "body", "drawings": []}]}
            for ci in range(5)
        ]]
        for s_i, s in enumerate(secs):
            t_lbl = s["time"] or "00..."
            syn_rows.append([
                {"start_col": 0, "grid_span": 1, "v_merge": None, "tc_w_cm": cols[0][1], "paras": []},
                {"start_col": 1, "grid_span": 1, "v_merge": None, "tc_w_cm": cols[1][1], "paras": s["lines"]},
                {"start_col": 2, "grid_span": 1, "v_merge": None, "tc_w_cm": cols[2][1],
                 "paras": [{"type": "para", "text": t_lbl, "bold": False, "italic": False, "kind": "body", "drawings": []}]},
                {"start_col": 3, "grid_span": 1, "v_merge": None, "tc_w_cm": cols[3][1],
                 "paras": pp_lines if s_i == 0 else []},
                {"start_col": 4, "grid_span": 1, "v_merge": None, "tc_w_cm": cols[4][1],
                 "paras": vc_lines if s_i == 0 else []},
            ])
        syn_tbl = {"type": "table", "cols": 5, "orig_grid_cm": widths, "rows": syn_rows, "is_kqkt": False, "is_kqkt_standard_2tier": False}
        _render_preserved_table(doc, syn_tbl, profile, page_cfg, src_part=src_part)
        if profile.get("has_practice_table6") and (practice_paras or mode == "table5_ktcnpb"):
            _build_practice_table6(doc, profile, practice_paras, meta_p1, page_cfg)
        return

    # ---- Các dạng bảng 3, 4, 5 cột khác & bảng mẫu tùy chỉnh (+ Nạp mẫu Word) ----
    has_num_subrow = bool(profile.get("has_col_num_row", False))
    hdr_cnt = 2 if has_num_subrow else 1
    tbl = doc.add_table(rows=hdr_cnt + len(secs), cols=len(cols))
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    _set_table_borders_and_Padding(tbl)
    _mark_header_row(tbl.rows[0])

    t_role_map = {
        "table5_ktcdbb": "ktcdbb_5col",
        "table4_ctbcht": "ctbcht_4col",
        "table4_hldd": "hldd_4col",
        "table3_cntt": "cntt_3col",
    }
    t_role = t_role_map.get(mode, "generic")
    pid = profile.get("id", "")

    for i, (h, _) in enumerate(cols):
        tbl.rows[0].cells[i].vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        _fill_cell(tbl.rows[0].cells[i], [{"text": h, "bold": True}], page_cfg, size_pt=12.5,
                   align=WD_ALIGN_PARAGRAPH.CENTER, is_header_row=True, allow_orphan_fix=False,
                   table_role=t_role, col_idx=i, profile_id=pid, rules=rules)

    if has_num_subrow:
        _mark_header_row(tbl.rows[1])
        for i in range(len(cols)):
            tbl.rows[1].cells[i].vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            _fill_cell(tbl.rows[1].cells[i], [{"text": str(i + 1), "bold": bool(rules.get("p2_table_col_num_bold", False))}], page_cfg, size_pt=12.5,
                       align=WD_ALIGN_PARAGRAPH.CENTER, is_header_row=True, allow_orphan_fix=False,
                       table_role=t_role, col_idx=i, profile_id=pid, is_col_num_subrow=True, rules=rules)

    for s_i, s in enumerate(secs):
        row = tbl.rows[hdr_cnt + s_i]
        v_lbl = s["title"] or f"VĐHL {s_i + 1}"
        t_lbl = s["time"] or "00..."

        if len(cols) == 5:
            c0 = (tc_lines if s_i == 0 else []) if mode == "table5_ktcdbb" else [{"text": str(s_i + 1)}]
            c0_align = WD_ALIGN_PARAGRAPH.LEFT if mode == "table5_ktcdbb" else WD_ALIGN_PARAGRAPH.CENTER
            _fill_cell(row.cells[0], c0, page_cfg, size_pt=13.0, align=c0_align, allow_orphan_fix=False, table_role=t_role, col_idx=0, profile_id=pid, rules=rules)
            _fill_cell(row.cells[1], s["lines"], page_cfg, size_pt=13.0, align=WD_ALIGN_PARAGRAPH.JUSTIFY,
                       allow_orphan_fix=True, src_part=src_part, dst_part=doc.part, table_role=t_role, col_idx=1, profile_id=pid, rules=rules)
            _fill_cell(row.cells[2], [{"text": t_lbl}], page_cfg, size_pt=13.0, align=WD_ALIGN_PARAGRAPH.CENTER, allow_orphan_fix=False, table_role=t_role, col_idx=2, profile_id=pid, rules=rules)
            _fill_cell(row.cells[3], pp_lines if s_i == 0 else [], page_cfg, size_pt=13.0,
                       align=WD_ALIGN_PARAGRAPH.JUSTIFY if widths[3] > 3.5 else WD_ALIGN_PARAGRAPH.LEFT,
                       allow_orphan_fix=(widths[3] > 3.5), table_role=t_role, col_idx=3, profile_id=pid, rules=rules)
            _fill_cell(row.cells[4], vc_lines if s_i == 0 else [], page_cfg, size_pt=13.0, align=WD_ALIGN_PARAGRAPH.LEFT, allow_orphan_fix=False, table_role=t_role, col_idx=4, profile_id=pid, rules=rules)
        elif mode == "table4_ctbcht" and len(cols) == 4:
            _fill_cell(row.cells[0], [{"text": v_lbl, "bold": False}, {"text": f"Thời gian: {t_lbl}"}],
                       page_cfg, size_pt=13.0, align=WD_ALIGN_PARAGRAPH.LEFT, allow_orphan_fix=False, table_role=t_role, col_idx=0, profile_id=pid, rules=rules)
            _fill_cell(row.cells[1], [], page_cfg, size_pt=13.0, align=WD_ALIGN_PARAGRAPH.LEFT, allow_orphan_fix=False, table_role=t_role, col_idx=1, profile_id=pid, rules=rules)
            _fill_cell(row.cells[2], s["lines"], page_cfg, size_pt=13.0, align=WD_ALIGN_PARAGRAPH.JUSTIFY,
                       allow_orphan_fix=True, src_part=src_part, dst_part=doc.part, table_role=t_role, col_idx=2, profile_id=pid, rules=rules)
            _fill_cell(row.cells[3], [], page_cfg, size_pt=13.0, align=WD_ALIGN_PARAGRAPH.LEFT, allow_orphan_fix=False, table_role=t_role, col_idx=3, profile_id=pid, rules=rules)
        elif mode == "table4_hldd" and len(cols) == 4:
            _fill_cell(row.cells[0], [{"text": v_lbl, "bold": True}], page_cfg, size_pt=13.0,
                       align=WD_ALIGN_PARAGRAPH.LEFT, allow_orphan_fix=False, table_role=t_role, col_idx=0, profile_id=pid, rules=rules)
            _fill_cell(row.cells[1], [{"text": t_lbl}], page_cfg, size_pt=13.0,
                       align=WD_ALIGN_PARAGRAPH.CENTER, allow_orphan_fix=False, table_role=t_role, col_idx=1, profile_id=pid, rules=rules)
            _fill_cell(row.cells[2], s["lines"], page_cfg, size_pt=13.0, align=WD_ALIGN_PARAGRAPH.JUSTIFY,
                       allow_orphan_fix=True, src_part=src_part, dst_part=doc.part, table_role=t_role, col_idx=2, profile_id=pid, rules=rules)
            _fill_cell(row.cells[3], pp_lines[:2], page_cfg, size_pt=13.0, align=WD_ALIGN_PARAGRAPH.JUSTIFY, allow_orphan_fix=True, table_role=t_role, col_idx=3, profile_id=pid, rules=rules)
        elif len(cols) == 3:
            _fill_cell(row.cells[0], [{"text": f"{v_lbl}\n({t_lbl})"}], page_cfg, size_pt=13.0,
                       align=WD_ALIGN_PARAGRAPH.LEFT, allow_orphan_fix=False, table_role=t_role, col_idx=0, profile_id=pid, rules=rules)
            _fill_cell(row.cells[1], s["lines"], page_cfg, size_pt=13.0, align=WD_ALIGN_PARAGRAPH.JUSTIFY,
                       allow_orphan_fix=True, src_part=src_part, dst_part=doc.part, table_role=t_role, col_idx=1, profile_id=pid, rules=rules)
            _fill_cell(row.cells[2], pp_lines, page_cfg, size_pt=13.0,
                       align=WD_ALIGN_PARAGRAPH.JUSTIFY if widths[2] > 3.5 else WD_ALIGN_PARAGRAPH.LEFT,
                       allow_orphan_fix=(widths[2] > 3.5), table_role=t_role, col_idx=2, profile_id=pid, rules=rules)
        else:
            widest = max(range(len(cols)), key=lambda k: widths[k])
            for ci in range(len(cols)):
                if ci == widest:
                    _fill_cell(row.cells[ci], s["lines"], page_cfg, size_pt=13.0,
                               align=WD_ALIGN_PARAGRAPH.JUSTIFY, allow_orphan_fix=True,
                               src_part=src_part, dst_part=doc.part, table_role=t_role, col_idx=ci, profile_id=pid, rules=rules)
                elif ci == 0:
                    _fill_cell(row.cells[ci], [{"text": str(s_i + 1)}], page_cfg, size_pt=13.0,
                               align=WD_ALIGN_PARAGRAPH.CENTER, allow_orphan_fix=False, table_role=t_role, col_idx=ci, profile_id=pid, rules=rules)
                else:
                    _fill_cell(row.cells[ci], [], page_cfg, size_pt=13.0, align=WD_ALIGN_PARAGRAPH.LEFT, allow_orphan_fix=False, table_role=t_role, col_idx=ci, profile_id=pid, rules=rules)

    _set_table_grid_only(tbl, widths)
    _attach_header_rows_to_first_data_row(tbl)

    # Kèm bảng 6 cột Luyện tập / Ôn luyện cho KTCĐBB và KTCN PB (hoặc mẫu tùy chỉnh có bảng 6 cột)
    if profile.get("has_practice_table6") and (practice_paras or mode in ("table5_ktcdbb", "table5_ktcnpb")):
        _build_practice_table6(doc, profile, practice_paras, meta_p1, page_cfg)


def _build_part2_and_3(doc: Document, profile: Dict[str, Any], extracted: Dict[str, Any],
                       page_cfg: Dict[str, Any], opts: Dict[str, bool],
                       has_prev_block: bool, src_part=None):
    part2 = extracted["part2"]
    mode = profile.get("part2_mode", "prose")
    part2_has_table = any(x["type"] == "table" for x in part2)

    if part2:
        if part2_has_table:
            # Nguyên tắc số 1: File gốc ĐÃ CÓ BẢNG ở Phần hai -> Bảo toàn 100% nội dung, ô gộp & sơ đồ, chỉ chuẩn hóa định dạng!
            _render_structured_items(doc, part2, profile, page_cfg, first_break=has_prev_block,
                                     section_name="part2", convert_tables=False, src_part=src_part)
        elif opts.get("convert_part2_table", True) and mode != "prose" and profile.get("table_cols"):
            _convert_part2_prose_to_profile_table(doc, profile, extracted, page_cfg, src_part=src_part)
        else:
            _render_structured_items(doc, part2, profile, page_cfg, first_break=has_prev_block,
                                     section_name="part2", convert_tables=opts.get("convert_part2_table", True),
                                     src_part=src_part)
        has_prev_block = True

    part3 = extracted["part3"]
    if part3:
        _render_structured_items(doc, part3, profile, page_cfg, first_break=has_prev_block,
                                 section_name="part3", convert_tables=False, src_part=src_part)

    # Chỉ chèn thêm bảng KQKT 8 cột nếu cả Phần 2 và Phần 3 chưa có sẵn bảng KQKT
    if opts.get("add_check_part3", True) and profile.get("has_check_part3") and not extracted.get("has_any_kqkt"):
        _build_kqkt_table8(doc, page_cfg, profile=profile)


# ============================================================================
# 10. TRÍCH XUẤT SÂU MẪU WORD TÙY CHỈNH (+ NẠP MẪU WORD) & HÀM CHUẨN HÓA CHÍNH
# ============================================================================

def extract_template_profile(docx_path: str, custom_name: Optional[str] = None) -> Dict[str, Any]:
    """
    Phân tích sâu 1 file giáo án Word mẫu (.docx / .doc) bất kỳ để tạo nút bấm chuẩn hóa riêng lưu bền vững:
      - Trích xuất khổ giấy & lề trang (tự chuẩn hóa về A4 chuẩn nếu file mẫu để mặc định US Letter).
      - Trích xuất quy tắc đề mục trong II. NỘI DUNG ('vdhl' hay 'number').
      - Trích xuất cấu trúc bảng Phần 2 (số cột, tên cột, độ rộng cột tỷ lệ chuẩn 16.0 cm), bảng phụ 6 cột và bảng KQKT 8 cột.
      - Trích xuất tiêu đề bìa, cấp phê duyệt, đơn vị, chức vụ người biên soạn.
    """
    doc = Document(docx_path)
    sec = doc.sections[-1]
    stem = (custom_name or Path(docx_path).stem).strip()
    pid = "custom_" + re.sub(r"[^a-zA-Z0-9_]+", "_", stem.lower()).strip("_")[:28]

    # 1. Lề trang & khổ giấy (nếu file mẫu đang để Letter 21.59x27.94 mặc định Word chưa căn lề thì dùng chuẩn A4 Lữ đoàn 96)
    w_cm, h_cm = round(sec.page_width.cm, 2), round(sec.page_height.cm, 2)
    t_cm, b_cm = round(sec.top_margin.cm, 2), round(sec.bottom_margin.cm, 2)
    l_cm, r_cm = round(sec.left_margin.cm, 2), round(sec.right_margin.cm, 2)
    if abs(w_cm - 21.59) < 0.2 and abs(l_cm - 3.18) < 0.25:
        w_cm, h_cm, t_cm, b_cm, l_cm, r_cm = 21.0, 29.7, 2.5, 2.0, 3.5, 1.5
    printable_cm = max(12.0, round(w_cm - l_cm - r_cm, 2))

    # 2. Phân vùng tài liệu mẫu để học quy tắc đề mục, bìa, phê duyệt & bảng (giải mã đủ <w:numPr>)
    num_prefix_map = _build_num_prefix_map(doc)
    cover_els, appr_els, body_els, cover_txts, appr_txts = _partition_document_zones(doc, num_prefix_map=num_prefix_map)
    extracted = _extract_body_parts(body_els, doc, num_prefix_map=num_prefix_map)

    # Phát hiện kiểu mục con trong II. NỘI DUNG của Phần 1 ('phan_vdhl' / 'vdhl' / 'number')
    item_style = "number"
    in_nd = False
    for it in extracted["part1"]:
        if it["type"] != "para":
            continue
        txt = it["text"]
        if re.match(r"^II\.\s*NỘI\s*DUNG", txt, re.IGNORECASE):
            in_nd = True
            continue
        if in_nd and re.match(r"^[IVX]+\.\s+", txt):
            break
        if in_nd and (
            re.match(r"^\d+\s*[\.\-\)]\s*Phần\s*\d+\s*:", txt, re.IGNORECASE)
            or re.match(r"^[\-\+]\s*Vấn\s*đề\s*huấn\s*luy[ệê]n\s*\d+", txt, re.IGNORECASE)
        ):
            item_style = "phan_vdhl"
            break
        if in_nd and re.match(r"^(?:VĐHL|Vấn\s*đề\s*huấn\s*luy[ệê]n)\s*\d+", txt, re.IGNORECASE):
            item_style = "vdhl"
            break

    # Trích xuất tiêu đề bìa & cấp phê duyệt từ mẫu
    cover_title = f"HUẤN LUYỆN {stem.upper()}"
    for line in cover_txts + appr_txts:
        if re.match(r"^(?:HUẤN\s*LUYỆN|HỢP\s*LUYỆN|THÔNG\s*QUA\s*GIÁO\s*ÁN|KIỂM\s*TRA\s*TUẦN)\b", line, re.IGNORECASE):
            cover_title = line.strip().upper()
            break

    dummy_base = {"approver": "TIỂU ĐOÀN TRƯỞNG", "unit_upper": "TIỂU ĐOÀN ...", "unit_maker": "ĐẠI ĐỘI ...", "maker_role": "ĐẠI ĐỘI TRƯỞNG"}
    meta_tpl = _extract_doc_metadata(cover_txts, appr_txts, dummy_base, stem)

    # Trích xuất cấu trúc bảng Phần 2 và bảng KQKT Phần 3
    p2_tables = [x for x in extracted["part2"] if x["type"] == "table" and not x.get("is_kqkt")]
    part2_mode = "prose"
    table_cols: List[Tuple[str, float]] = []
    has_col_num_row = False
    has_practice_table6 = False
    practice_cols: List[Tuple[str, float]] = []

    if p2_tables:
        main_tbl = p2_tables[0]
        num_c = main_tbl["cols"]
        w_list = _compute_preserved_table_widths(main_tbl, {}, printable_cm)
        # Ghép nhãn tiêu đề từng cột từ dòng 0 (và dòng 1 nếu gộp 2 tầng)
        col_labels = [f"CỘT {i + 1}" for i in range(num_c)]
        if main_tbl["rows"]:
            for c_info in main_tbl["rows"][0]:
                lbl = " ".join(p["text"] for p in c_info["paras"]).strip()
                sc = c_info["start_col"]
                if sc < num_c and lbl:
                    for k in range(sc, min(num_c, sc + c_info["grid_span"])):
                        col_labels[k] = lbl
            if len(main_tbl["rows"]) >= 2:
                r1_txts = ["".join(p["text"] for p in c["paras"]).strip() for c in main_tbl["rows"][1]]
                if r1_txts and all(t.isdigit() and int(t) == idx + 1 for idx, t in enumerate(r1_txts)):
                    has_col_num_row = True
                elif any(c["grid_span"] > 1 for c in main_tbl["rows"][0]):
                    for c_info in main_tbl["rows"][1]:
                        if c_info["v_merge"] != "continue":
                            sub_lbl = " ".join(p["text"] for p in c_info["paras"]).strip()
                            if sub_lbl and c_info["start_col"] < num_c:
                                col_labels[c_info["start_col"]] = sub_lbl

        table_cols = [(col_labels[i], w_list[i]) for i in range(num_c)]
        part2_mode = "table5_ktcdbb" if (num_c == 5 and "TỔ CHỨC" in col_labels[0].upper()) else f"custom_table_{num_c}"

        if len(p2_tables) >= 2 and p2_tables[1]["cols"] == 6:
            has_practice_table6 = True
            p6 = p2_tables[1]
            w6 = _compute_preserved_table_widths(p6, {}, printable_cm)
            lbl6 = [
                (" ".join(p["text"] for p in p6["rows"][0][i]["paras"]).strip() if i < len(p6["rows"][0]) else f"CỘT {i + 1}")
                for i in range(6)
            ]
            practice_cols = [(lbl6[i], w6[i]) for i in range(6)]

    # Học tự động bộ quy tắc `rules` chi tiết từ file mẫu Word nạp vào
    learned_rules = dict(DEFAULT_RULES)
    cur_sec_tpl = "other"
    for it in extracted["part1"]:
        if it["type"] != "para":
            continue
        t_p = it["text"]
        m_r = _ROMAN_ANY_RE.match(t_p)
        if m_r:
            cur_sec_tpl = _detect_roman_section_type(m_r.group(2))
            continue
        if cur_sec_tpl == "muc_dich" and re.match(r"^1\.\s*Mục\s*đích", t_p, re.IGNORECASE):
            learned_rules["p1_muc_dich_colon"] = ":" in t_p
        elif cur_sec_tpl == "thoi_gian" and re.match(r"^1\.\s*Thời\s*gian\s*chuẩn\s*bị", t_p, re.IGNORECASE):
            learned_rules["p1_tg_chuanbi_colon"] = ":" in t_p
        elif cur_sec_tpl == "thoi_gian" and format_aligned_date_line(t_p):
            learned_rules["p1_tg_chuanbi_bullet"] = t_p.lstrip().startswith(("-", "+"))
        elif cur_sec_tpl == "to_chuc_pp" and re.match(r"^a[\)\.]\s*(?:Chuẩn\s*bị|Cán\s*bộ)", t_p, re.IGNORECASE):
            learned_rules["p1_pp_alpha_colon"] = ":" in t_p
        elif cur_sec_tpl == "bao_dam" and re.match(r"^\d+\s*[\.\-\)]", t_p):
            if re.search(r"bảo\s*đảm\s*an\s*toàn", t_p, re.IGNORECASE):
                learned_rules["p1_baodam_3_colon"] = ":" in t_p
            elif re.search(r"cán\s*bộ\s*huấn\s*luyện|tài\s*liệu", t_p, re.IGNORECASE):
                learned_rules["p1_baodam_1_colon"] = ":" in t_p
            elif re.search(r"phân\s*đội|vật\s*chất", t_p, re.IGNORECASE):
                learned_rules["p1_baodam_2_colon"] = ":" in t_p

    if any(re.match(r"^1\.\s*Phê\s*duyệt\s*kế\s*hoạch", x, re.IGNORECASE) for x in appr_txts):
        learned_rules["approval_style"] = "khtqga"
        learned_rules["part_title_two_lines"] = True
    if p2_tables:
        t0 = p2_tables[0]
        c0_h = " ".join(p["text"].upper() for p in t0["rows"][0][0]["paras"]).strip() if (t0["rows"] and t0["rows"][0]) else ""
        hdr_sample = " ".join(p["text"] for c in (t0["rows"][0] if t0["rows"] else []) for p in c["paras"]).strip()
        learned_rules["p2_table_outer_tt"] = (t0["cols"] == 5 and c0_h in ("TT", "STT", "SỐ TT"))
        learned_rules["p2_table_header_upper"] = bool(hdr_sample) and (hdr_sample == hdr_sample.upper())
        if has_col_num_row and len(t0["rows"]) >= 2:
            learned_rules["p2_table_col_num_bold"] = any(p.get("bold") for c in t0["rows"][1] for p in c["paras"])
    for it in extracted["part3"]:
        if it["type"] == "para" and re.match(r"^III\.\s*THỜI\s*GIAN\s*:\s*\S+", it["text"], re.IGNORECASE):
            learned_rules["p3_tg_inline"] = True
        elif it["type"] == "table" and it.get("is_kqkt") and it["rows"]:
            kh = " ".join(p["text"] for c in it["rows"][0] for p in c["paras"])
            if "CB" in kh and "ĐV" in kh:
                learned_rules["p3_kqkt_header_style"] = "upper_cb_dv"
            elif kh == kh.upper():
                learned_rules["p3_kqkt_header_style"] = "upper_full"

    for it in extracted["part2"]:
        if it["type"] == "para" and it.get("kind") == "alpha_sub":
            learned_rules["p2_alpha_colon_when_standalone"] = ":" in it["text"]
            break

    has_check_p3 = bool(extracted["has_any_kqkt"] or extracted["part3"])
    style_lbl = "Phần/VĐHL" if item_style == "phan_vdhl" else ("VĐHL" if item_style == "vdhl" else "1. 2.")
    badge = f"{style_lbl} • {f'Bảng {len(table_cols)} cột' if table_cols else 'Văn xuôi'}"

    profile_out: Dict[str, Any] = {
        "id": pid,
        "short_name": f"★ {stem[:16]}",
        "name": f"{stem} ({badge})",
        "is_custom": True,
        "cover_doc_type": "KẾ HOẠCH" if "KẾ HOẠCH" in cover_title else "GIÁO ÁN",
        "cover_title": cover_title,
        "cover_style": "demuc_ngoac_bai",
        "approver": meta_tpl["approver_role"] or "TIỂU ĐOÀN TRƯỞNG",
        "unit_upper": meta_tpl["unit_upper"] or "TIỂU ĐOÀN ...",
        "unit_maker": meta_tpl["unit_maker"] or "ĐẠI ĐỘI ...",
        "maker_role": meta_tpl["maker_role"] or "ĐẠI ĐỘI TRƯỞNG",
        "content_item_style": item_style,
        "part1_title": "Phần một: Ý ĐỊNH HUẤN LUYỆN",
        "part2_title": "Phần hai: THỰC HÀNH HUẤN LUYỆN",
        "part3_title": "Phần ba: KIỂM TRA KẾT THÚC HUẤN LUYỆN",
        "part2_mode": part2_mode,
        "has_col_num_row": has_col_num_row,
        "has_practice_table6": has_practice_table6,
        "has_check_part3": has_check_p3,
        "rules": learned_rules,
        "page": {
            "width_cm": w_cm,
            "height_cm": h_cm,
            "top_cm": t_cm,
            "bottom_cm": b_cm,
            "left_cm": l_cm,
            "right_cm": r_cm,
        },
    }
    if table_cols:
        profile_out["table_cols"] = table_cols
    if practice_cols:
        profile_out["practice_cols"] = practice_cols
        profile_out["practice_title"] = "B. TỔ CHỨC LUYỆN TẬP"
    return profile_out


def _clone_raw_elements_into_doc(out_doc: Document, raw_els: List[Any], src_part, page_break_first: bool = False):
    """Sao chép nguyên trạng các phần tử XML gốc (kèm ảnh/quan hệ nhúng) cho khối mà người dùng tắt chuẩn hóa."""
    body = out_doc.element.body
    # Chèn ngay trước <w:sectPr> cuối tài liệu
    sectPr = body.find(qn("w:sectPr"))
    for idx, el in enumerate(raw_els):
        cloned = _copy_xml_with_rels(el, src_part, out_doc.part)
        if page_break_first and idx == 0 and cloned.tag.endswith("}p"):
            pPr = cloned.find(qn("w:pPr"))
            if pPr is None:
                pPr = OxmlElement("w:pPr")
                cloned.insert(0, pPr)
            if pPr.find(qn("w:pageBreakBefore")) is None:
                pPr.append(OxmlElement("w:pageBreakBefore"))
        if sectPr is not None:
            sectPr.addprevious(cloned)
        else:
            body.append(cloned)


def normalize_lesson_plan(
    source_path: str,
    output_path: str,
    profile_id: str,
    custom_profiles: Optional[Dict[str, Dict[str, Any]]] = None,
    options: Optional[Dict[str, bool]] = None,
    original_name: Optional[str] = None,
) -> Dict[str, Any]:
    """
    Chuẩn hóa toàn diện giáo án theo 3 khối độc lập (Bìa / Phê duyệt / Nội dung):
      - Bật khối nào -> chuẩn hóa/dựng chuẩn khối đó theo đúng mẫu Lữ đoàn 96 (bảo toàn thông tin thật đã có).
      - Tắt khối nào -> nếu file gốc đã có sẵn khối đó thì giữ nguyên 100% không xóa mất dữ liệu; nếu chưa có thì không chèn mới.
    """
    opts = {
        "include_cover": True,
        "include_approval": True,
        "include_content": True,
        "convert_part2_table": True,
        "add_check_part3": True,
    }
    if options:
        opts.update(options)

    all_profiles = dict(PROFILES)
    if custom_profiles:
        all_profiles.update(custom_profiles)
    if profile_id not in all_profiles:
        raise ValueError(f"Không tìm thấy mẫu giáo án '{profile_id}'.")
    profile = all_profiles[profile_id]

    page_cfg = dict(DEFAULT_PAGE)
    if "page" in profile:
        page_cfg.update(profile["page"])

    src_doc = Document(source_path)
    num_prefix_map = _build_num_prefix_map(src_doc)
    cover_els, appr_els, body_els, cover_txts, appr_txts = _partition_document_zones(src_doc, num_prefix_map=num_prefix_map)

    # Dùng original_name (nếu truyền từ word_bridge) để không bao giờ dính tiền tố file tạm 'ga_tmp_...'
    clean_stem = original_name or Path(source_path).stem
    clean_stem = re.sub(r"^ga_tmp_\d+_", "", clean_stem)
    doc_meta = _extract_doc_metadata(cover_txts, appr_txts, profile, clean_stem)

    out_doc = Document()
    _setup_page_and_header(out_doc, page_cfg)

    has_prev = False

    # --- KHỐI 1: TRANG BÌA ---
    if opts["include_cover"]:
        _build_cover_page(out_doc, profile, doc_meta, page_cfg)
        has_prev = True
    elif cover_els:
        _clone_raw_elements_into_doc(out_doc, cover_els, src_doc.part, page_break_first=False)
        has_prev = True

    # --- KHỐI 2: TRANG PHÊ DUYỆT ---
    if opts["include_approval"]:
        _build_approval_page(out_doc, profile, doc_meta, page_cfg, page_break=has_prev)
        has_prev = True
    elif appr_els:
        _clone_raw_elements_into_doc(out_doc, appr_els, src_doc.part, page_break_first=has_prev)
        has_prev = True

    # --- KHỐI 3: NỘI DUNG GIÁO ÁN (PHẦN 1 - PHẦN 2 - PHẦN 3) ---
    if opts["include_content"]:
        extracted = _extract_body_parts(body_els, src_doc, num_prefix_map=num_prefix_map)
        if extracted["part1"]:
            _render_structured_items(
                out_doc, extracted["part1"], profile, page_cfg,
                first_break=has_prev, section_name="part1",
                convert_tables=opts.get("convert_part2_table", True),
                src_part=src_doc.part,
            )
            has_prev = True
        _build_part2_and_3(
            out_doc, profile, extracted, page_cfg, opts,
            has_prev_block=has_prev, src_part=src_doc.part,
        )
    elif body_els:
        _clone_raw_elements_into_doc(out_doc, body_els, src_doc.part, page_break_first=has_prev)

    Path(output_path).parent.mkdir(parents=True, exist_ok=True)
    out_doc.save(output_path)
    return {
        "ok": True,
        "profile_name": profile["name"],
        "output_path": str(output_path),
    }
