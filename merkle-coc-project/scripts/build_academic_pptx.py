from __future__ import annotations

import json
import statistics
from pathlib import Path
from typing import List, Tuple

import pandas as pd
from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.dml.color import RGBColor
from pptx.enum.chart import XL_CHART_TYPE, XL_LEGEND_POSITION
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Inches, Pt

ROOT = Path(__file__).resolve().parents[1]
RESULTS_DIR = ROOT / "results"
DOCS_DIR = ROOT / "docs"
DOCS_DIR.mkdir(parents=True, exist_ok=True)
OUT_PPTX = DOCS_DIR / "Slide_Thuyet_Trinh_Merkle_CoC_v2.pptx"

# HUTECH Academic Palette (strictly clean: white background, red titles, dark blue + black body)
WHITE = RGBColor(0xFF, 0xFF, 0xFF)
RED = RGBColor(0xC0, 0x00, 0x00)        # Chapter & slide titles
NAVY = RGBColor(0x00, 0x20, 0x60)       # Subheadings, table headers, diagram accents
BLACK = RGBColor(0x1F, 0x29, 0x37)      # Body text
SLATE = RGBColor(0x64, 0x74, 0x8B)      # Footers, captions
LIGHT_BG = RGBColor(0xF4, 0xF6, 0xF9)   # Subtle table alt row / neutral diagram fill
LIGHT_BLUE = RGBColor(0xE8, 0xEE, 0xF7) # Diagram highlight fill
LIGHT_RED = RGBColor(0xFD, 0xEC, 0xEC)  # Alert / gap highlight fill
BORDER_GRAY = RGBColor(0xCB, 0xD5, 0xE1)
TEAL = RGBColor(0x0F, 0x76, 0x6E)       # Semantic accent for proposed system in charts

FONT_NAME = "Arial"
TOTAL_SLIDES = 16


def set_slide_bg_white(slide) -> None:
    bg = slide.background
    fill = bg.fill
    fill.solid()
    fill.fore_color.rgb = WHITE


def add_header_footer(slide, section_label: str, title: str, slide_num: int) -> None:
    set_slide_bg_white(slide)

    # Top-left section tag (small dark blue)
    tb_sec = slide.shapes.add_textbox(Inches(0.55), Inches(0.22), Inches(9.5), Inches(0.32))
    p_sec = tb_sec.text_frame.paragraphs[0]
    p_sec.text = section_label.upper()
    p_sec.font.name = FONT_NAME
    p_sec.font.size = Pt(11)
    p_sec.font.bold = True
    p_sec.font.color.rgb = NAVY

    # Main slide title (Red, bold)
    tb_t = slide.shapes.add_textbox(Inches(0.55), Inches(0.50), Inches(12.2), Inches(0.55))
    tf_t = tb_t.text_frame
    tf_t.word_wrap = True
    p_t = tf_t.paragraphs[0]
    p_t.text = title
    p_t.font.name = FONT_NAME
    p_t.font.size = Pt(22)
    p_t.font.bold = True
    p_t.font.color.rgb = RED

    # Thin red rule under header
    line = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.55), Inches(1.10), Inches(12.23), Inches(0.03))
    line.fill.solid()
    line.fill.fore_color.rgb = RED
    line.line.fill.background()

    # Footer separator line
    f_line = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.55), Inches(7.02), Inches(12.23), Inches(0.015))
    f_line.fill.solid()
    f_line.fill.fore_color.rgb = BORDER_GRAY
    f_line.line.fill.background()

    # Footer left
    tb_fl = slide.shapes.add_textbox(Inches(0.55), Inches(7.07), Inches(9.5), Inches(0.3))
    p_fl = tb_fl.text_frame.paragraphs[0]
    p_fl.text = "Đồ án An toàn & Bảo mật HTTT  |  Tự động hóa Chain of Custody bằng Merkle Log"
    p_fl.font.name = FONT_NAME
    p_fl.font.size = Pt(10)
    p_fl.font.color.rgb = SLATE

    # Footer right (slide number)
    tb_fr = slide.shapes.add_textbox(Inches(11.3), Inches(7.07), Inches(1.48), Inches(0.3))
    p_fr = tb_fr.text_frame.paragraphs[0]
    p_fr.text = f"{slide_num} / {TOTAL_SLIDES}"
    p_fr.alignment = PP_ALIGN.RIGHT
    p_fr.font.name = FONT_NAME
    p_fr.font.size = Pt(10)
    p_fr.font.bold = True
    p_fr.font.color.rgb = NAVY


def add_bullets(
    slide,
    left: float,
    top: float,
    width: float,
    height: float,
    items: List[Tuple[str, str]],
    font_size: int = 14,
    heading: str | None = None,
) -> None:
    """Add concise structured bullets: list of (bold_prefix, normal_text)."""
    tb = slide.shapes.add_textbox(Inches(left), Inches(top), Inches(width), Inches(height))
    tf = tb.text_frame
    tf.word_wrap = True
    tf.margin_left = Inches(0.05)
    tf.margin_right = Inches(0.05)
    tf.margin_top = Inches(0.02)
    tf.margin_bottom = Inches(0.02)

    first = True
    if heading:
        p = tf.paragraphs[0]
        p.text = heading
        p.font.name = FONT_NAME
        p.font.size = Pt(font_size + 2)
        p.font.bold = True
        p.font.color.rgb = NAVY
        p.space_after = Pt(8)
        first = False

    for prefix, body in items:
        p = tf.paragraphs[0] if first else tf.add_paragraph()
        first = False
        p.space_after = Pt(7)
        if prefix:
            r1 = p.add_run()
            r1.text = f"▪ {prefix}: "
            r1.font.name = FONT_NAME
            r1.font.size = Pt(font_size)
            r1.font.bold = True
            r1.font.color.rgb = NAVY
            r2 = p.add_run()
            r2.text = body
            r2.font.name = FONT_NAME
            r2.font.size = Pt(font_size)
            r2.font.color.rgb = BLACK
        else:
            r = p.add_run()
            r.text = f"▪ {body}"
            r.font.name = FONT_NAME
            r.font.size = Pt(font_size)
            r.font.color.rgb = BLACK


def add_clean_table(
    slide,
    left: float,
    top: float,
    width: float,
    height: float,
    headers: List[str],
    rows: List[List[str]],
    col_widths: List[float] | None = None,
    font_size: int = 12,
) -> None:
    tbl_shape = slide.shapes.add_table(
        1 + len(rows), len(headers), Inches(left), Inches(top), Inches(width), Inches(height)
    )
    table = tbl_shape.table
    if col_widths:
        for i, w in enumerate(col_widths):
            table.columns[i].width = Inches(w)

    # Header row
    for c, h in enumerate(headers):
        cell = table.cell(0, c)
        cell.fill.solid()
        cell.fill.fore_color.rgb = NAVY
        cell.vertical_anchor = MSO_ANCHOR.MIDDLE
        p = cell.text_frame.paragraphs[0]
        p.text = h
        p.font.name = FONT_NAME
        p.font.size = Pt(font_size)
        p.font.bold = True
        p.font.color.rgb = WHITE
        p.alignment = PP_ALIGN.CENTER

    # Data rows
    for r_idx, row in enumerate(rows, start=1):
        bg = WHITE if r_idx % 2 == 1 else LIGHT_BG
        for c_idx, val in enumerate(row):
            cell = table.cell(r_idx, c_idx)
            cell.fill.solid()
            cell.fill.fore_color.rgb = bg
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            p = cell.text_frame.paragraphs[0]
            p.text = str(val)
            p.font.name = FONT_NAME
            p.font.size = Pt(font_size)
            p.font.color.rgb = BLACK
            if c_idx == 0:
                p.font.bold = True
                p.font.color.rgb = NAVY
            p.alignment = PP_ALIGN.LEFT if c_idx == 0 else PP_ALIGN.CENTER


def add_box(
    slide,
    left: float,
    top: float,
    width: float,
    height: float,
    title: str,
    subtitle: str = "",
    fill_rgb: RGBColor = LIGHT_BG,
    border_rgb: RGBColor = NAVY,
    title_rgb: RGBColor = NAVY,
    font_size: int = 12,
) -> None:
    shape = slide.shapes.add_shape(
        MSO_SHAPE.RECTANGLE, Inches(left), Inches(top), Inches(width), Inches(height)
    )
    shape.fill.solid()
    shape.fill.fore_color.rgb = fill_rgb
    shape.line.color.rgb = border_rgb
    shape.line.width = Pt(1.25)
    tf = shape.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    tf.margin_left = Inches(0.08)
    tf.margin_right = Inches(0.08)
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.CENTER
    r = p.add_run()
    r.text = title
    r.font.name = FONT_NAME
    r.font.size = Pt(font_size)
    r.font.bold = True
    r.font.color.rgb = title_rgb
    if subtitle:
        p2 = tf.add_paragraph()
        p2.alignment = PP_ALIGN.CENTER
        p2.space_before = Pt(3)
        r2 = p2.add_run()
        r2.text = subtitle
        r2.font.name = FONT_NAME
        r2.font.size = Pt(font_size - 1.5)
        r2.font.color.rgb = BLACK


def add_arrow_right(slide, left: float, top: float, width: float = 0.32, height: float = 0.24) -> None:
    arr = slide.shapes.add_shape(
        MSO_SHAPE.RIGHT_ARROW, Inches(left), Inches(top), Inches(width), Inches(height)
    )
    arr.fill.solid()
    arr.fill.fore_color.rgb = NAVY
    arr.line.fill.background()


def add_arrow_down(slide, left: float, top: float, width: float = 0.24, height: float = 0.28) -> None:
    arr = slide.shapes.add_shape(
        MSO_SHAPE.DOWN_ARROW, Inches(left), Inches(top), Inches(width), Inches(height)
    )
    arr.fill.solid()
    arr.fill.fore_color.rgb = RED
    arr.line.fill.background()


def build_deck() -> None:
    eda = json.loads((RESULTS_DIR / "eda_summary.json").read_text(encoding="utf-8"))
    exp = json.loads((RESULTS_DIR / "experiment_results.json").read_text(encoding="utf-8"))
    bench_df = pd.read_csv(RESULTS_DIR / "benchmark_runs.csv")
    tamper_df = pd.read_csv(RESULTS_DIR / "tamper_matrix.csv")
    ml_df = pd.read_csv(RESULTS_DIR / "antiforensics_triage.csv")

    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    blank = prs.slide_layouts[6]

    # =========================================================================
    # SLIDE 1: TRANG BÌA (HUTECH ACADEMIC STYLE)
    # =========================================================================
    s1 = prs.slides.add_slide(blank)
    set_slide_bg_white(s1)

    # Top red institutional accent bar
    bar = s1.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), Inches(13.333), Inches(0.18))
    bar.fill.solid()
    bar.fill.fore_color.rgb = RED
    bar.line.fill.background()

    # Editable placeholder for official HUTECH logo
    add_box(
        s1, 0.65, 0.45, 2.3, 0.85,
        "[Chèn Logo HUTECH]",
        "(Không có file ảnh trong workspace)",
        fill_rgb=WHITE, border_rgb=BORDER_GRAY, title_rgb=SLATE, font_size=11
    )

    tb_org = s1.shapes.add_textbox(Inches(3.2), Inches(0.45), Inches(9.5), Inches(0.9))
    p_o1 = tb_org.text_frame.paragraphs[0]
    p_o1.text = "BÁO CÁO ĐỒ ÁN MÔN HỌC: AN TOÀN VÀ BẢO MẬT HỆ THỐNG THÔNG TIN"
    p_o1.font.name = FONT_NAME
    p_o1.font.size = Pt(14)
    p_o1.font.bold = True
    p_o1.font.color.rgb = NAVY
    p_o2 = tb_org.text_frame.add_paragraph()
    p_o2.text = "Khoa Công nghệ Thông tin  |  Trường Đại học Công nghệ TP.HCM (HUTECH) [Kiểm tra lại tên Khoa/Lớp]"
    p_o2.font.name = FONT_NAME
    p_o2.font.size = Pt(12)
    p_o2.font.color.rgb = SLATE

    # Center title block
    tb_title = s1.shapes.add_textbox(Inches(0.8), Inches(2.0), Inches(11.7), Inches(1.8))
    tf_t = tb_title.text_frame
    tf_t.word_wrap = True
    pt1 = tf_t.paragraphs[0]
    pt1.text = "TỰ ĐỘNG HÓA CHAIN OF CUSTODY VÀ\nKIỂM TRA TOÀN VẸN BẰNG MERKLE LOG"
    pt1.alignment = PP_ALIGN.CENTER
    pt1.font.name = FONT_NAME
    pt1.font.size = Pt(30)
    pt1.font.bold = True
    pt1.font.color.rgb = RED

    pt2 = tf_t.add_paragraph()
    pt2.text = "\nNguyên mẫu thực nghiệm Python + SQLite + Chữ ký số Ed25519 + RBAC + RFC 6962 Merkle Log\nTái lập có chọn lọc bài báo Q1 (Ebert et al., 2025 — DOI: 10.1093/cybsec/tyaf019)"
    pt2.alignment = PP_ALIGN.CENTER
    pt2.font.name = FONT_NAME
    pt2.font.size = Pt(14)
    pt2.font.color.rgb = NAVY

    # Divider line
    d_line = s1.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(3.2), Inches(4.35), Inches(6.93), Inches(0.03))
    d_line.fill.solid()
    d_line.fill.fore_color.rgb = NAVY
    d_line.line.fill.background()

    # Metadata table (editable placeholders)
    add_clean_table(
        s1, 2.4, 4.7, 8.5, 1.85,
        ["Thông tin báo cáo", "Chi tiết (Cần sinh viên điền trước khi nộp)"],
        [
            ["Sinh viên thực hiện", "[Họ và tên — MSSV]"],
            ["Giảng viên hướng dẫn", "[Học hàm/Học vị — Họ tên GVHD]"],
            ["Môi trường tái lập", f"Python {exp['environment']['python']} | SQLite | Ed25519 | Seeds: {exp['environment']['seeds']}"],
            ["Dữ liệu kiểm chứng", "adf_fp.csv (9.721 sự kiện, SHA-256: 22aee1a8173caaaa...)"],
        ],
        col_widths=[2.8, 5.7],
        font_size=12,
    )

    # =========================================================================
    # SLIDE 2: NỘI DUNG TRÌNH BÀY (OUTLINE 7 PHẦN)
    # =========================================================================
    s2 = prs.slides.add_slide(blank)
    add_header_footer(s2, "Tổng quan bài báo cáo", "Nội dung trình bày", 2)
    add_clean_table(
        s2, 0.7, 1.45, 11.9, 5.15,
        ["Phần", "Nội dung chính", "Slide"],
        [
            ["Phần 1. Giới thiệu", "Bối cảnh Chain of Custody, vấn đề anti-forensics và 5 khoảng trống bài báo nền", "3"],
            ["Phần 2. Mục tiêu nghiên cứu", "Mục tiêu tổng quát, mục tiêu cụ thể (RQ1–RQ2), phạm vi và đối tượng đánh giá", "4"],
            ["Phần 3. Cơ sở lý thuyết & Phương pháp", "Taxonomy sự cố, Ed25519, RFC 6962 Merkle Log, kiến trúc, RBAC & EDA dữ liệu", "5 – 8"],
            ["Phần 4. Kết quả thực nghiệm", "Kiểm thử giả mạo (A1–A6), hiệu năng mở rộng 3 seed và nhánh cảnh báo ML", "9 – 11"],
            ["Phần 5. Thảo luận", "Phân tích hiệu quả bảo mật, đánh đổi chi phí lưu trữ/hiệu năng và ứng dụng", "12"],
            ["Phần 6. Giới hạn nghiên cứu", "Giới hạn phạm vi lưu trữ cục bộ, cơ chế chưa triển khai và đặc tính dữ liệu", "13"],
            ["Phần 7. Kết luận & Tham khảo", "Tổng kết đóng góp, hướng phát triển và danh mục DOI kiểm chứng", "14 – 16"],
        ],
        col_widths=[3.4, 7.3, 1.2],
        font_size=13,
    )

    # =========================================================================
    # SLIDE 3: PHẦN 1. GIỚI THIỆU
    # =========================================================================
    s3 = prs.slides.add_slide(blank)
    add_header_footer(s3, "Phần 1. Giới thiệu", "Bối cảnh, vấn đề bảo mật và khoảng trống từ bài báo nền", 3)

    add_bullets(
        s3, 0.55, 1.35, 5.7, 5.4,
        [
            ("Bối cảnh", "Chuỗi lưu giữ chứng cứ (Chain of Custody - CoC) ghi nhận toàn bộ quá trình nhận, bàn giao, phân tích và lưu trữ chứng cứ số."),
            ("Vấn đề bảo mật", "Lưu nhật ký phẳng (SQLite + SHA-256 độc lập từng dòng) dễ bị tấn công anti-forensics: xóa log (ClearLogs), sửa thời gian (Timestomped) hoặc băm lại dòng."),
            ("Bài báo nền Q1", "Ebert et al. (2025, Journal of Cybersecurity, DOI: 10.1093/cybsec/tyaf019) áp dụng khoa học an toàn mở rộng phân loại sự cố (gồm near-miss) và trách nhiệm liên tổ chức."),
            ("Định hướng đề tài", "Tái lập có chọn lọc phân loại sự cố của bài báo gốc và bổ sung biến thể kỹ thuật Merkle-CoC có kiểm chứng mật mã."),
        ],
        font_size=13,
        heading="Đặt vấn đề",
    )

    add_clean_table(
        s3, 6.5, 1.35, 6.28, 5.2,
        ["5 khoảng trống của bài báo gốc (tyaf019)", "Giải pháp triển khai trong Merkle-CoC"],
        [
            ["1. Thiếu cơ chế chống giả mạo mật mã sau khi ghi log", "Cây Merkle tách miền RFC 6962 + liên kết prev_root"],
            ["2. Thiếu bằng chứng chống chối bỏ khi bàn giao", "Chữ ký số bất đối xứng Ed25519 cho từng sự kiện"],
            ["3. Thiếu lược đồ chứng cứ & kiểm soát quyền truy cập", "EvidenceEvent JSON chuẩn tắc (9 trường) + RBAC 4 vai trò"],
            ["4. Chưa kiểm thử trước hành vi anti-forensics", "6 kịch bản kiểm thử tấn công A1–A6 trên adf_fp.csv"],
            ["5. Thiếu benchmark định lượng hiệu năng hệ thống", "Thực nghiệm 3 seeds (42, 1337, 2025) ở N = 1k, 5k, 9.721"],
        ],
        col_widths=[3.15, 3.13],
        font_size=12,
    )

    # =========================================================================
    # SLIDE 4: PHẦN 2. MỤC TIÊU NGHIÊN CỨU
    # =========================================================================
    s4 = prs.slides.add_slide(blank)
    add_header_footer(s4, "Phần 2. Mục tiêu nghiên cứu", "Mục tiêu, câu hỏi nghiên cứu, phạm vi và đối tượng đánh giá", 4)

    add_clean_table(
        s4, 0.55, 1.4, 12.23, 5.3,
        ["Hạng mục", "Nội dung xác định cho đề tài"],
        [
            [
                "Mục tiêu tổng quát",
                "Xây dựng và đánh giá nguyên mẫu hệ thống tự động hóa Chain of Custody (Merkle-CoC) bảo đảm toàn vẹn, chống chối bỏ và kiểm soát truy cập trên môi trường cục bộ tái lập được.",
            ],
            [
                "Mục tiêu cụ thể",
                "1) Chuyển hóa phân loại sự cố của Ebert et al. (2025) thành lược đồ EvidenceEvent kèm cảnh báo NEAR_MISS_ALERT.\n"
                "2) Triển khai hệ thống nền Baseline (SQLite + SHA-256 phẳng) và biến thể Merkle-CoC (Ed25519 + RBAC + Merkle Log).\n"
                "3) Đánh giá đối chứng có kiểm soát (3 seeds) về tỷ lệ phát hiện giả mạo (6 tấn công), thời gian xử lý và kiểm toán rò rỉ dữ liệu.",
            ],
            [
                "Câu hỏi nghiên cứu",
                "• RQ1: Merkle-CoC có phát hiện được các điểm mù của Baseline (băm lại, xóa dòng, tráo thứ tự, sai quyền, giả chữ ký) không?\n"
                "• RQ2: Chi phí hiệu năng của Ed25519 và Merkle Log có khả thi và giữ thời gian xác minh cục bộ O(log N) dưới 1 ms không?",
            ],
            [
                "Phạm vi & Đối tượng",
                "• Phạm vi triển khai: Nguyên mẫu Python 3.11 + SQLite + cryptography (Ed25519), tập dữ liệu adf_fp.csv (9.721 dòng).\n"
                "• Đối tượng đánh giá: BaselineCoCStore vs. MerkleCoCStore; nhánh phân loại phụ trợ Logistic Regression & Random Forest.",
            ],
        ],
        col_widths=[2.7, 9.53],
        font_size=13,
    )

    # =========================================================================
    # SLIDE 5: PHẦN 3. CƠ SỞ LÝ THUYẾT VÀ PHƯƠNG PHÁP
    # =========================================================================
    s5 = prs.slides.add_slide(blank)
    add_header_footer(s5, "Phần 3. Cơ sở lý thuyết và phương pháp", "Phân tách Cơ sở lý thuyết và Cơ chế đã triển khai thực tế", 5)

    add_clean_table(
        s5, 0.55, 1.38, 12.23, 5.35,
        ["Thành phần", "Cơ sở lý thuyết (Chuẩn / Bài báo)", "Triển khai thực tế trong dự án (src/)"],
        [
            [
                "Phân loại sự cố & CoC",
                "Ebert et al. (2025, DOI: 10.1093/cybsec/tyaf019): báo cáo sự cố chủ động, near-miss, trách nhiệm giải trình",
                "schema.py: EventType gồm RECEIVE, HANDOVER, ANALYZE, ARCHIVE và NEAR_MISS_ALERT; JSON chuẩn tắc 9 trường",
            ],
            [
                "Chống chối bỏ (Non-repudiation)",
                "Chữ ký số bất đối xứng đường cong Edwards (Ed25519)",
                "crypto_utils.py: Ed25519 (thư viện cryptography), ký trên chuỗi byte chuẩn tắc của từng sự kiện và checkpoint",
            ],
            [
                "Kiểm soát truy cập (Authorization)",
                "Mô hình phân quyền theo vai trò (Role-Based Access Control - RBAC)",
                "access_control.py: 4 vai trò (COLLECTOR, CUSTODIAN, ANALYST, AUDITOR); từ chối quyền bằng AccessDeniedError",
            ],
            [
                "Toàn vẹn nhật ký (Tamper-evidence)",
                "Cây Merkle chỉ thêm tách miền theo RFC 6962: Leaf = SHA256(0x00 || B), Node = SHA256(0x01 || L || R)",
                "merkle.py: Cập nhật tăng dần O(log N), tạo & kiểm chứng Inclusion Proof O(log N) chống tấn công tiền ảnh thứ hai",
            ],
            [
                "Lưu trữ & Đối chứng",
                "So sánh công bằng cùng giao thức, cùng seed cố định và kiểm toán Data Leakage",
                "baseline_store.py vs. merkle_coc_store.py trên SQLite; run_experiments.py chạy 3 seeds (42, 1337, 2025)",
            ],
        ],
        col_widths=[2.3, 4.73, 5.2],
        font_size=12,
    )

    # =========================================================================
    # SLIDE 6: PHẦN 3. KIẾN TRÚC HỆ THỐNG (SƠ ĐỒ NATIVE CHỈNH SỬA ĐƯỢC)
    # =========================================================================
    s6 = prs.slides.add_slide(blank)
    add_header_footer(s6, "Phần 3. Cơ sở lý thuyết và phương pháp", "Kiến trúc xử lý sự kiện: Merkle-CoC so với Baseline", 6)

    # Row 1 label: Proposed Merkle-CoC Pipeline
    tb_p1 = s6.shapes.add_textbox(Inches(0.55), Inches(1.28), Inches(12.0), Inches(0.35))
    p_p1 = tb_p1.text_frame.paragraphs[0]
    p_p1.text = "A. Luồng ghi nhận & bảo chứng mật mã của biến thể Merkle-CoC (merkle_coc_store.py)"
    p_p1.font.name = FONT_NAME
    p_p1.font.size = Pt(13)
    p_p1.font.bold = True
    p_p1.font.color.rgb = NAVY

    # 5-step horizontal flowchart (100% editable native shapes)
    y_box = 1.72
    h_box = 1.65
    add_box(s6, 0.55, y_box, 2.05, h_box, "1. EvidenceEvent", "JSON chuẩn tắc 9 trường\n(gắn prev_root trước đó)", LIGHT_BLUE, NAVY, NAVY, 12)
    add_arrow_right(s6, 2.68, y_box + 0.70, 0.30, 0.24)
    add_box(s6, 3.06, y_box, 2.05, h_box, "2. Kiểm tra RBAC", "Xác thực vai trò & quyền\nChặn nếu sai quyền", LIGHT_BLUE, NAVY, NAVY, 12)
    add_arrow_right(s6, 5.19, y_box + 0.70, 0.30, 0.24)
    add_box(s6, 5.57, y_box, 2.05, h_box, "3. Ký số Ed25519", "sigma_i = Sign(sk, B_i)\nĐảm bảo chống chối bỏ", LIGHT_BLUE, NAVY, NAVY, 12)
    add_arrow_right(s6, 7.70, y_box + 0.70, 0.30, 0.24)
    add_box(s6, 8.08, y_box, 2.15, h_box, "4. Merkle Log", "Leaf 0x00 || B_i\nCập nhật cây O(log N)", LIGHT_BLUE, NAVY, NAVY, 12)
    add_arrow_right(s6, 10.31, y_box + 0.70, 0.30, 0.24)
    add_box(s6, 10.69, y_box, 2.10, h_box, "5. SQLite & Anchor", "Lưu custody_events\nAuditor ký Checkpoint", LIGHT_RED, RED, RED, 12)

    # Verification path underneath
    add_arrow_down(s6, 9.03, 3.45, 0.24, 0.28)
    add_box(
        s6, 0.55, 3.82, 12.24, 0.92,
        "Cơ chế kiểm chứng hai chế độ:  (1) Xác minh đơn lẻ O(log N) qua Merkle Inclusion Proof + Ed25519   |   (2) Kiểm toán toàn bộ nhật ký đối chiếu Signed Checkpoint",
        "Phát hiện sai lệch trường dữ liệu, đứt chuỗi prev_root, xóa/tráo sự kiện, sai quyền RBAC và chữ ký không hợp lệ",
        WHITE, NAVY, NAVY, 11.5
    )

    # Row 2: Baseline comparison diagram
    tb_p2 = s6.shapes.add_textbox(Inches(0.55), Inches(4.95), Inches(12.0), Inches(0.35))
    p_p2 = tb_p2.text_frame.paragraphs[0]
    p_p2.text = "B. Hệ thống đối chứng Baseline (baseline_store.py — không chuỗi liên kết, không chữ ký, không RBAC)"
    p_p2.font.name = FONT_NAME
    p_p2.font.size = Pt(13)
    p_p2.font.bold = True
    p_p2.font.color.rgb = SLATE

    add_box(s6, 0.55, 5.38, 3.2, 1.25, "Dữ liệu sự kiện thô", "Không kiểm soát quyền RBAC\nKhông gắn prev_root", LIGHT_BG, BORDER_GRAY, BLACK, 12)
    add_arrow_right(s6, 3.90, 5.88, 0.38, 0.24)
    add_box(s6, 4.43, 5.38, 3.4, 1.25, "Băm SHA-256 từng dòng độc lập", "record_hash = SHA256(row)\nKhông có chữ ký số", LIGHT_BG, BORDER_GRAY, BLACK, 12)
    add_arrow_right(s6, 7.98, 5.88, 0.38, 0.24)
    add_box(s6, 8.51, 5.38, 4.28, 1.25, "Bảng SQLite phẳng (baseline_events)", "Điểm mù: Không phát hiện xóa dòng, tráo thứ tự,\nhoặc sửa dữ liệu kèm băm lại record_hash", LIGHT_RED, RED, RED, 11.5)

    # =========================================================================
    # SLIDE 7: PHẦN 3. MA TRẬN RBAC & MÔ HÌNH ĐE DỌA (THREAT MODEL)
    # =========================================================================
    s7 = prs.slides.add_slide(blank)
    add_header_footer(s7, "Phần 3. Cơ sở lý thuyết và phương pháp", "Kiểm soát truy cập (RBAC) và Mô hình đe dọa (Threat Model)", 7)

    tb_l = s7.shapes.add_textbox(Inches(0.55), Inches(1.25), Inches(6.5), Inches(0.35))
    pl = tb_l.text_frame.paragraphs[0]
    pl.text = "Ma trận phân quyền RBAC đã cài đặt (access_control.py)"
    pl.font.name = FONT_NAME
    pl.font.size = Pt(13)
    pl.font.bold = True
    pl.font.color.rgb = NAVY

    add_clean_table(
        s7, 0.55, 1.65, 6.7, 2.55,
        ["Vai trò", "RECEIVE", "HANDOVER", "ANALYZE", "ARCHIVE", "NEAR_MISS"],
        [
            ["COLLECTOR", "Cho phép", "Cho phép", "Từ chối", "Từ chối", "Cho phép"],
            ["CUSTODIAN", "Từ chối", "Cho phép", "Từ chối", "Cho phép", "Cho phép"],
            ["ANALYST", "Từ chối", "Cho phép", "Cho phép", "Từ chối", "Cho phép"],
            ["AUDITOR", "Từ chối", "Từ chối", "Từ chối", "Từ chối", "Từ chối*"],
        ],
        col_widths=[1.45, 1.05, 1.15, 1.0, 1.0, 1.05],
        font_size=11,
    )

    tb_n = s7.shapes.add_textbox(Inches(0.55), Inches(4.28), Inches(6.7), Inches(0.55))
    tb_n.text_frame.word_wrap = True
    pn = tb_n.text_frame.paragraphs[0]
    pn.text = "*Ghi chú: AUDITOR chỉ có quyền đọc, xác minh nhật ký và ký neo Merkle Root Checkpoint; mọi lệnh ghi sự kiện bị chặn bởi AccessDeniedError."
    pn.font.name = FONT_NAME
    pn.font.size = Pt(11)
    pn.font.italic = True
    pn.font.color.rgb = SLATE

    add_bullets(
        s7, 0.55, 4.95, 6.7, 1.9,
        [
            ("Ranh giới tin cậy (Trust Boundary)", "Kẻ tấn công có thể chiếm quyền ghi trực tiếp tệp SQLite cục bộ, nhưng không có khóa bí mật Ed25519 của tác nhân và không sửa được Checkpoint đã ký ngoài DB."),
        ],
        font_size=12,
        heading="Giả định mô hình đe dọa",
    )

    # Right side: 6 threat scenarios table
    tb_r = s7.shapes.add_textbox(Inches(7.5), Inches(1.25), Inches(5.3), Inches(0.35))
    pr = tb_r.text_frame.paragraphs[0]
    pr.text = "6 kịch bản tấn công đưa vào kiểm thử thực nghiệm"
    pr.font.name = FONT_NAME
    pr.font.size = Pt(13)
    pr.font.bold = True
    pr.font.color.rgb = NAVY

    add_clean_table(
        s7, 7.5, 1.65, 5.28, 5.05,
        ["Mã", "Kịch bản tấn công mô phỏng"],
        [
            ["A1", "FieldModification: Sửa cột timestamp trong SQLite"],
            ["A2", "RehashForgery: Sửa timestamp kèm tự tính lại mã băm dòng"],
            ["A3", "RowDeletion: Xóa bản ghi cuối (mô phỏng ClearLogs)"],
            ["A4", "EventReordering: Tráo đổi nội dung giữa 2 sự kiện"],
            ["A5", "UnauthorizedRBAC: Vai trò AUDITOR ghi nhận RECEIVE"],
            ["A6", "SignatureForgery: Làm hỏng / giả mạo chữ ký Ed25519"],
        ],
        col_widths=[0.75, 4.53],
        font_size=11.5,
    )

    # =========================================================================
    # SLIDE 8: PHẦN 3. DỮ LIỆU adf_fp.csv & KIỂM TOÁN RÒ RỈ (NATIVE CHART)
    # =========================================================================
    s8 = prs.slides.add_slide(blank)
    add_header_footer(s8, "Phần 3. Cơ sở lý thuyết và phương pháp", "Dữ liệu adf_fp.csv, Manifest kiểm chứng và Kiểm toán Data Leakage", 8)

    m = eda["manifest"]
    cb = eda["class_balance_Uses_Anti_Forensics"]
    add_clean_table(
        s8, 0.55, 1.38, 5.75, 4.15,
        ["Thuộc tính dữ liệu", "Giá trị quan sát trực tiếp"],
        [
            ["Tệp dữ liệu", "data/adf_fp.csv (868.718 byte)"],
            ["SHA-256 Checksum", m["sha256_checksum"][:24] + "..."],
            ["Kích thước bảng", f"{m['num_rows']:,} dòng x {m['num_columns']} cột"],
            ["Chất lượng dữ liệu", f"{m['exact_duplicate_rows']} trùng lặp | {m['empty_cells']} ô rỗng"],
            ["Khoảng thời gian", "09/04/2025 – 16/04/2025"],
            ["Cân bằng lớp nhãn", f"AF=1: {cb['1']:,} (70,0%) | AF=0: {cb['0']:,} (30,0%)"],
            ["Hành vi nổi bật", "ObfuscateCode (980), ClearLogs (962), TimestampChange (943)"],
        ],
        col_widths=[2.15, 3.60],
        font_size=11.5,
    )

    add_bullets(
        s8, 0.55, 5.65, 5.75, 1.25,
        [
            ("Phát hiện rò rỉ nhãn", "4 cờ nhị phân có P(AF=1 | flag=1) = 1,0000 -> bắt buộc tách khỏi tập đặc trưng sạch khi đánh giá phân loại."),
        ],
        font_size=11.5,
    )

    # Native editable Column Chart for Leakage Audit
    leak = eda["leakage_audit_binary_flags"]
    chart_data = CategoryChartData()
    flag_names = list(leak.keys())
    chart_data.categories = [f.replace("_", "\n") for f in flag_names]
    chart_data.add_series("P(Uses_AF=1 | flag=1)", [leak[k]["P(Uses_AF=1 | col=1)"] for k in flag_names])
    chart_data.add_series("P(Uses_AF=1 | flag=0)", [leak[k]["P(Uses_AF=1 | col=0)"] for k in flag_names])

    ch_shape = s8.shapes.add_chart(
        XL_CHART_TYPE.COLUMN_CLUSTERED, Inches(6.55), Inches(1.38), Inches(6.22), Inches(5.35), chart_data
    )
    chart = ch_shape.chart
    chart.has_title = True
    chart.chart_title.text_frame.text = "Kiểm toán rò rỉ nhãn: Xác suất có điều kiện theo cờ nhị phân"
    chart.chart_title.text_frame.paragraphs[0].font.name = FONT_NAME
    chart.chart_title.text_frame.paragraphs[0].font.size = Pt(12)
    chart.chart_title.text_frame.paragraphs[0].font.bold = True
    chart.chart_title.text_frame.paragraphs[0].font.color.rgb = NAVY
    chart.has_legend = True
    chart.legend.position = XL_LEGEND_POSITION.BOTTOM
    chart.legend.font.name = FONT_NAME
    chart.legend.font.size = Pt(11)
    chart.value_axis.maximum_scale = 1.15
    chart.value_axis.minimum_scale = 0.0
    chart.series[0].format.fill.solid()
    chart.series[0].format.fill.fore_color.rgb = RED
    chart.series[1].format.fill.solid()
    chart.series[1].format.fill.fore_color.rgb = NAVY

    # =========================================================================
    # SLIDE 9: PHẦN 4. KẾT QUẢ KIỂM THỬ GIẢ MẠO (A1–A6) — TABLE + NATIVE CHART
    # =========================================================================
    s9 = prs.slides.add_slide(blank)
    add_header_footer(s9, "Phần 4. Kết quả thực nghiệm", "Kết quả kiểm thử bảo mật và phát hiện giả mạo (6 kịch bản x 3 seeds)", 9)

    t_rows = []
    for _, r in tamper_df.iterrows():
        t_rows.append([
            r["scenario"].replace("_", ": "),
            f"{int(r['baseline_detected'])}/{int(r['trials'])} ({r['baseline_tdr']*100:.0f}%)",
            f"{int(r['merkle_detected'])}/{int(r['trials'])} ({r['merkle_tdr']*100:.0f}%)",
        ])
    t_rows.append(["Tổng hợp (18 lượt)", "3/18 (16,7%)", "18/18 (100%)"])

    add_clean_table(
        s9, 0.55, 1.38, 6.1, 4.15,
        ["Kịch bản kiểm thử", "Baseline", "Merkle-CoC"],
        t_rows,
        col_widths=[3.1, 1.5, 1.5],
        font_size=11.5,
    )

    add_bullets(
        s9, 0.55, 5.65, 6.1, 1.25,
        [
            ("Kiểm thử tự động", "Bộ tests/test_merkle_coc.py đạt 8/8 ca PASS; tỷ lệ báo động giả trên nhật ký sạch FPR = 0%."),
        ],
        font_size=11.5,
    )

    # Native editable Column Chart for Tamper Detection Rate (%)
    cd_tamper = CategoryChartData()
    cd_tamper.categories = ["A1\nSửa", "A2\nBăm lại", "A3\nXóa", "A4\nTráo", "A5\nRBAC", "A6\nChữ ký"]
    cd_tamper.add_series("Baseline (%)", [float(v) * 100 for v in tamper_df["baseline_tdr"]])
    cd_tamper.add_series("Merkle-CoC (%)", [float(v) * 100 for v in tamper_df["merkle_tdr"]])

    ch2 = s9.shapes.add_chart(
        XL_CHART_TYPE.COLUMN_CLUSTERED, Inches(6.85), Inches(1.38), Inches(5.92), Inches(5.35), cd_tamper
    ).chart
    ch2.has_title = True
    ch2.chart_title.text_frame.text = "Tỷ lệ phát hiện giả mạo (TDR %) — Trung bình 3 seeds"
    ch2.chart_title.text_frame.paragraphs[0].font.name = FONT_NAME
    ch2.chart_title.text_frame.paragraphs[0].font.size = Pt(12)
    ch2.chart_title.text_frame.paragraphs[0].font.bold = True
    ch2.chart_title.text_frame.paragraphs[0].font.color.rgb = NAVY
    ch2.has_legend = True
    ch2.legend.position = XL_LEGEND_POSITION.BOTTOM
    ch2.legend.font.name = FONT_NAME
    ch2.legend.font.size = Pt(11)
    ch2.value_axis.maximum_scale = 115.0
    ch2.value_axis.minimum_scale = 0.0
    ch2.series[0].format.fill.solid()
    ch2.series[0].format.fill.fore_color.rgb = SLATE
    ch2.series[1].format.fill.solid()
    ch2.series[1].format.fill.fore_color.rgb = TEAL

    # =========================================================================
    # SLIDE 10: PHẦN 4. KẾT QUẢ HIỆU NĂNG MỞ RỘNG (SCALABILITY BENCHMARK)
    # =========================================================================
    s10 = prs.slides.add_slide(blank)
    add_header_footer(s10, "Phần 4. Kết quả thực nghiệm", "Đánh giá hiệu năng mở rộng theo quy mô sự kiện (Trung bình 3 seeds)", 10)

    scales = [1000, 5000, 9721]
    b_rows = []
    base_ing_means, merkle_ing_means, merkle_full_means = [], [], []
    for sc in scales:
        sub = bench_df[bench_df["scale"] == sc]
        b_ing = sub["baseline_ingest_s"].mean()
        m_ing = sub["merkle_ingest_s"].mean()
        m_ful = sub["merkle_full_verify_s"].mean()
        m_sng = sub["merkle_single_verify_ms"].mean()
        p_h = int(sub["merkle_proof_hashes"].iloc[0])
        p_b = int(sub["merkle_proof_bytes"].iloc[0])
        m_db = sub["merkle_db_kb"].iloc[0]
        base_ing_means.append(round(b_ing, 3))
        merkle_ing_means.append(round(m_ing, 3))
        merkle_full_means.append(round(m_ful, 3))
        b_rows.append([
            f"{sc:,}",
            f"{b_ing:.3f} s",
            f"{m_ing:.3f} s",
            f"{m_ful:.3f} s",
            f"{m_sng:.3f} ms",
            f"{p_h} ({p_b} B)",
            f"{m_db:,.0f} KB",
        ])

    add_clean_table(
        s10, 0.55, 1.35, 12.23, 2.1,
        ["Quy mô (N)", "Base Ingest", "Merkle Ingest", "Full Audit", "Verify 1 sự kiện", "Proof (hashes/B)", "Merkle DB"],
        b_rows,
        col_widths=[1.4, 1.65, 1.75, 1.65, 1.95, 2.08, 1.75],
        font_size=12,
    )

    # Native editable Line Chart for scalability
    cd_scale = CategoryChartData()
    cd_scale.categories = ["N = 1.000", "N = 5.000", "N = 9.721"]
    cd_scale.add_series("Baseline Ingest (s)", base_ing_means)
    cd_scale.add_series("Merkle-CoC Ingest (s)", merkle_ing_means)
    cd_scale.add_series("Merkle-CoC Full Audit (s)", merkle_full_means)

    ch3 = s10.shapes.add_chart(
        XL_CHART_TYPE.LINE_MARKERS, Inches(0.55), Inches(3.65), Inches(7.2), Inches(3.2), cd_scale
    ).chart
    ch3.has_title = True
    ch3.chart_title.text_frame.text = "Thời gian ghi nhận và kiểm toán toàn bộ (giây)"
    ch3.chart_title.text_frame.paragraphs[0].font.name = FONT_NAME
    ch3.chart_title.text_frame.paragraphs[0].font.size = Pt(12)
    ch3.chart_title.text_frame.paragraphs[0].font.bold = True
    ch3.chart_title.text_frame.paragraphs[0].font.color.rgb = NAVY
    ch3.has_legend = True
    ch3.legend.position = XL_LEGEND_POSITION.BOTTOM
    ch3.legend.font.name = FONT_NAME
    ch3.legend.font.size = Pt(10.5)
    ch3.series[0].format.line.color.rgb = SLATE
    ch3.series[1].format.line.color.rgb = NAVY
    ch3.series[2].format.line.color.rgb = RED

    add_bullets(
        s10, 8.0, 3.7, 4.78, 3.15,
        [
            ("Tốc độ ghi nhận", f"Merkle-CoC xử lý ~{bench_df[bench_df['scale']==9721]['merkle_throughput_eps'].mean():,.0f} sự kiện/giây tại N = 9.721."),
            ("Xác minh cục bộ O(log N)", f"Chỉ mất {bench_df[bench_df['scale']==9721]['merkle_single_verify_ms'].mean():.3f} ms/sự kiện (< 1 ms), đáp ứng RQ2."),
            ("Bằng chứng gọn nhẹ", "Chỉ cần 14 mã băm (448 byte) để chứng minh 1 sự kiện thuộc toàn bộ 9.721 sự kiện."),
        ],
        font_size=12.5,
        heading="Nhận xét định lượng",
    )

    # =========================================================================
    # SLIDE 11: PHẦN 4. NHÁNH PHÂN LOẠI CẢNH BÁO NEAR_MISS_ALERT (ML)
    # =========================================================================
    s11 = prs.slides.add_slide(blank)
    add_header_footer(s11, "Phần 4. Kết quả thực nghiệm", "Đánh giá mô-đun cảnh báo Anti-Forensics (Giao thức chống Leakage)", 11)

    ml_agg = ml_df.groupby(["feature_mode", "model"], as_index=False)[
        ["val_locked_threshold", "test_accuracy", "test_f1", "test_auroc", "test_auprc", "test_brier"]
    ].mean()

    ml_rows = []
    for _, r in ml_agg.iterrows():
        mode_lbl = "Sạch (Bỏ 4 cờ rò rỉ)" if "Clean" in r["feature_mode"] else "Có 4 cờ proxy (Leakage)"
        ml_rows.append([
            mode_lbl,
            r["model"],
            f"{r['val_locked_threshold']:.2f}",
            f"{r['test_accuracy']:.4f}",
            f"{r['test_f1']:.4f}",
            f"{r['test_auroc']:.4f}",
            f"{r['test_auprc']:.4f}",
            f"{r['test_brier']:.4f}",
        ])

    add_clean_table(
        s11, 0.55, 1.38, 12.23, 2.75,
        ["Chế độ đặc trưng", "Mô hình", "Ngưỡng Val", "Accuracy", "F1-Score", "AUROC", "AUPRC", "Brier"],
        ml_rows,
        col_widths=[2.63, 2.0, 1.25, 1.25, 1.25, 1.25, 1.25, 1.35],
        font_size=11.5,
    )

    add_bullets(
        s11, 0.55, 4.35, 12.23, 2.5,
        [
            ("Giao thức đánh giá công bằng", "Chia tập theo trục thời gian Timestamp: 70% Train (6.804) / 15% Validation (1.458) / 15% Test (1.459); khóa ngưỡng tối ưu F1 trên Validation rồi đóng băng khi đánh giá trên Test (3 seeds)."),
            ("Giải thích khoa học trung thực", "Ngay cả khi loại bỏ 4 cờ rò rỉ trực tiếp, AUROC và F1 trên adf_fp.csv vẫn đạt 1,0000 do bộ dữ liệu mô phỏng có các cột Action (ClearLogs, TimestampChange, ObfuscateCode), User (attacker) và Process_Name (malware.exe) tách tuyến tính theo luật sinh dữ liệu."),
            ("Vai trò trong hệ thống", "Nhánh học máy chỉ đóng vai trò gợi ý cảnh báo sớm (NEAR_MISS_ALERT), tuyệt đối không thay thế kiểm chứng toàn vẹn mật mã Ed25519 + Merkle Log."),
        ],
        font_size=12.5,
        heading="Phân tích giao thức và tính trung thực của kết quả",
    )

    # =========================================================================
    # SLIDE 12: PHẦN 5. THẢO LUẬN
    # =========================================================================
    s12 = prs.slides.add_slide(blank)
    add_header_footer(s12, "Phần 5. Thảo luận", "Hiệu quả bảo mật, đánh đổi kỹ thuật và khả năng ứng dụng", 12)

    add_clean_table(
        s12, 0.55, 1.4, 12.23, 5.25,
        ["Khía cạnh đánh giá", "Phân tích từ bằng chứng thực nghiệm"],
        [
            [
                "Vấn đề đã giải quyết",
                "• Chống sửa, băm lại, xóa dòng, tráo thứ tự, vi phạm RBAC và giả mạo chữ ký trên toàn bộ 6 kịch bản A1–A6 (18/18 ca).\n"
                "• Tích hợp thành công phân loại sự cố gần rủi ro (NEAR_MISS_ALERT) từ Ebert et al. (2025) vào quy trình CoC tự động.",
            ],
            [
                "Đánh đổi hiệu năng & lưu trữ",
                "• Thời gian ghi nhận tại N = 9.721 tăng từ 0,110 s (Baseline) lên 0,685 s (Merkle-CoC) do chi phí ký Ed25519 và cập nhật cây.\n"
                "• Dung lượng tệp SQLite tăng từ 3.008 KB lên 9.768 KB (~3,25 lần) do lưu canonical_json, chữ ký và mã băm Merkle.\n"
                "• Mức đánh đổi này hoàn toàn chấp nhận được so với lợi ích tăng tỷ lệ phát hiện từ 16,7% lên 100%.",
            ],
            [
                "Khả năng ứng dụng thực tế",
                "• Phù hợp làm mô-đun nhật ký chứng cứ gọn nhẹ cho phòng lab điều tra số, đội ứng cứu sự cố (CSIRT/SOC) mà không cần hạ tầng blockchain nặng nề.\n"
                "• Bằng chứng xác minh 448 byte thuận tiện trao đổi kiểm toán liên tổ chức.",
            ],
        ],
        col_widths=[2.9, 9.33],
        font_size=12.5,
    )

    # =========================================================================
    # SLIDE 13: PHẦN 6. GIỚI HẠN CỦA NGHIÊN CỨU
    # =========================================================================
    s13 = prs.slides.add_slide(blank)
    add_header_footer(s13, "Phần 6. Giới hạn của nghiên cứu", "Giới hạn phạm vi, cơ chế chưa triển khai và phạm vi tuyên bố bảo mật", 13)

    add_clean_table(
        s13, 0.55, 1.4, 12.23, 5.25,
        ["Nhóm giới hạn", "Chi tiết hạn chế hiện tại", "Cần lưu ý / Cải thiện"],
        [
            [
                "Lưu trữ cục bộ đơn điểm",
                "Cơ sở dữ liệu SQLite lưu trên một máy cục bộ; nếu mất bản sao Checkpoint ngoài DB thì không đối chiếu được việc cắt cụt (truncation) toàn bộ log.",
                "Neo định kỳ Merkle Root 32 byte lên dịch vụ đóng dấu thời gian RFC 3161 TSA hoặc sổ cái phân tán.",
            ],
            [
                "Quản trị khóa mật mã",
                "Khóa Ed25519 được tạo từ seed cố định để bảo đảm tính tái lập thực nghiệm; chưa tích hợp HSM, PKI hay cơ chế thu hồi khóa (revocation).",
                "Tích hợp PKI/HSM và vòng đời xoay vòng khóa khi triển khai môi trường vận hành thực tế.",
            ],
            [
                "Phạm vi tuyên bố bảo mật",
                "Bằng chứng thực nghiệm chỉ bao phủ 6 kịch bản A1–A6 trong ranh giới tin cậy đã nêu; chưa kiểm thử tấn công kênh kề, đánh cắp khóa bí mật hoặc từ chối dịch vụ.",
                "Không tuyên bố chống được mọi loại tấn công; cần mở rộng kiểm thử xâm nhập ở giai đoạn sau.",
            ],
            [
                "Đặc tính dữ liệu adf_fp.csv",
                "Tập nhật ký mô phỏng có cấu trúc tách tuyến tính mạnh (lệch lớp 70/30), chưa phản ánh đầy đủ nhiễu của log hệ điều hành thực tế.",
                "Đánh giá bổ sung trên bộ dữ liệu log thực tế (Windows Event Log / Sysmon) trong nghiên cứu tiếp theo.",
            ],
        ],
        col_widths=[2.5, 5.2, 4.53],
        font_size=12,
    )

    # =========================================================================
    # SLIDE 14: PHẦN 7. KẾT LUẬN & HƯỚNG PHÁT TRIỂN
    # =========================================================================
    s14 = prs.slides.add_slide(blank)
    add_header_footer(s14, "Phần 7. Kết luận", "Tổng kết kết quả đạt được và hướng phát triển", 14)

    add_bullets(
        s14, 0.55, 1.4, 5.85, 5.3,
        [
            ("Hoàn thiện nguyên mẫu tái lập", "Xây dựng thành công Merkle-CoC (Python, SQLite, Ed25519, RBAC, RFC 6962 Merkle Log) nối liền lý thuyết báo cáo sự cố an toàn (Ebert et al., 2025) với bảo chứng mật mã."),
            ("Chứng minh hiệu quả bảo mật", "Đạt 8/8 unit/tamper tests PASS; phát hiện 100% (18/18) trên 6 kịch bản tấn công A1–A6 (so với 16,7% của Baseline) với FPR = 0%."),
            ("Hiệu năng khả thi", "Xác minh 1 sự kiện bất kỳ trong 9.721 bản ghi chỉ mất ~0,24 ms với Merkle Proof 448 byte."),
            ("Trung thực khoa học", "Khóa checksum dữ liệu, chạy 3 seeds, chỉ rõ rò rỉ nhãn và giới hạn của tập adf_fp.csv."),
        ],
        font_size=13,
        heading="Kết quả đạt được",
    )

    add_bullets(
        s14, 6.75, 1.4, 6.0, 5.3,
        [
            ("Neo gốc thời gian độc lập", "Kết nối tự động Merkle Root Checkpoint tới dịch vụ đóng dấu thời gian chuẩn RFC 3161 (TSA) hoặc sổ cái phân tán liên tổ chức."),
            ("Hạ tầng khóa công khai (PKI/HSM)", "Quản lý chứng thư số, thu hồi khóa (CRL/OCSP) và lưu trữ khóa bí mật an toàn trên phần cứng."),
            ("Bằng chứng nhất quán (Consistency Proof)", "Bổ sung xác minh tính chỉ-thêm giữa hai checkpoint liên tiếp mà không cần tải lại toàn bộ nhật ký."),
            ("Mở rộng dữ liệu thực tế", "Thử nghiệm tích hợp luồng nhật ký thực tế từ hệ thống SIEM/Sysmon và giao diện kiểm toán trực quan."),
        ],
        font_size=13,
        heading="Hướng phát triển (Chưa triển khai trong phạm vi đồ án)",
    )

    # =========================================================================
    # SLIDE 15: TÀI LIỆU THAM KHẢO (100% DOI KIỂM CHỨNG)
    # =========================================================================
    s15 = prs.slides.add_slide(blank)
    add_header_footer(s15, "Tài liệu tham khảo", "Danh mục tài liệu khoa học có mã DOI kiểm chứng", 15)

    add_clean_table(
        s15, 0.55, 1.45, 12.23, 4.45,
        ["TT", "Trích dẫn khoa học (Xuất bản chính thức, không dùng arXiv/preprint)", "Mã DOI"],
        [
            [
                "[1]",
                "Ebert, N., Schaltegger, T., Ambuehl, B., Geppert, T., Trammell, A., Knieps, M., & Zimmermann, V. (2025). Learning from safety science: designing incident reporting systems in cybersecurity. Journal of Cybersecurity, 11(1), tyaf019.",
                "10.1093/cybsec/tyaf019",
            ],
            [
                "[2]",
                "Lone, A. H., & Mir, R. N. (2019). Forensic-chain: Blockchain based digital forensics chain of custody with PoC in Hyperledger Composer. Digital Investigation, 28, 44–55.",
                "10.1016/j.diin.2019.01.002",
            ],
            [
                "[3]",
                "Management of the Chain of Custody of Digital Evidence Using Blockchain and Self-Sovereign Identities: A Systematic Literature Review. (2025). IEEE Access.",
                "10.1109/ACCESS.2025.3560191",
            ],
            [
                "[4]",
                "Active block hashing for efficient integrity verification of modern storage media and their forensic duplicates. (2026). Forensic Science International: Digital Investigation.",
                "10.1016/j.fsidi.2026.302193",
            ],
        ],
        col_widths=[0.7, 8.73, 2.8],
        font_size=12,
    )

    tb_ref_note = s15.shapes.add_textbox(Inches(0.55), Inches(6.10), Inches(12.23), Inches(0.6))
    tb_ref_note.text_frame.word_wrap = True
    prn = tb_ref_note.text_frame.paragraphs[0]
    prn.text = "Ghi chú tái lập: Toàn bộ mã nguồn, bộ kiểm thử (tests/test_merkle_coc.py), dữ liệu kiểm chứng (data/manifest.json) và kết quả thô 3 seeds (results/) được lưu trữ đầy đủ trong gói đồ án."
    prn.font.name = FONT_NAME
    prn.font.size = Pt(11.5)
    prn.font.italic = True
    prn.font.color.rgb = SLATE

    # =========================================================================
    # SLIDE 16: SLIDE CUỐI — LỜI CẢM ƠN
    # =========================================================================
    s16 = prs.slides.add_slide(blank)
    set_slide_bg_white(s16)

    bar_top = s16.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), Inches(13.333), Inches(0.18))
    bar_top.fill.solid()
    bar_top.fill.fore_color.rgb = RED
    bar_top.line.fill.background()

    tb_thx = s16.shapes.add_textbox(Inches(1.0), Inches(2.3), Inches(11.33), Inches(2.6))
    tf_x = tb_thx.text_frame
    tf_x.word_wrap = True
    px1 = tf_x.paragraphs[0]
    px1.text = "XIN CHÂN THÀNH CẢM ƠN!"
    px1.alignment = PP_ALIGN.CENTER
    px1.font.name = FONT_NAME
    px1.font.size = Pt(36)
    px1.font.bold = True
    px1.font.color.rgb = RED

    px2 = tf_x.add_paragraph()
    px2.text = "\nCảm ơn Giảng viên đã lắng nghe phần trình bày.\nRất mong nhận được câu hỏi và góp ý để hoàn thiện đồ án."
    px2.alignment = PP_ALIGN.CENTER
    px2.font.name = FONT_NAME
    px2.font.size = Pt(18)
    px2.font.color.rgb = NAVY

    bar_bot = s16.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0), Inches(7.32), Inches(13.333), Inches(0.18))
    bar_bot.fill.solid()
    bar_bot.fill.fore_color.rgb = NAVY
    bar_bot.line.fill.background()

    prs.save(str(OUT_PPTX))
    print(f"Saved academic PowerPoint ({len(prs.slides)} slides): {OUT_PPTX}")

    # Programmatic layout & readability audit
    print("\n--- SLIDE AUDIT ---")
    for idx, slide in enumerate(prs.slides, start=1):
        n_shapes = len(slide.shapes)
        n_tables = sum(1 for sh in slide.shapes if sh.has_table)
        n_charts = sum(1 for sh in slide.shapes if sh.has_chart)
        words = 0
        min_pt = 999.0
        out_of_bounds = 0
        for sh in slide.shapes:
            if sh.left < 0 or sh.top < 0 or (sh.left + sh.width) > prs.slide_width + Inches(0.05) or (sh.top + sh.height) > prs.slide_height + Inches(0.05):
                out_of_bounds += 1
            if sh.has_text_frame:
                words += len(sh.text_frame.text.split())
                for p in sh.text_frame.paragraphs:
                    if p.font.size and p.font.size.pt < min_pt:
                        min_pt = p.font.size.pt
                    for r in p.runs:
                        if r.font.size and r.font.size.pt < min_pt:
                            min_pt = r.font.size.pt
            if sh.has_table:
                for row in sh.table.rows:
                    for cell in row.cells:
                        words += len(cell.text.split())
                        for p in cell.text_frame.paragraphs:
                            if p.font.size and p.font.size.pt < min_pt:
                                min_pt = p.font.size.pt
        print(
            f"Slide {idx:02d} | shapes={n_shapes:2d} | tables={n_tables} | charts={n_charts} | "
            f"words={words:3d} | min_font={min_pt:4.1f}pt | oob={out_of_bounds}"
        )


if __name__ == "__main__":
    build_deck()
