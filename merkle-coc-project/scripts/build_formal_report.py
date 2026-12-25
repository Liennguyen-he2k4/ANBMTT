from __future__ import annotations

import json
from pathlib import Path
from typing import List

import pandas as pd
from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Cm, Inches, Pt, RGBColor

ROOT = Path(r"C:\Users\acer\.gemini\antigravity\scratch\merkle-coc-project")
RESULTS_DIR = ROOT / "results"
FIG_DIR = ROOT / "figures"
OUT_DOCX = Path(r"C:\Kim Lien\Bao_cao_An_toan_va_bao_mat_he_thong_thong_tin.docx")


def set_cell_shading(cell, fill_hex: str) -> None:
    shading = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{fill_hex}"/>')
    cell._tc.get_or_add_tcPr().append(shading)


def add_page_number_field(run) -> None:
    fldChar1 = parse_xml(r'<w:fldChar %s w:fldCharType="begin"/>' % nsdecls("w"))
    instrText = parse_xml(r'<w:instrText %s xml:space="preserve"> PAGE </w:instrText>' % nsdecls("w"))
    fldChar2 = parse_xml(r'<w:fldChar %s w:fldCharType="separate"/>' % nsdecls("w"))
    fldChar3 = parse_xml(r'<w:fldChar %s w:fldCharType="end"/>' % nsdecls("w"))
    run._r.append(fldChar1)
    run._r.append(instrText)
    run._r.append(fldChar2)
    run._r.append(fldChar3)


def add_toc_field(doc: Document) -> None:
    p = doc.add_paragraph()
    run = p.add_run()
    fldChar1 = parse_xml(r'<w:fldChar %s w:fldCharType="begin"/>' % nsdecls("w"))
    instrText = parse_xml(r'<w:instrText %s xml:space="preserve"> TOC \o "1-3" \h \z \u </w:instrText>' % nsdecls("w"))
    fldChar2 = parse_xml(r'<w:fldChar %s w:fldCharType="separate"/>' % nsdecls("w"))
    fldChar3 = parse_xml(r'<w:fldChar %s w:fldCharType="end"/>' % nsdecls("w"))
    run._r.append(fldChar1)
    run._r.append(instrText)
    run._r.append(fldChar2)
    run._r.append(fldChar3)

    p_hint = doc.add_paragraph()
    r_hint = p_hint.add_run("(Nhấp chuột phải vào vùng Mục lục và chọn Update Field -> Update entire table trong Microsoft Word để cập nhật số trang tự động.)")
    r_hint.italic = True
    r_hint.font.size = Pt(11)
    r_hint.font.color.rgb = RGBColor(0x55, 0x55, 0x55)


def add_body(doc: Document, text: str, bold_prefix: str | None = None, space_after: int = 6) -> None:
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    p.paragraph_format.line_spacing = 1.3
    p.paragraph_format.space_after = Pt(space_after)
    if bold_prefix:
        rb = p.add_run(bold_prefix)
        rb.bold = True
    p.add_run(text)


def add_bullet(doc: Document, text: str, bold_prefix: str | None = None) -> None:
    p = doc.add_paragraph(style="List Bullet")
    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    p.paragraph_format.line_spacing = 1.3
    p.paragraph_format.space_after = Pt(4)
    if bold_prefix:
        rb = p.add_run(bold_prefix)
        rb.bold = True
    p.add_run(text)


def add_table_caption(doc: Document, title: str) -> None:
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(6)
    p.paragraph_format.space_after = Pt(4)
    r = p.add_run(title)
    r.bold = True
    r.font.size = Pt(12)


def add_clean_table(doc: Document, headers: List[str], rows: List[List[str]], col_widths_cm: List[float] | None = None) -> None:
    table = doc.add_table(rows=1 + len(rows), cols=len(headers))
    table.style = "Table Grid"
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = False

    for c_idx, h in enumerate(headers):
        cell = table.rows[0].cells[c_idx]
        set_cell_shading(cell, "E8EEF7")
        if col_widths_cm:
            cell.width = Cm(col_widths_cm[c_idx])
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.line_spacing = 1.15
        p.paragraph_format.space_after = Pt(2)
        r = p.add_run(h)
        r.bold = True
        r.font.name = "Times New Roman"
        r.font.size = Pt(11.5)

    for r_idx, row in enumerate(rows, start=1):
        for c_idx, val in enumerate(row):
            cell = table.rows[r_idx].cells[c_idx]
            if col_widths_cm:
                cell.width = Cm(col_widths_cm[c_idx])
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT if c_idx == 0 else WD_ALIGN_PARAGRAPH.CENTER
            p.paragraph_format.line_spacing = 1.15
            p.paragraph_format.space_after = Pt(2)
            r = p.add_run(str(val))
            r.font.name = "Times New Roman"
            r.font.size = Pt(11)

    p_sp = doc.add_paragraph()
    p_sp.paragraph_format.space_after = Pt(4)


def add_figure(doc: Document, img_path: Path, caption: str, source: str, width_in: float = 6.0) -> None:
    if not img_path.exists():
        add_body(doc, f"[Thiếu file ảnh: {img_path}]")
        return
    p_img = doc.add_paragraph()
    p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_img.paragraph_format.space_before = Pt(6)
    p_img.paragraph_format.space_after = Pt(3)
    p_img.add_run().add_picture(str(img_path), width=Inches(width_in))

    p_cap = doc.add_paragraph()
    p_cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_cap.paragraph_format.space_after = Pt(8)
    rc = p_cap.add_run(f"{caption}\n")
    rc.bold = True
    rc.font.size = Pt(11.5)
    rs = p_cap.add_run(f"Nguồn: {source}")
    rs.italic = True
    rs.font.size = Pt(11)


def main() -> None:
    eda = json.loads((RESULTS_DIR / "eda_summary.json").read_text(encoding="utf-8"))
    exp = json.loads((RESULTS_DIR / "experiment_results.json").read_text(encoding="utf-8"))

    doc = Document()

    # Page setup: A4, standard Vietnamese academic margins
    for section in doc.sections:
        section.page_width = Cm(21.0)
        section.page_height = Cm(29.7)
        section.top_margin = Cm(2.5)
        section.bottom_margin = Cm(2.5)
        section.left_margin = Cm(3.0)
        section.right_margin = Cm(2.0)
        section.different_first_page_header_footer = True

        # Clean header & footer on content pages
        hdr = section.header.paragraphs[0]
        hdr.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        rh = hdr.add_run("Báo cáo đồ án An toàn và Bảo mật Hệ thống Thông tin")
        rh.font.name = "Times New Roman"
        rh.font.size = Pt(10)
        rh.italic = True
        rh.font.color.rgb = RGBColor(0x55, 0x55, 0x55)

        ftr = section.footer.paragraphs[0]
        ftr.alignment = WD_ALIGN_PARAGRAPH.CENTER
        rf1 = ftr.add_run("Trang ")
        rf1.font.name = "Times New Roman"
        rf1.font.size = Pt(10.5)
        rf_pg = ftr.add_run()
        rf_pg.font.name = "Times New Roman"
        rf_pg.font.size = Pt(10.5)
        add_page_number_field(rf_pg)

    # Normal style: Times New Roman 13pt
    normal = doc.styles["Normal"]
    normal.font.name = "Times New Roman"
    normal.font.size = Pt(13)
    normal.font.color.rgb = RGBColor(0x00, 0x00, 0x00)

    for level, size in [(1, 16), (2, 14), (3, 13)]:
        st = doc.styles[f"Heading {level}"]
        st.font.name = "Times New Roman"
        st.font.size = Pt(size)
        st.font.bold = True
        st.font.color.rgb = RGBColor(0x00, 0x20, 0x60) if level == 1 else RGBColor(0x00, 0x00, 0x00)
        st.paragraph_format.space_before = Pt(12 if level == 1 else 8)
        st.paragraph_format.space_after = Pt(6 if level == 1 else 4)

    # =========================================================================
    # TRANG BÌA
    # =========================================================================
    p_u = doc.add_paragraph()
    p_u.alignment = WD_ALIGN_PARAGRAPH.CENTER
    ru = p_u.add_run(
        "TRƯỜNG ĐẠI HỌC CÔNG NGHỆ TP. HỒ CHÍ MINH (HUTECH)\n"
        "KHOA CÔNG NGHỆ THÔNG TIN\n"
        "--------------------------------------------------"
    )
    ru.bold = True
    ru.font.size = Pt(14)

    doc.add_paragraph("\n\n")
    p_k = doc.add_paragraph()
    p_k.alignment = WD_ALIGN_PARAGRAPH.CENTER
    rk = p_k.add_run("BÁO CÁO ĐỒ ÁN MÔN HỌC\nAN TOÀN VÀ BẢO MẬT HỆ THỐNG THÔNG TIN")
    rk.bold = True
    rk.font.size = Pt(16)

    doc.add_paragraph("\n")
    p_dt = doc.add_paragraph()
    p_dt.alignment = WD_ALIGN_PARAGRAPH.CENTER
    rdt = p_dt.add_run("TỰ ĐỘNG HÓA CHAIN OF CUSTODY VÀ KIỂM TRA TOÀN VẸN\nBẰNG MERKLE LOG")
    rdt.bold = True
    rdt.font.size = Pt(18)
    rdt.font.color.rgb = RGBColor(0x00, 0x20, 0x60)

    doc.add_paragraph("\n\n\n")
    p_info = doc.add_paragraph()
    p_info.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p_info.paragraph_format.left_indent = Cm(2.5)
    p_info.paragraph_format.line_spacing = 1.5
    r_in = p_info.add_run(
        "Giảng viên hướng dẫn: ThS. Phạm Trọng Huynh\n"
        "Sinh viên thực hiện: Nguyễn Thị Kim Liên\n"
        "Mã số sinh viên: 1150080024\n"
        "Lớp: 11_CNPM1"
    )
    r_in.font.size = Pt(13.5)

    doc.add_paragraph("\n\n\n")
    p_yr = doc.add_paragraph()
    p_yr.alignment = WD_ALIGN_PARAGRAPH.CENTER
    ryr = p_yr.add_run("TP. Hồ Chí Minh, tháng 12 năm 2026")
    ryr.font.size = Pt(13)

    doc.add_page_break()

    # =========================================================================
    # MỤC LỤC & DANH MỤC
    # =========================================================================
    doc.add_heading("MỤC LỤC", level=1)
    add_toc_field(doc)

    doc.add_heading("DANH MỤC HÌNH VẼ VÀ BẢNG BIỂU", level=2)
    add_bullet(doc, "Hình 3.1. Phân bố lớp nhãn, phân bố hành động sự kiện và kiểm toán rò rỉ dữ liệu trên tập adf_fp.csv.")
    add_bullet(doc, "Hình 4.1. So sánh thời gian ghi nhận, kiểm toán toàn bộ và xác minh đơn lẻ theo quy mô sự kiện.")
    add_bullet(doc, "Hình 4.2. So sánh tỷ lệ phát hiện giả mạo giữa Baseline và Merkle-CoC trên 6 kịch bản tấn công.")
    add_bullet(doc, "Bảng 2.1. Tổng hợp quy trình sàng lọc tài liệu của bài báo gốc (Ebert et al., 2025).")
    add_bullet(doc, "Bảng 3.1. Thiết kế các bảng dữ liệu trong cơ sở dữ liệu SQLite.")
    add_bullet(doc, "Bảng 3.2. Ma trận phân quyền RBAC trên 4 vai trò và 5 loại sự kiện.")
    add_bullet(doc, "Bảng 4.1. Danh sách 8 ca kiểm thử tự động trong tests/test_merkle_coc.py.")
    add_bullet(doc, "Bảng 4.2. Kết quả benchmark thời gian xây dựng, kiểm toán và dung lượng lưu trữ (3 seeds).")
    add_bullet(doc, "Bảng 4.3. Kết quả kiểm thử phát hiện hành vi sửa đổi trái phép giữa Baseline và Merkle-CoC.")

    # =========================================================================
    # CHƯƠNG 1. GIỚI THIỆU ĐỀ TÀI
    # =========================================================================
    doc.add_page_break()
    doc.add_heading("CHƯƠNG 1. GIỚI THIỆU ĐỀ TÀI", level=1)

    doc.add_heading("1.1. Lý do chọn đề tài", level=2)
    add_body(
        doc,
        "Trong điều tra số (Digital Forensics), giá trị pháp lý của một chứng cứ không chỉ nằm ở nội dung dữ liệu thu thập được "
        "mà còn phụ thuộc vào khả năng chứng minh chứng cứ đó không bị thay đổi trong suốt vòng đời xử lý [2]. Chuỗi lưu giữ chứng cứ "
        "(Chain of Custody — CoC) là cơ chế ghi nhận lịch sử từ lúc tiếp nhận chứng cứ tại hiện trường, lưu trữ, bàn giao giữa các "
        "đơn vị cho đến khi phân tích và trích xuất báo cáo. Khi quá trình này được ghi chép thủ công hoặc lưu trữ trong các tệp nhật ký "
        "thông thường, tính toàn vẹn và khả năng truy xuất nguồn gốc rất dễ bị tổn thương."
    )
    add_body(
        doc,
        "Thực tế vận hành hệ thống thông tin cho thấy nhiều rủi ro trực tiếp có thể làm mất giá trị của nhật ký bàn giao chứng cứ:"
    )
    add_bullet(doc, "Dữ liệu chứng cứ hoặc bản ghi sự kiện bị chỉnh sửa âm thầm sau khi thu thập.")
    add_bullet(doc, "Nhật ký bàn giao bị thay đổi dấu thời gian (timestomping) hoặc chỉnh sửa mô tả thao tác nhằm che giấu sai phạm.")
    add_bullet(doc, "Các bản ghi ở giữa hoặc cuối nhật ký bị xóa bỏ hoặc tráo đổi thứ tự để làm sai lệch dòng thời gian điều tra.")
    add_bullet(doc, "Người thực hiện thao tác tiếp nhận hay phân tích không được xác thực danh tính và kiểm soát quyền hạn chặt chẽ.")
    add_bullet(doc, "Thiếu bằng chứng toán học độc lập để bên kiểm toán kiểm chứng lại lịch sử xử lý chứng cứ một cách nhanh chóng.")
    add_body(
        doc,
        "Những rủi ro này đặt ra nhu cầu xây dựng một cơ chế ghi nhận tự động và kiểm tra toàn vẹn có khả năng phát hiện ngay lập tức "
        "mọi hành vi chỉnh sửa, xóa bỏ hoặc giả mạo quyền hạn trên nhật ký chuỗi bàn giao."
    )

    doc.add_heading("1.2. Mục tiêu nghiên cứu", level=2)
    add_body(doc, "Đồ án tập trung giải quyết năm mục tiêu cụ thể sau:")
    add_bullet(doc, "Tìm hiểu các phương pháp bảo đảm tính toàn vẹn và chống chối bỏ cho nhật ký sự kiện an toàn thông tin.")
    add_bullet(doc, "Nghiên cứu nguyên lý liên kết chuỗi băm (Hash Chain / prev_root), chữ ký số Ed25519, cây Merkle (Merkle Tree) và kiểm soát truy cập theo vai trò (RBAC).")
    add_bullet(doc, "Xây dựng nguyên mẫu (prototype) quản lý chuỗi bàn giao chứng cứ số bằng Python và SQLite dựa trên định hướng phân loại sự cố từ bài báo nền [1].")
    add_bullet(doc, "Thiết kế hệ thống đối chứng Baseline (lưu trữ SQLite với mã băm SHA-256 độc lập từng dòng) để so sánh trực tiếp với phương pháp cải tiến Merkle-CoC.")
    add_bullet(doc, "Đánh giá định lượng khả năng phát hiện 6 kịch bản sửa đổi trái phép, chi phí thời gian ghi/xác minh và dung lượng lưu trữ qua thực nghiệm đa seed.")

    doc.add_heading("1.3. Đối tượng và phạm vi nghiên cứu", level=2)
    add_bullet(doc, "Nhật ký ghi nhận quá trình tiếp nhận, bàn giao, phân tích, lưu trữ và cảnh báo sự cố trên chứng cứ số.", "Đối tượng nghiên cứu: ")
    add_bullet(
        doc,
        "Xây dựng nguyên mẫu phần mềm cục bộ bằng Python 3.11.9 và cơ sở dữ liệu SQLite; tích hợp RBAC 4 vai trò, chữ ký số Ed25519, "
        "liên kết prev_root, cây Merkle chuẩn RFC 6962 và điểm neo kiểm toán (Signed Checkpoint). Quá trình kiểm thử và đo hiệu năng "
        "được thực hiện trên bộ dữ liệu tổng hợp adf_fp.csv gồm 9.721 bản ghi ở 3 mức quy mô (1.000, 5.000 và 9.721 sự kiện).",
        "Phạm vi nghiên cứu: ",
    )
    add_bullet(
        doc,
        "Đề tài chưa triển khai trên hệ thống điều tra số phân tán quy mô lớn trong thực tế doanh nghiệp, chưa tích hợp hạ tầng khóa "
        "công khai (PKI/HSM) hay dịch vụ đóng dấu thời gian ngoài mạng (RFC 3161 TSA), và chưa kiểm thử các tấn công tầng phần cứng hoặc kênh kề.",
        "Ngoài phạm vi nghiên cứu: ",
    )

    doc.add_heading("1.4. Phương pháp nghiên cứu", level=2)
    add_body(
        doc,
        "Quá trình thực hiện đồ án kết hợp bốn bước: (1) Đọc và phân tích bài báo nghiên cứu gốc [1] cùng các tiêu chuẩn mật mã [3, 4, 5, 6] "
        "để rút ra khoảng trống kỹ thuật; (2) Thiết kế kiến trúc dữ liệu và cài đặt nguyên mẫu Baseline và Merkle-CoC; "
        "(3) Viết bộ kiểm thử tự động kiểm tra chức năng, phân quyền RBAC và tấn công sửa đổi cơ sở dữ liệu; và "
        "(4) Chạy thực nghiệm có kiểm soát với 3 hạt giống cố định (seeds = 42, 1337, 2025) để thu thập số liệu so sánh khách quan."
    )

    doc.add_heading("1.5. Cấu trúc báo cáo", level=2)
    add_body(doc, "Báo cáo được tổ chức thành 5 chương: Chương 1 trình bày lý do, mục tiêu và phạm vi đề tài; Chương 2 phân tích bài báo nghiên cứu gốc, khoảng trống nghiên cứu và cơ sở lý thuyết; Chương 3 mô tả phân tích, thiết kế cơ sở dữ liệu và cơ chế bảo mật của nguyên mẫu; Chương 4 trình bày kết quả triển khai, kiểm thử và đánh giá thực nghiệm; Chương 5 tổng kết kết quả, hạn chế và hướng phát triển.")

    # =========================================================================
    # CHƯƠNG 2. GIỚI THIỆU BÀI BÁO NGHIÊN CỨU GỐC VÀ CƠ SỞ LÝ THUYẾT
    # =========================================================================
    doc.add_page_break()
    doc.add_heading("CHƯƠNG 2. GIỚI THIỆU BÀI BÁO NGHIÊN CỨU GỐC VÀ CƠ SỞ LÝ THUYẾT", level=1)

    doc.add_heading("2.1. Giới thiệu bài báo nghiên cứu gốc", level=2)
    add_body(
        doc,
        "Bài báo nền được lựa chọn để nghiên cứu và tái lập có chọn lọc là công trình \"Learning from safety science: designing incident "
        "reporting systems in cybersecurity\" của nhóm tác giả Nico Ebert, Thierry Schaltegger, Benjamin Ambuehl, Tim Geppert, Ariane Trammell, "
        "Melanie Knieps và Verena Zimmermann [1]. Bài báo được đăng trên tạp chí Journal of Cybersecurity (Oxford Academic), tập 11, số 1, "
        "xuất bản chính thức ngày 20/08/2025 với mã DOI: 10.1093/cybsec/tyaf019."
    )
    add_body(
        doc,
        "Bối cảnh của bài báo xuất phát từ thực tế rằng các hệ thống giám sát kỹ thuật tự động trong an ninh mạng vẫn có thể bỏ sót "
        "những rủi ro không để lại dấu vết số rõ ràng, chẳng hạn như lừa đảo xã hội, thao tác lách quy trình hoặc lỗi cấu hình do con người. "
        "Do đó, việc nhân viên tự giác báo cáo sự cố là nguồn thông tin rất quan trọng. Tuy nhiên, các hệ thống báo cáo sự cố an ninh mạng "
        "(Incident Reporting Systems — IRS) trong tổ chức thường gặp tình trạng báo cáo thiếu (underreporting) do quy trình phức tạp, "
        "thiếu phản hồi hoặc tâm lý e ngại bị quy trách nhiệm."
    )
    add_body(
        doc,
        "Mục tiêu của bài báo là đúc kết các bài học từ khoa học an toàn (safety science) — vốn đã rất thành công trong ngành hàng không "
        "và y tế thông qua các hệ thống báo cáo tự nguyện, không trừng phạt — để trả lời câu hỏi về cách thiết kế hệ thống báo cáo sự cố "
        "hiệu quả trong lĩnh vực an ninh mạng. Đóng góp chính của công trình là hệ thống hóa phân loại sự kiện cần báo cáo (bao gồm cả "
        "sự cố suýt xảy ra — near-miss và lỗ hổng tiềm ẩn) cùng bộ nguyên tắc thiết kế hướng tới học hỏi tổ chức thay vì chỉ xử lý tuân thủ."
    )

    doc.add_heading("2.2. Phương pháp nghiên cứu của bài báo", level=2)
    add_body(
        doc,
        "Nhóm tác giả thực hiện tổng quan tài liệu có hệ thống theo hướng tập trung vào khái niệm (concept-centric review) trên bốn cơ sở "
        "dữ liệu học thuật lớn gồm Web of Science (WoS), Scopus, IEEE Xplore và ACM Digital Library. Sau khi xây dựng chuỗi từ khóa tìm kiếm "
        "liên quan đến hệ thống báo cáo sự cố và khoa học an toàn, nhóm áp dụng các tiêu chí đưa vào và loại trừ rõ ràng để lọc tài liệu phù hợp. "
        "Toàn văn các tài liệu được đưa vào phân tích chủ đề (thematic analysis) với sự hỗ trợ của phần mềm phân tích định tính MAXQDA nhằm "
        "mã hóa các khái niệm thiết kế cốt lõi."
    )
    add_table_caption(doc, "Bảng 2.1. Tổng hợp quy trình sàng lọc tài liệu của bài báo gốc (theo Figure 3 [1])")
    add_clean_table(
        doc,
        ["Giai đoạn sàng lọc", "Chi tiết thực hiện", "Số lượng bản ghi"],
        [
            ["Thu thập từ 4 CSDL", "WoS (289), Scopus (1.367), IEEE Xplore (370), ACM DL (27)", "2.053"],
            ["Loại bỏ trùng lặp", "Lọc các bản ghi trùng nhau giữa các cơ sở dữ liệu", "142"],
            ["Sàng lọc tiêu đề/tóm tắt", "Số lượng tài liệu còn lại đưa vào sàng lọc sơ bộ", "1.911"],
            ["Đánh giá toàn văn", "Số tài liệu được đọc đánh giá chi tiết toàn văn", "49"],
            ["Loại ở bước toàn văn", "Không đáp ứng đủ tiêu chí nghiên cứu đề ra", "24"],
            ["Bổ sung Snowballing", "Tìm thêm qua danh mục trích dẫn liên quan", "+12"],
            ["Tổng hợp cuối cùng", "Tổng số tài liệu đưa vào phân tích chủ đề", "37"],
        ],
        col_widths_cm=[4.5, 8.5, 3.0],
    )

    doc.add_heading("2.3. Kết quả và đóng góp của bài báo", level=2)
    add_body(
        doc,
        "Từ 37 tài liệu tổng hợp, Ebert et al. [1] xác định 10 yếu tố thiết kế then chốt giúp một hệ thống báo cáo sự cố an ninh mạng "
        "vận hành hiệu quả trong thực tế: (1) Tính bảo mật thông tin báo cáo; (2) Tính dễ sử dụng trong thao tác hàng ngày; "
        "(3) Bảo vệ người báo cáo khỏi tâm lý sợ bị trừng phạt; (4) Khả năng phản hồi kịp thời cho người gửi; (5) Tính độc lập của bộ phận "
        "tiếp nhận; (6) Khả năng tích hợp với các hệ thống vận hành sẵn có; (7) Sự hỗ trợ rõ ràng từ cấp quản lý; (8) Chuẩn hóa định dạng "
        "và phân loại sự kiện; (9) Khả năng học hỏi, rút kinh nghiệm từ sự cố và sự cố suýt xảy ra; và (10) Khả năng thích ứng theo ngữ cảnh tổ chức."
    )
    add_body(
        doc,
        "Trong an ninh mạng, nhóm yếu tố này chuyển trọng tâm từ việc chỉ ghi nhận thụ động khi thiệt hại đã xảy ra sang phát hiện sớm "
        "các dấu hiệu bất thường và duy trì trách nhiệm giải trình minh bạch giữa các bộ phận phối hợp."
    )

    doc.add_heading("2.4. Khoảng trống nghiên cứu", level=2)
    add_body(
        doc,
        "Khi đối chiếu giữa kết quả bài báo gốc và yêu cầu triển khai kỹ thuật, cần tách bạch rõ hai nhóm khoảng trống:",
    )
    add_bullet(
        doc,
        "Các nguyên tắc đúc kết từ khoa học an toàn mới dừng ở mức khung thiết kế khái niệm, chưa thể thay thế bằng chứng thực nghiệm trực tiếp "
        "về hiệu quả vận hành trong môi trường an ninh mạng thực tế; đồng thời cần thêm các nghiên cứu cài đặt và đánh giá định lượng cụ thể [1].",
        "Khoảng trống được rút ra từ bài báo: ",
    )
    add_bullet(
        doc,
        "Bài báo gốc nghiên cứu về thiết kế hệ thống báo cáo sự cố (Incident Reporting Systems) ở góc độ tổ chức và quy trình con người, "
        "chứ không trực tiếp xây dựng hệ thống mật mã sử dụng Merkle Tree hay chữ ký số Ed25519. Khi kế thừa tư duy chuẩn hóa phân loại sự kiện "
        "(đặc biệt là cảnh báo sự cố suýt xảy ra — near-miss) sang bài toán quản lý chuỗi bàn giao chứng cứ số (Chain of Custody), khoảng trống "
        "kỹ thuật nảy sinh là: làm thế nào để bảo đảm bản ghi sự kiện sau khi ghi nhận không bị sửa đổi, xóa bỏ, tráo thứ tự hoặc ghi bởi người không có thẩm quyền.",
        "Khoảng trống kỹ thuật mà đề tài lựa chọn giải quyết: ",
    )

    doc.add_heading("2.5. Giới hạn của bài báo nghiên cứu gốc", level=2)
    add_body(
        doc,
        "Chính nhóm tác giả bài báo gốc cũng chỉ ra ba hạn chế: việc chuyển giao lý thuyết từ khoa học an toàn sang an ninh mạng vẫn cần "
        "bằng chứng kiểm chứng thực tế; quá trình lựa chọn và mã hóa tài liệu mang tính chủ quan của nhóm nghiên cứu; và một số nguồn tài liệu "
        "xám (grey literature) có thể chưa được bao phủ đầy đủ. Bên cạnh đó, dưới góc độ kỹ thuật an toàn thông tin, bài báo chưa cung cấp "
        "lược đồ dữ liệu chuẩn để lập trình, chưa có cơ chế kiểm chứng toàn vẹn dữ liệu và chưa có kịch bản kiểm thử trước hành vi phá hoại nhật ký."
    )

    doc.add_heading("2.6. Cơ sở lý thuyết", level=2)
    add_bullet(doc, "Là chuỗi hồ sơ ghi nhận toàn bộ lịch sử tiếp nhận, bảo quản, bàn giao và phân tích chứng cứ số nhằm chứng minh tính nguyên vẹn và nguồn gốc hợp lệ của chứng cứ [2].", "Chain of Custody (CoC): ")
    add_bullet(doc, "SHA-256 thuộc họ hàm băm mật mã chuẩn FIPS 180-4 [3], biến đổi dữ liệu có độ dài bất kỳ thành chuỗi băm cố định 256-bit (32 byte) với tính chất kháng va chạm và kháng tiền ảnh.", "Hàm băm và SHA-256: ")
    add_bullet(doc, "Cơ chế gắn mã băm trạng thái trước (prev_root) vào nội dung của sự kiện kế tiếp trước khi ký, giúp khóa chặt thứ tự thời gian giữa các bản ghi.", "Hash Chain / Liên kết chuỗi: ")
    add_bullet(doc, "Thuật toán chữ ký số bất đối xứng trên đường cong Edwards theo chuẩn RFC 8032 [4], sử dụng khóa công khai 32 byte và chữ ký 64 byte với tốc độ ký và xác minh cao.", "Chữ ký số Ed25519: ")
    add_bullet(doc, "Cấu trúc cây băm nhị phân trong đó mỗi nút lá là giá trị băm của một sự kiện và mỗi nút cha là giá trị băm của cặp nút con, hội tụ về một giá trị duy nhất gọi là Merkle Root [5].", "Merkle Tree & Merkle Root: ")
    add_bullet(doc, "Tập hợp các mã băm nút láng giềng dọc đường đi từ nút lá lên gốc, cho phép xác minh sự tồn tại và toàn vẹn của một sự kiện bất kỳ với độ phức tạp O(log N) [5].", "Merkle Inclusion Proof: ")
    add_bullet(doc, "Mô hình quản lý quyền truy cập theo vai trò công việc [6], đảm bảo mỗi tác nhân chỉ thực hiện đúng các thao tác được cấp phép trong vòng đời chứng cứ.", "Role-Based Access Control (RBAC): ")

    # =========================================================================
    # CHƯƠNG 3. PHÂN TÍCH VÀ THIẾT KẾ HỆ THỐNG
    # =========================================================================
    doc.add_page_break()
    doc.add_heading("CHƯƠNG 3. PHÂN TÍCH VÀ THIẾT KẾ HỆ THỐNG", level=1)

    doc.add_heading("3.1. Mô tả bài toán và dữ liệu đầu vào", level=2)
    add_body(
        doc,
        "Hệ thống cần ghi nhận xuyên suốt các thao tác trên chứng cứ số: tiếp nhận ban đầu (RECEIVE), bàn giao giữa các bên (HANDOVER), "
        "phân tích (ANALYZE), lưu trữ (ARCHIVE) và cảnh báo sớm khi có dấu hiệu bất thường (NEAR_MISS_ALERT — kế thừa từ khái niệm near-miss "
        "trong bài báo [1]). Nếu chỉ lưu từng bản ghi độc lập kèm mã băm SHA-256 của chính dòng đó, kẻ tấn công chiếm được quyền ghi cơ sở "
        "dữ liệu có thể sửa nội dung rồi tự tính lại mã băm mới, xóa dòng log cuối hoặc tráo đổi thứ tự hai sự kiện mà không bị phát hiện."
    )
    m = eda["manifest"]
    cb = eda["class_balance_Uses_Anti_Forensics"]
    add_body(
        doc,
        f"Để mô phỏng luồng sự kiện thực tế, đồ án sử dụng tập dữ liệu adf_fp.csv gồm {m['num_rows']:,} dòng và {m['num_columns']} cột "
        f"(mã kiểm tra toàn vẹn SHA-256: {m['sha256_checksum']}). Kiểm tra chất lượng dữ liệu bằng prepare_data_and_eda.py cho thấy tệp "
        f"có {m['exact_duplicate_rows']} dòng trùng lặp, {m['empty_cells']} ô rỗng và {m['time_range']['unparsed_timestamps']} dấu thời gian "
        f"lỗi định dạng. Trong tập này, nhãn Uses_Anti_Forensics = 1 chiếm {cb['1']:,} dòng (70,0%) và nhãn 0 chiếm {cb['0']:,} dòng (30,0%). "
        f"Đồng thời, kiểm toán cột nhị phân cho thấy 4 cờ (Log_Cleared, Timestomped, Encoded_Payload, Encrypted_Channel) có xác suất ra nhãn "
        f"dương tính bằng 1,0 — là dấu hiệu rò rỉ nhãn nếu dùng trực tiếp cho bài toán học máy, vì vậy dữ liệu chỉ được dùng làm luồng sự kiện "
        f"đầu vào để kiểm thử bảo mật và đo hiệu năng hệ thống lưu trữ."
    )
    add_figure(
        doc,
        FIG_DIR / "fig1_eda_dataset.png",
        "Hình 3.1. Phân bố lớp nhãn, phân bố hành động sự kiện và kiểm toán rò rỉ dữ liệu trên tập adf_fp.csv.",
        "Kết quả phân tích từ scripts/prepare_data_and_eda.py và scripts/generate_figures.py.",
        width_in=6.2,
    )

    doc.add_heading("3.2. Kiến trúc hệ thống", level=2)
    add_body(
        doc,
        "Nguyên mẫu được thiết kế theo hai lớp đối chứng song song sử dụng Python và SQLite [10]:"
    )
    add_bullet(
        doc,
        "Lưu trữ sự kiện vào bảng phẳng baseline_events kèm mã băm SHA-256 tính riêng cho từng dòng. Hệ thống này không có phân quyền RBAC, "
        "không ký số và không liên kết giữa các bản ghi.",
        "Hệ thống nền Baseline (BaselineCoCStore): ",
    )
    add_bullet(
        doc,
        "Gồm năm thành phần phối hợp: (1) Chuẩn hóa lược đồ EvidenceEvent dạng JSON chuẩn tắc (9 trường, có seq_id và prev_root); "
        "(2) Bộ kiểm soát quyền RBAC kiểm tra vai trò tác nhân trước khi ghi; (3) Mô-đun Ed25519 ký số trên chuỗi byte chuẩn tắc; "
        "(4) Cây Merkle cập nhật tăng dần O(log N) theo chuẩn RFC 6962; và (5) Cơ sở dữ liệu SQLite lưu sự kiện kèm bảng checkpoints do Auditor ký neo.",
        "Hệ thống cải tiến Merkle-CoC (MerkleCoCStore): ",
    )

    doc.add_heading("3.3. Thiết kế cơ sở dữ liệu", level=2)
    add_body(
        doc,
        "Dựa trên mã nguồn thực tế trong src/merkle_coc_store.py và src/baseline_store.py, cơ sở dữ liệu SQLite được thiết kế gồm 3 bảng "
        "cho hệ thống Merkle-CoC và 1 bảng cho hệ thống Baseline:"
    )
    add_table_caption(doc, "Bảng 3.1. Thiết kế các bảng dữ liệu trong cơ sở dữ liệu SQLite theo mã nguồn")
    add_clean_table(
        doc,
        ["Tên bảng", "Các trường dữ liệu chính", "Chức năng & Quan hệ"],
        [
            [
                "actors\n(Merkle-CoC)",
                "actor_id (PK), role, public_key_hex",
                "Quản lý danh sách tác nhân tham gia, vai trò RBAC và khóa công khai Ed25519.",
            ],
            [
                "custody_events\n(Merkle-CoC)",
                "seq_id (PK), evidence_id, event_type, actor_id (FK -> actors), actor_role, timestamp, payload_hash, metadata_json, prev_root, canonical_json, leaf_hash, signature_hex, merkle_root_after",
                "Lưu toàn bộ sự kiện CoC có chữ ký Ed25519, liên kết prev_root và giá trị Merkle Root sau khi thêm sự kiện.",
            ],
            [
                "checkpoints\n(Merkle-CoC)",
                "checkpoint_id (PK), tree_size, merkle_root, auditor_id, auditor_signature",
                "Lưu các điểm neo toàn vẹn (tree_size + merkle_root) được Auditor ký xác nhận để chống cắt ngắn log.",
            ],
            [
                "baseline_events\n(Baseline)",
                "seq_id (PK), evidence_id, event_type, actor_id, actor_role, timestamp, payload_hash, metadata_json, record_hash",
                "Bảng phẳng đối chứng của hệ thống Baseline, chỉ lưu record_hash SHA-256 độc lập từng dòng.",
            ],
        ],
        col_widths_cm=[3.2, 7.2, 5.6],
    )

    doc.add_heading("3.4. Cơ chế bảo vệ tính toàn vẹn", level=2)
    add_body(
        doc,
        "Tính toàn vẹn của Merkle-CoC được bảo đảm qua bốn lớp liên hoàn: "
        "(1) Tuần tự hóa chuẩn tắc (canonical_bytes) sắp xếp khóa JSON theo thứ tự từ điển, loại bỏ khoảng trắng thừa để cùng một sự kiện "
        "luôn tạo ra đúng một chuỗi byte duy nhất; "
        "(2) Liên kết prev_root đưa Merkle Root ngay trước đó vào nội dung ký của sự kiện kế tiếp, ngăn chặn việc tráo đổi thứ tự sự kiện; "
        "(3) Chữ ký số Ed25519 (thư viện cryptography [11]) ký trên canonical_bytes bảo đảm chống chối bỏ và ngăn kẻ tấn công sửa dữ liệu rồi băm lại; "
        "và (4) Cây Merkle tách miền theo RFC 6962 [5] sử dụng tiền tố 0x00 cho nút lá (SHA256(0x00 || B)) và 0x01 cho nút trong (SHA256(0x01 || L || R)) "
        "để phòng chống tấn công tiền ảnh thứ hai. Khi cần đối chiếu toàn bộ nhật ký trước nguy cơ xóa các dòng cuối (truncation), "
        "hệ thống sử dụng bản ghi Checkpoint chứa (tree_size, merkle_root) có chữ ký của Auditor làm điểm neo tin cậy."
    )

    doc.add_heading("3.5. Cơ chế phân quyền", level=2)
    add_body(
        doc,
        "Mô-đun src/access_control.py cài đặt chính sách RBAC cho 4 vai trò. Mọi yêu cầu ghi sự kiện không nằm trong tập quyền "
        "sẽ bị hàm authorize_action() từ chối bằng ngoại lệ AccessDeniedError trước khi ký số:"
    )
    add_table_caption(doc, "Bảng 3.2. Ma trận phân quyền RBAC trên 4 vai trò và 5 loại sự kiện")
    add_clean_table(
        doc,
        ["Vai trò", "RECEIVE", "HANDOVER", "ANALYZE", "ARCHIVE", "NEAR_MISS_ALERT"],
        [
            ["COLLECTOR", "Cho phép", "Cho phép", "Từ chối", "Từ chối", "Cho phép"],
            ["CUSTODIAN", "Từ chối", "Cho phép", "Từ chối", "Cho phép", "Cho phép"],
            ["ANALYST", "Từ chối", "Cho phép", "Cho phép", "Từ chối", "Cho phép"],
            ["AUDITOR", "Từ chối", "Từ chối", "Từ chối", "Từ chối", "Từ chối (Chỉ đọc & ký Checkpoint)"],
        ],
        col_widths_cm=[2.8, 2.2, 2.4, 2.2, 2.2, 4.2],
    )

    doc.add_heading("3.6. Quy trình hoạt động", level=2)
    add_body(
        doc,
        "Luồng xử lý ghi nhận gồm 5 bước tuần tự: kiểm tra tác nhân đã đăng ký và quyền RBAC -> tạo EvidenceEvent gắn prev_root -> "
        "tính canonical_bytes và ký Ed25519 -> băm lá 0x00 và cập nhật Merkle Tree tăng dần O(log N) -> ghi vào bảng custody_events. "
        "Ở chiều kiểm tra, hệ thống hỗ trợ hai chế độ: verify_inclusion(seq_id, trusted_root) kiểm tra chữ ký và bằng chứng Merkle "
        "cho một sự kiện đơn lẻ trong O(log N); và verify_full_log(trusted_checkpoint) kiểm toán lại toàn bộ thứ tự seq_id, chuỗi prev_root, "
        "quyền RBAC, chữ ký Ed25519, dựng lại cây Merkle và đối chiếu kích thước/gốc với Checkpoint."
    )

    # =========================================================================
    # CHƯƠNG 4. TRIỂN KHAI VÀ THỰC NGHIỆM
    # =========================================================================
    doc.add_page_break()
    doc.add_heading("CHƯƠNG 4. TRIỂN KHAI VÀ THỰC NGHIỆM", level=1)

    doc.add_heading("4.1. Môi trường triển khai", level=2)
    env = exp["environment"]
    add_body(
        doc,
        f"Chương trình được triển khai và chạy thực nghiệm trên môi trường thực tế ghi nhận trong results/experiment_results.json: "
        f"Python {env['python']}, hệ điều hành {env['platform']}, bộ xử lý {env['processor']}. "
        f"Các thư viện sử dụng được khóa phiên bản trong requirements.txt gồm: cryptography==50.0.2, pandas==3.0.1, numpy==2.4.2, "
        f"matplotlib==3.11.2, scikit-learn==1.8.0 và mô-đun sqlite3 chuẩn của Python. Cấu hình thực nghiệm cố định hạt giống "
        f"seeds = {env['seeds']} với 3 lần lặp ở mỗi quy mô."
    )

    doc.add_heading("4.2. Triển khai chương trình", level=2)
    add_body(doc, "Mã nguồn dự án được tổ chức thành các mô-đun tách biệt theo chức năng:")
    add_bullet(doc, "Định nghĩa 5 loại sự kiện (EventType) và cấu trúc chuẩn tắc EvidenceEvent (canonical_bytes).", "src/schema.py: ")
    add_bullet(doc, "Sinh cặp khóa Ed25519 (hỗ trợ seed tái lập), ký số, xác minh chữ ký và hàm băm SHA-256.", "src/crypto_utils.py: ")
    add_bullet(doc, "Định nghĩa 4 vai trò RBAC và hàm kiểm tra quyền authorize_action.", "src/access_control.py: ")
    add_bullet(doc, "Cài đặt cây Merkle tách miền RFC 6962, cập nhật tăng dần O(log N) và tạo/kiểm chứng Inclusion Proof.", "src/merkle.py: ")
    add_bullet(doc, "Hai lớp lưu trữ SQLite dùng để chạy đối chứng trực tiếp giữa phương pháp nền và phương pháp cải tiến.", "src/baseline_store.py & src/merkle_coc_store.py: ")
    add_bullet(doc, "Kịch bản kiểm tra dữ liệu (prepare_data_and_eda.py), chạy benchmark và ma trận tấn công (run_experiments.py), và vẽ biểu đồ (generate_figures.py).", "scripts/: ")

    doc.add_heading("4.3. Thiết lập thực nghiệm", level=2)
    add_body(
        doc,
        "Thực nghiệm đối chứng so sánh trực tiếp Baseline (SQLite + SHA-256 phẳng từng dòng) với Merkle-CoC (RBAC + Ed25519 + prev_root + "
        "RFC 6962 Merkle Tree + Signed Checkpoint). Dữ liệu đầu vào là tập dữ liệu tổng hợp adf_fp.csv (không phải dữ liệu chứng cứ vụ việc "
        "thực tế và không phải dữ liệu của bài báo gốc), được đánh giá ở 3 mức quy mô: 1.000, 5.000 và 9.721 sự kiện. Tại mỗi quy mô, "
        "chương trình chạy lặp 3 lần với seeds = [42, 1337, 2025] để lấy giá trị trung bình và độ lệch chuẩn."
    )

    doc.add_heading("4.4. Kết quả kiểm thử chức năng", level=2)
    add_body(
        doc,
        "Bộ kiểm thử tự động trong tests/test_merkle_coc.py (chạy bằng lệnh python -m unittest discover -s tests -v) đã thực thi "
        "thành công toàn bộ 8/8 ca kiểm thử (Ran 8 tests in 0.294s — OK):"
    )
    add_table_caption(doc, "Bảng 4.1. Danh sách 8 ca kiểm thử tự động trong tests/test_merkle_coc.py")
    add_clean_table(
        doc,
        ["STT", "Tên ca kiểm thử", "Mục đích kiểm chứng", "Kết quả"],
        [
            ["1", "test_incremental_matches_full_rebuild", "Kiểm tra Merkle Root cập nhật tăng dần khớp với dựng lại toàn bộ", "PASS"],
            ["2", "test_inclusion_proof_valid_and_tamper_rejected", "Kiểm tra Inclusion Proof hợp lệ và từ chối dữ liệu bị sửa", "PASS"],
            ["3", "test_integration_full_lifecycle_and_inclusion_proof", "Kiểm tra vòng đời RECEIVE->HANDOVER->ANALYZE->NEAR_MISS_ALERT", "PASS"],
            ["4", "test_negative_rbac_unauthorized_actions", "Kiểm tra chặn AUDITOR/ANALYST/COLLECTOR ghi sai quyền RBAC", "PASS"],
            ["5", "test_tamper_field_modification", "Phát hiện sửa cột timestamp trong bảng custody_events", "PASS"],
            ["6", "test_tamper_row_deletion_detected_by_merkle_missed_by_baseline", "Chứng minh Merkle-CoC phát hiện xóa dòng cuối còn Baseline bỏ lọt", "PASS"],
            ["7", "test_tamper_reordering_and_rehash_forgery", "Phát hiện tráo đổi nội dung giữa 2 sự kiện trong DB", "PASS"],
            ["8", "test_tamper_forged_signature", "Phát hiện chữ ký số Ed25519 bị làm giả hoặc sai lệch", "PASS"],
        ],
        col_widths_cm=[1.2, 6.2, 6.8, 1.8],
    )

    doc.add_heading("4.5. Kết quả thực nghiệm về thời gian xây dựng nhật ký", level=2)
    add_body(
        doc,
        "Bảng 4.2 và Hình 4.1 trình bày kết quả đo thời gian xây dựng (ingest), kiểm toán toàn bộ (full audit), xác minh đơn lẻ và dung lượng "
        "lưu trữ trung bình qua 3 seeds. Tại quy mô 9.721 sự kiện, thời gian ghi của Baseline là 0,1111 ± 0,0035 giây, trong khi Merkle-CoC "
        "cần 0,7115 ± 0,0209 giây (gấp khoảng 6,4 lần). Chi phí tăng thêm này đến từ việc tuần tự hóa JSON chuẩn tắc, kiểm tra RBAC, "
        "tính chữ ký Ed25519 cho từng sự kiện và cập nhật các nút trên đường đi lên gốc của cây Merkle. Dù vậy, tốc độ đạt ~13.660 sự kiện/giây "
        "vẫn đáp ứng tốt nhu cầu ghi nhận nhật ký theo thời gian thực."
    )
    add_table_caption(doc, "Bảng 4.2. Kết quả benchmark thời gian xây dựng, kiểm toán và dung lượng lưu trữ (3 seeds)")
    b_rows = [
        [
            f"{r['scale']:,}",
            f"{r['baseline_ingest_s_mean']:.4f} ± {r['baseline_ingest_s_std']:.4f}",
            f"{r['merkle_ingest_s_mean']:.4f} ± {r['merkle_ingest_s_std']:.4f}",
            f"{r['merkle_full_verify_s_mean']:.4f}",
            f"{r['merkle_single_verify_ms_mean']:.4f} ms",
            f"{r['merkle_proof_hashes']} ({r['merkle_proof_bytes']} B)",
            f"{r['baseline_db_kb']:.0f} / {r['merkle_db_kb']:.0f} KB",
        ]
        for r in exp["benchmark_summary"]
    ]
    add_clean_table(
        doc,
        ["Quy mô (N)", "Base Ingest (s)", "Merkle Ingest (s)", "Full Audit (s)", "Verify 1 sự kiện", "Proof (hashes/B)", "DB Base / Merkle"],
        b_rows,
        col_widths_cm=[1.8, 2.5, 2.5, 2.0, 2.3, 2.3, 2.6],
    )
    add_figure(
        doc,
        FIG_DIR / "fig3_scalability_benchmark.png",
        "Hình 4.1. So sánh thời gian ghi nhận, kiểm toán toàn bộ và xác minh đơn lẻ theo quy mô sự kiện.",
        "Kết quả thực nghiệm từ scripts/run_experiments.py (trung bình 3 seeds: 42, 1337, 2025).",
        width_in=6.2,
    )

    doc.add_heading("4.6. Kết quả thực nghiệm về thời gian xác minh", level=2)
    add_body(
        doc,
        "Khi kiểm toán toàn bộ nhật ký tại N = 9.721, Baseline mất 0,0630 giây (do chỉ băm lại từng dòng độc lập), còn Merkle-CoC mất "
        "1,2477 giây vì phải xác minh toàn bộ 9.721 chữ ký Ed25519, kiểm tra chuỗi prev_root và dựng lại toàn bộ cây Merkle. Tuy nhiên, "
        "ưu thế rõ rệt của Merkle-CoC nằm ở thao tác xác minh cục bộ một sự kiện (Hình 4.1c): khi quy mô tăng gần 10 lần từ 1.000 lên 9.721, "
        "thời gian xác minh đơn lẻ vẫn giữ ổn định quanh 0,23–0,27 ms (0,2318 ms tại N = 9.721) với kích thước bằng chứng chỉ tăng theo logarit "
        "từ 10 mã băm (320 byte) lên 14 mã băm (448 byte)."
    )

    doc.add_heading("4.7. Kết quả về dung lượng lưu trữ", level=2)
    add_body(
        doc,
        "Dung lượng tệp cơ sở dữ liệu SQLite tăng tuyến tính theo số sự kiện ở cả hai phương pháp. Tại quy mô 9.721 dòng, tệp baseline.db "
        "chiếm 3.008 KB (~2,94 MB) còn tệp merkle_coc.db chiếm 9.768 KB (~9,54 MB), tức cao hơn khoảng 3,25 lần. Nguyên nhân là bảng "
        "custody_events lưu thêm chuỗi canonical_json để phục vụ tái kiểm chứng độc lập, chữ ký Ed25519 (128 ký tự hex), mã băm lá (leaf_hash), "
        "prev_root và merkle_root_after."
    )

    doc.add_heading("4.8. Kết quả phát hiện hành vi sửa đổi", level=2)
    add_body(
        doc,
        "Bảng 4.3 và Hình 4.2 tổng hợp kết quả chạy 6 kịch bản tấn công giả mạo (mỗi kịch bản thử trên 3 seeds, tổng 18 lượt) đối với "
        "cả hai hệ thống:"
    )
    add_table_caption(doc, "Bảng 4.3. Kết quả kiểm thử phát hiện hành vi sửa đổi trái phép giữa Baseline và Merkle-CoC")
    t_rows = [
        [
            t["scenario"],
            str(t["trials"]),
            f"{t['baseline_detected']}/{t['trials']} ({t['baseline_tdr']*100:.0f}%)",
            f"{t['merkle_detected']}/{t['trials']} ({t['merkle_tdr']*100:.0f}%)",
        ]
        for t in exp["tamper_matrix"]
    ]
    t_rows.append(["Tổng hợp (18 lượt)", "18", "3/18 (16,7%)", "18/18 (100%)"])
    add_clean_table(
        doc,
        ["Kịch bản tấn công", "Số lượt thử", "Baseline phát hiện", "Merkle-CoC phát hiện"],
        t_rows,
        col_widths_cm=[5.6, 2.4, 4.0, 4.0],
    )
    add_figure(
        doc,
        FIG_DIR / "fig2_tamper_detection.png",
        "Hình 4.2. So sánh tỷ lệ phát hiện giả mạo giữa Baseline và Merkle-CoC trên 6 kịch bản tấn công.",
        "Kết quả thực nghiệm từ scripts/run_experiments.py (trung bình 3 seeds).",
        width_in=5.8,
    )
    add_body(
        doc,
        "Phân tích chi tiết cho thấy: Baseline chỉ phát hiện được kịch bản A1 (sửa trường timestamp mà không tính lại mã băm), đạt 16,7% (3/18 lượt). "
        "Khi kẻ tấn công tự tính lại record_hash (A2), xóa dòng cuối (A3), tráo thứ tự hai bản ghi (A4), ghi sai quyền (A5) hoặc làm giả chữ ký (A6), "
        "Baseline đều trả về hợp lệ (0% phát hiện). Đặc biệt đối với trường hợp cắt ngắn hoặc xóa dòng cuối (A3): nếu không có điểm neo độc lập "
        "(Checkpoint chứa tree_size và merkle_root được Auditor ký), việc chỉ kiểm tra tính nhất quán nội bộ của các dòng còn lại cũng không thể biết "
        "log đã bị cắt ngắn ở phần đuôi. Nhờ đối chiếu với Signed Checkpoint, Merkle-CoC phát hiện chính xác 100% (18/18 lượt) với 0% cảnh báo giả."
    )

    doc.add_heading("4.9. Đánh giá chung", level=2)
    add_body(doc, "Kết quả thực nghiệm phản ánh rõ sự đánh đổi giữa mức độ bảo đảm an toàn và chi phí tài nguyên:")
    add_bullet(doc, "Merkle-CoC phát hiện toàn bộ 6 kịch bản sửa, băm lại, xóa, tráo thứ tự, vi phạm RBAC và giả mạo chữ ký; hỗ trợ xác minh đơn lẻ O(log N) dưới 0,24 ms với bằng chứng 448 byte; và dùng Signed Checkpoint để chặn hành vi cắt ngắn nhật ký.", "Ưu điểm: ")
    add_bullet(doc, "Thời gian ghi nhận tăng khoảng 6,4 lần (0,7115 s so với 0,1111 s tại N = 9.721), thời gian kiểm toán toàn bộ tăng lên 1,2477 s và dung lượng SQLite tăng ~3,25 lần. Bên cạnh đó, thực nghiệm mới chạy 3 seeds trên dữ liệu tổng hợp nên chưa phản ánh đầy đủ độ trễ I/O của hệ thống điều tra số thực tế.", "Hạn chế và đánh đổi: ")

    # =========================================================================
    # CHƯƠNG 5. KẾT LUẬN VÀ HƯỚNG PHÁT TRIỂN
    # =========================================================================
    doc.add_page_break()
    doc.add_heading("CHƯƠNG 5. KẾT LUẬN VÀ HƯỚNG PHÁT TRIỂN", level=1)

    doc.add_heading("5.1. Kết quả đạt được", level=2)
    add_body(
        doc,
        "Đồ án đã hoàn thành việc nghiên cứu bài báo nền [1] và các chuẩn mật mã liên quan, từ đó thiết kế và cài đặt thành công nguyên mẫu "
        "Merkle-CoC bằng Python và SQLite. Hệ thống đã chuyển hóa phân loại sự cố chủ động (NEAR_MISS_ALERT) vào quy trình Chain of Custody, "
        "tích hợp kiểm soát truy cập RBAC 4 vai trò, chữ ký số Ed25519, liên kết prev_root, cây Merkle RFC 6962 và điểm neo Checkpoint. "
        "Toàn bộ 8/8 ca kiểm thử chức năng và tấn công đều đạt yêu cầu; kết quả đối chứng qua 3 seeds cho thấy tỷ lệ phát hiện giả mạo tăng từ "
        "16,7% (Baseline) lên 100% (Merkle-CoC) với chi phí xác minh đơn lẻ chỉ ~0,23 ms."
    )

    doc.add_heading("5.2. Hạn chế nghiên cứu", level=2)
    add_bullet(doc, "Cơ sở dữ liệu SQLite lưu trên một máy cục bộ; điểm neo Checkpoint cần được lưu trữ và bảo vệ độc lập bên ngoài để tránh bị xóa đồng thời khi máy chủ bị chiếm quyền.")
    add_bullet(doc, "Khóa Ed25519 trong nguyên mẫu được sinh theo seed cố định để bảo đảm tính tái lập, chưa tích hợp cơ chế quản lý chứng thư số (PKI/HSM) hay thu hồi khóa.")
    add_bullet(doc, "Dữ liệu adf_fp.csv là dữ liệu mô phỏng và số lần chạy lặp còn nhỏ (3 seeds), chưa đánh giá trên luồng nhật ký thực tế từ hệ thống SIEM/Sysmon.")
    add_bullet(doc, "Chưa mở rộng kiểm thử sang các tấn công kênh kề, từ chối dịch vụ hoặc lộ khóa bí mật của điều tra viên.")

    doc.add_heading("5.3. Hướng phát triển", level=2)
    add_bullet(doc, "Thử nghiệm trên bộ dữ liệu nhật ký và quy trình điều tra số thực tế được cấp phép.")
    add_bullet(doc, "Tích hợp dịch vụ đóng dấu thời gian độc lập chuẩn RFC 3161 (TSA) hoặc neo Merkle Root định kỳ ra hệ thống lưu trữ ngoài để tăng độ tin cậy cho Checkpoint.")
    add_bullet(doc, "Bổ sung bằng chứng nhất quán (Merkle Consistency Proof) theo RFC 6962 để chứng minh nhật ký chỉ thêm giữa hai Checkpoint liên tiếp.")
    add_bullet(doc, "Tích hợp PKI/HSM cho quản trị khóa và xây dựng giao diện trực quan phục vụ kiểm toán viên tra cứu bằng chứng.")

    doc.add_heading("5.4. Kết luận", level=2)
    add_body(
        doc,
        "Việc kết hợp chữ ký số Ed25519, kiểm soát truy cập RBAC và nhật ký Merkle tách miền RFC 6962 mang lại một giải pháp gọn nhẹ nhưng "
        "hiệu quả rõ rệt trong việc khắc phục các lỗ hổng toàn vẹn của lưu trữ nhật ký chứng cứ truyền thống. Dù còn tồn tại sự đánh đổi nhất "
        "định về thời gian ghi và dung lượng lưu trữ, nguyên mẫu đã chứng minh tính khả thi về mặt kỹ thuật và là nền tảng vững chắc cho các "
        "mở rộng hướng tới môi trường điều tra số thực tế."
    )

    # =========================================================================
    # TÀI LIỆU THAM KHẢO
    # =========================================================================
    doc.add_page_break()
    doc.add_heading("TÀI LIỆU THAM KHẢO", level=1)

    refs = [
        "[1] N. Ebert, T. Schaltegger, B. Ambuehl, T. Geppert, A. Trammell, M. Knieps, and V. Zimmermann, \"Learning from safety science: designing incident reporting systems in cybersecurity,\" Journal of Cybersecurity, vol. 11, no. 1, tyaf019, Aug. 2025. DOI: 10.1093/cybsec/tyaf019.",
        "[2] K. Kent, S. Chevalier, T. Grance, and H. Dang, \"Guide to Integrating Forensic Techniques into Incident Response (NIST Special Publication 800-86),\" National Institute of Standards and Technology, Aug. 2006. DOI: 10.6028/NIST.SP.800-86.",
        "[3] National Institute of Standards and Technology (NIST), \"Secure Hash Standard (SHS) — FIPS PUB 180-4,\" U.S. Department of Commerce, Aug. 2015. DOI: 10.6028/NIST.FIPS.180-4.",
        "[4] S. Josefsson and I. Liusvaara, \"Edwards-Curve Digital Signature Algorithm (EdDSA) — RFC 8032,\" Internet Engineering Task Force (IETF), Jan. 2017. [Online]. Available: https://www.rfc-editor.org/rfc/rfc8032",
        "[5] B. Laurie, A. Langley, and E. Kasper, \"Certificate Transparency — RFC 6962,\" Internet Engineering Task Force (IETF), Jun. 2013. [Online]. Available: https://www.rfc-editor.org/rfc/rfc6962",
        "[6] R. S. Sandhu, E. J. Coyne, H. L. Feinstein, and C. E. Youman, \"Role-based access control models,\" IEEE Computer, vol. 29, no. 2, pp. 38–47, Feb. 1996. DOI: 10.1109/2.485845.",
        "[7] A. H. Lone and R. N. Mir, \"Forensic-chain: Blockchain based digital forensics chain of custody with PoC in Hyperledger Composer,\" Digital Investigation, vol. 28, pp. 44–55, Mar. 2019. DOI: 10.1016/j.diin.2019.01.002.",
        "[8] \"Management of the Chain of Custody of Digital Evidence Using Blockchain and Self-Sovereign Identities: A Systematic Literature Review,\" IEEE Access, 2025. DOI: 10.1109/ACCESS.2025.3560191.",
        "[9] \"Active block hashing for efficient integrity verification of modern storage media and their forensic duplicates,\" Forensic Science International: Digital Investigation, 2026. DOI: 10.1016/j.fsidi.2026.302193.",
        "[10] Python Software Foundation, \"sqlite3 — DB-API 2.0 interface for SQLite databases,\" Python 3.11 Documentation. [Online]. Available: https://docs.python.org/3.11/library/sqlite3.html",
        "[11] Python Cryptographic Authority, \"cryptography — Ed25519 Signing and Verification Documentation.\" [Online]. Available: https://cryptography.io/en/latest/hazmat/primitives/asymmetric/ed25519/",
    ]
    for ref in refs:
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        p.paragraph_format.line_spacing = 1.25
        p.paragraph_format.space_after = Pt(5)
        p.add_run(ref)

    # =========================================================================
    # PHỤ LỤC: DANH SÁCH HÌNH CẦN BỔ SUNG
    # =========================================================================
    doc.add_page_break()
    doc.add_heading("DANH SÁCH HÌNH CẦN BỔ SUNG", level=1)
    add_body(
        doc,
        "Theo yêu cầu không tự tạo sơ đồ hoặc ảnh minh họa giả lập, dưới đây là danh sách các sơ đồ kiến trúc và thiết kế bạn nên "
        "tự vẽ bằng PowerPoint, draw.io hoặc Microsoft Word rồi chèn vào báo cáo:"
    )

    add_body(doc, "", "1. Hình 3.2 — Sơ đồ kiến trúc tổng thể hệ thống Merkle-CoC (Đặt ở Mục 3.2, Chương 3)", space_after=2)
    add_bullet(doc, "Minh họa luồng xử lý từ tác nhân đến lưu trữ và kiểm chứng trong MerkleCoCStore.")
    add_bullet(doc, "Thành phần cần có: (1) Tác nhân (Collector, Custodian, Analyst, Auditor); (2) Khối EvidenceEvent & canonical_bytes (prev_root); (3) Khối kiểm tra RBAC; (4) Khối ký số Ed25519; (5) Khối Merkle Tree RFC 6962 (0x00/0x01); (6) CSDL SQLite (3 bảng actors, custody_events, checkpoints); (7) Khối kiểm chứng (Inclusion Proof & Full Audit).")
    add_bullet(doc, "Cách vẽ (draw.io / Word Shapes): Vẽ 5 hộp chữ nhật nằm ngang nối bằng mũi tên một chiều từ trái sang phải; phía dưới đặt hộp CSDL SQLite nhận mũi tên từ bước 5, và một nhánh mũi tên từ khối Merkle Tree xuống hộp Kiểm chứng.")
    add_bullet(doc, "Chú thích dưới hình: \"Hình 3.2. Kiến trúc xử lý và kiểm chứng toàn vẹn của nguyên mẫu Merkle-CoC. Nguồn: Tác giả tự thiết kế theo mã nguồn src/merkle_coc_store.py.\"")

    add_body(doc, "", "2. Hình 3.3 — Sơ đồ thực thể liên kết (ERD) cơ sở dữ liệu SQLite (Đặt ở Mục 3.3, Chương 3)", space_after=2)
    add_bullet(doc, "Thể hiện cấu trúc bảng và khóa ngoại giữa các bảng trong SQLite.")
    add_bullet(doc, "Thành phần cần có: 3 bảng của Merkle-CoC (actors, custody_events, checkpoints) và 1 bảng tách biệt của Baseline (baseline_events) với đúng các cột ở Bảng 3.1.")
    add_bullet(doc, "Cách vẽ: Tạo 3 hộp bảng cho Merkle-CoC, nối mũi tên quan hệ 1-nhiều từ actors(actor_id) đến custody_events(actor_id), và đường nét đứt từ custody_events(merkle_root_after) sang checkpoints(merkle_root).")
    add_bullet(doc, "Chú thích dưới hình: \"Hình 3.3. Sơ đồ thiết kế cơ sở dữ liệu SQLite của Merkle-CoC và Baseline. Nguồn: Tác giả tự thiết kế theo mã nguồn.\"")

    add_body(doc, "", "3. Hình 4.3 — Ảnh chụp màn hình terminal kết quả chạy thực tế (Tùy chọn bổ sung ở Mục 4.4, Chương 4)", space_after=2)
    add_bullet(doc, "Chứng minh trực quan kết quả chạy lệnh python -m unittest discover -s tests -v (Ran 8 tests ... OK) và python scripts/run_experiments.py trên máy của bạn.")
    add_bullet(doc, "Cách thực hiện: Mở PowerShell tại thư mục dự án, chạy 2 lệnh trên và chụp màn hình thật bằng Snipping Tool rồi chèn vào Mục 4.4.")

    OUT_DOCX.parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(OUT_DOCX))
    print(f"Generated formal report: {OUT_DOCX}")


if __name__ == "__main__":
    main()
