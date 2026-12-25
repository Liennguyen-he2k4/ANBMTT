from __future__ import annotations

from pathlib import Path
from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Pt, RGBColor

OUT_PATH = Path(r"C:\Users\acer\.gemini\antigravity\scratch\merkle-coc-project\docs\Kich_Ban_Thuyet_Trinh_Va_Hoi_Dap.docx")


def add_table(doc: Document, headers: list[str], rows: list[list[str]]) -> None:
    table = doc.add_table(rows=1 + len(rows), cols=len(headers))
    table.style = "Light Grid Accent 1"
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    for c_idx, h in enumerate(headers):
        cell = table.rows[0].cells[c_idx]
        cell.text = h
        for p in cell.paragraphs:
            for r in p.runs:
                r.bold = True
                r.font.size = Pt(10)
    for r_idx, row in enumerate(rows, start=1):
        for c_idx, val in enumerate(row):
            cell = table.rows[r_idx].cells[c_idx]
            cell.text = val
            for p in cell.paragraphs:
                for r in p.runs:
                    r.font.size = Pt(9.5)
    doc.add_paragraph("")


def add_qa(doc: Document, q_num: int, question: str, answer: str) -> None:
    p_q = doc.add_paragraph()
    r_q = p_q.add_run(f"Câu {q_num}: {question}")
    r_q.bold = True
    r_q.font.color.rgb = RGBColor(0x00, 0x20, 0x60)
    r_q.font.size = Pt(11.5)

    p_a = doc.add_paragraph()
    r_a = p_a.add_run("Trả lời: ")
    r_a.bold = True
    p_a.add_run(answer)


def main() -> None:
    doc = Document()
    normal = doc.styles["Normal"]
    normal.font.name = "Times New Roman"
    normal.font.size = Pt(11.5)
    normal.paragraph_format.line_spacing = 1.2
    normal.paragraph_format.space_after = Pt(5)

    # Title
    p_title = doc.add_paragraph()
    p_title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r_t = p_title.add_run("TÀI LIỆU HƯỚNG DẪN THUYẾT TRÌNH, CHẠY DỰ ÁN VÀ PHẢN BIỆN Q&A\n")
    r_t.bold = True
    r_t.font.size = Pt(15)
    r_t.font.color.rgb = RGBColor(0xC0, 0x00, 0x00)

    p_sub = doc.add_paragraph()
    p_sub.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r_s = p_sub.add_run(
        "Đề tài: Tự động hóa Chain of Custody và kiểm tra toàn vẹn bằng Merkle Log\n"
        "Sinh viên: Nguyễn Thị Kim Liên — Lớp: 11_CNPM1 | GVHD: ThS. Phạm Trọng Huynh"
    )
    r_s.italic = True
    r_s.font.size = Pt(11)

    # =========================================================================
    # PHAN 1: KICH BAN THUYET TRINH
    # =========================================================================
    doc.add_heading("PHẦN 1. KỊCH BẢN THUYẾT TRÌNH THEO TỪNG SLIDE (7–9 PHÚT)", level=1)
    doc.add_paragraph(
        "Mẹo trình bày: Nói chậm rãi, nhìn giảng viên và chỉ tay vào các điểm nhấn trên sơ đồ/bảng biểu. "
        "Tổng thời lượng lý tưởng là 8 phút."
    )

    slides_script = [
        (
            "Slide 1: Trang bìa (~20 giây)",
            "Em chào thầy Phạm Trọng Huynh. Em là Nguyễn Thị Kim Liên, sinh viên lớp 11_CNPM1. "
            "Hôm nay em xin trình bày báo cáo đồ án môn An toàn và Bảo mật Hệ thống Thông tin với đề tài: "
            "\"Tự động hóa Chain of Custody và kiểm tra toàn vẹn bằng Merkle Log\"."
        ),
        (
            "Slide 2: Nội dung trình bày (~15 giây)",
            "Bài báo cáo của em gồm 6 phần chính: (1) Giới thiệu, (2) Mục tiêu nghiên cứu, "
            "(3) Cơ sở lý thuyết và phương pháp, (4) Kết quả thực nghiệm, (5) Giới hạn nghiên cứu và (6) Kết luận."
        ),
        (
            "Slide 3: 1. Giới thiệu (~1 phút)",
            "Thưa thầy, trong điều tra số, Chain of Custody ghi nhận toàn bộ vòng đời nhận, bàn giao, phân tích và lưu trữ chứng cứ. "
            "Tuy nhiên, nếu chỉ lưu nhật ký dạng phẳng thông thường, kẻ tấn công dễ dùng kỹ thuật anti-forensics như xóa log, "
            "sửa dấu thời gian hoặc sửa dữ liệu rồi tự băm lại dòng mà hệ thống không phát hiện được. "
            "Em xuất phát từ bài báo Q1 năm 2025 của Ebert et al. (DOI: 10.1093/cybsec/tyaf019) về thiết kế hệ thống báo cáo sự cố an ninh mạng "
            "theo khoa học an toàn. Bài báo này đề xuất mở rộng phân loại sự cố (kể cả tình huống suýt xảy ra - near-miss) và trách nhiệm giải trình, "
            "nhưng mới dừng ở mức quy trình tổ chức và còn 5 khoảng trống kỹ thuật như: thiếu cơ chế mật mã chống sửa/xóa log, thiếu chữ ký số bàn giao, "
            "thiếu lược đồ chuẩn và RBAC, chưa kiểm thử trước hành vi xóa dấu vết, và thiếu số liệu đánh giá tốc độ chịu tải."
        ),
        (
            "Slide 4: 2. Mục tiêu nghiên cứu (~45 giây)",
            "Từ các khoảng trống đó, mục tiêu tổng quát của em là xây dựng và đánh giá nguyên mẫu hệ thống tự động hóa Chain of Custody "
            "bảo đảm tính toàn vẹn, chống chối bỏ và kiểm soát truy cập trên môi trường cục bộ tái lập được. "
            "Về phạm vi kỹ thuật, em sử dụng ngôn ngữ Python, cơ sở dữ liệu SQLite, thuật toán chữ ký số Ed25519 và tập dữ liệu adf_fp.csv gồm 9.721 dòng; "
            "đồng thời thực hiện đối chứng trực tiếp giữa hệ thống lưu trữ truyền thống (Baseline) và hệ thống cải tiến dùng cây Merkle (Merkle-CoC)."
        ),
        (
            "Slide 5: 3. Cơ sở lý thuyết & Phương pháp (~1 phút)",
            "Ở phần cơ sở lý thuyết và phương pháp: Em kế thừa tinh thần báo cáo chủ động của bài báo gốc để định nghĩa 5 loại sự kiện chuẩn: "
            "RECEIVE, HANDOVER, ANALYZE, ARCHIVE và NEAR_MISS_ALERT. "
            "Mỗi sự kiện được chuyển thành chuỗi byte chuẩn tắc trước khi ký bằng khóa bí mật Ed25519 (thư viện cryptography). "
            "Song song đó, em áp dụng mô hình RBAC với 4 vai trò (COLLECTOR, CUSTODIAN, ANALYST, AUDITOR) và đóng gói mã băm các sự kiện vào cây Merkle "
            "để tạo ra Merkle Root đại diện cho toàn bộ trạng thái nhật ký."
        ),
        (
            "Slide 6: Kiến trúc xử lý Merkle-CoC so với Baseline (~1 phút)",
            "Nhìn trên sơ đồ kiến trúc: ở luồng trên là hệ thống Merkle-CoC của em. Mỗi sự kiện đi qua 5 bước tuần tự: "
            "(1) chuẩn hóa EvidenceEvent có gắn prev_root của sự kiện trước, (2) kiểm tra quyền RBAC, (3) ký số Ed25519, "
            "(4) cập nhật cây Merkle Log, và (5) lưu vào SQLite kèm Signed Checkpoint do Auditor ký. "
            "Khi kiểm tra, hệ thống hỗ trợ 2 chế độ: xác minh nhanh 1 sự kiện bằng Merkle Inclusion Proof và kiểm toán toàn diện. "
            "Ngược lại ở luồng dưới, hệ thống Baseline chỉ băm SHA-256 từng dòng độc lập nên các dòng không liên kết được với nhau."
        ),
        (
            "Slide 7: Ma trận phân quyền RBAC (~30 giây)",
            "Đây là ma trận phân quyền RBAC em đã cài đặt: COLLECTOR được phép nhận, bàn giao và cảnh báo; CUSTODIAN được bàn giao và lưu trữ; "
            "ANALYST được phân tích và cảnh báo. Riêng AUDITOR là vai trò giám sát độc lập nên không được phép ghi bất kỳ sự kiện nào, "
            "chỉ có quyền đọc, xác minh log và ký Checkpoint."
        ),
        (
            "Slide 8: Biểu đồ dữ liệu adf_fp.csv (~1 phút)",
            "Về tập dữ liệu adf_fp.csv: Hình (a) cho thấy tập dữ liệu có 9.721 dòng và bị lệch lớp với 70% là hành vi anti-forensics và 30% bình thường. "
            "Hình (b) thể hiện phân bố 10 loại hành động, trong đó tô đỏ các hành vi phá hoại chứng cứ trực tiếp như ClearLogs, TimestampChange, ObfuscateCode. "
            "Ở hình (c), khi kiểm toán dữ liệu, em phát hiện 4 cột cờ nhị phân (Log_Cleared, Timestomped, Encoded_Payload, Encrypted_Channel) "
            "có xác suất ra nhãn xấu bằng 1,0 (100%) — tức là dấu hiệu rò rỉ nhãn nếu dùng cho học máy."
        ),
        (
            "Slide 9: 4. Kết quả kiểm thử bảo mật (~1 phút 15 giây)",
            "Sang Phần 4 Kết quả thực nghiệm, đầu tiên là bài kiểm thử bảo mật với 6 kịch bản tấn công (A1 đến A6), mỗi kịch bản thử 3 lần trên 3 seed. "
            "Nhìn vào bảng và biểu đồ: Baseline (cột xám) chỉ phát hiện được duy nhất kịch bản A1 (sửa trường dữ liệu mà quên sửa hash), đạt 3/18 lượt tức 16,7%. "
            "Còn từ A2 đến A6 — tức là sửa xong tự băm lại, xóa mất dòng cuối, tráo thứ tự 2 dòng, ghi sai quyền RBAC hay giả chữ ký — Baseline hoàn toàn bỏ lọt (0%). "
            "Ngược lại, hệ thống Merkle-CoC của em (cột xanh lá) phát hiện chính xác 100% (18/18 lượt) trên cả 6 kịch bản."
        ),
        (
            "Slide 10: 4. Đánh giá hiệu năng mở rộng (~1 phút 15 giây)",
            "Tiếp theo là đánh giá hiệu năng khi tăng quy mô từ 1.000 lên 5.000 và 9.721 sự kiện. "
            "Ở biểu đồ (a) và (b), tại 9.721 dòng, Merkle-CoC mất 0,685 giây để ghi toàn bộ (có ký số và dựng cây) và 1,218 giây để kiểm toán toàn bộ — "
            "chậm hơn Baseline nhưng dưới 1 giây cho gần 10.000 sự kiện là rất nhanh. "
            "Điểm mạnh nhất nằm ở biểu đồ (c): khi cần xác minh tính toàn vẹn của 1 sự kiện bất kỳ trong gần 10.000 dòng, "
            "thời gian chỉ mất khoảng 0,239 mili-giây (gần như đi ngang theo độ phức tạp O(log N)) với gói bằng chứng Proof chỉ 14 mã băm, nặng đúng 448 byte."
        ),
        (
            "Slide 11: 5. Giới hạn nghiên cứu (~45 giây)",
            "Em xin trình bày trung thực 4 giới hạn hiện tại của đề tài: (1) SQLite lưu cục bộ đơn điểm, nếu mất Checkpoint ngoài DB thì khó đối chiếu cắt cụt toàn bộ log; "
            "(2) khóa Ed25519 đang tạo theo seed cố định để tái lập thí nghiệm, chưa tích hợp PKI/HSM thực tế; "
            "(3) kết quả bảo mật chỉ khẳng định trên 6 kịch bản A1–A6 đã kiểm thử, chưa tuyên bố chống mọi tấn công; "
            "và (4) tập adf_fp.csv là dữ liệu mô phỏng, cần thử nghiệm thêm trên log hệ điều hành thực tế."
        ),
        (
            "Slide 12–13: 6. Tổng kết & Cảm ơn (~30 giây)",
            "Tổng kết lại, đồ án đã hoàn thiện nguyên mẫu Merkle-CoC tái lập được (8/8 unit/tamper tests PASS), "
            "nâng tỷ lệ phát hiện giả mạo từ 16,7% lên 100% với thời gian xác minh đơn lẻ khoảng 0,24 ms. "
            "Hướng phát triển sắp tới gồm neo Merkle Root lên dịch vụ RFC 3161 TSA, tích hợp PKI/HSM, bổ sung Consistency Proof và thử nghiệm trên log SIEM/Sysmon. "
            "Em xin chân thành cảm ơn thầy đã lắng nghe ạ!"
        ),
    ]

    for s_title, s_text in slides_script:
        p = doc.add_paragraph()
        r1 = p.add_run(s_title + "\n")
        r1.bold = True
        r1.font.color.rgb = RGBColor(0x00, 0x20, 0x60)
        p.add_run(s_text)

    # =========================================================================
    # PHAN 2: HUONG DAN CHAY DU AN & DEMO
    # =========================================================================
    doc.add_heading("PHẦN 2. HƯỚNG DẪN CHẠY DỰ ÁN & DEMO TRƯỚC GIẢNG VIÊN", level=1)
    doc.add_paragraph(
        "Bước 1 — Mở Terminal (PowerShell hoặc VS Code Terminal) tại thư mục dự án:\n"
        "cd C:\\Users\\acer\\.gemini\\antigravity\\scratch\\merkle-coc-project"
    )
    doc.add_paragraph(
        "Bước 2 — Cài đặt thư viện (nếu chạy trên máy mới):\n"
        "pip install -r requirements.txt"
    )
    doc.add_paragraph(
        "Bước 3 — Chạy 4 lệnh tái lập toàn bộ dự án theo thứ tự:"
    )
    add_table(
        doc,
        ["Thứ tự", "Lệnh chạy", "Tác dụng & Kết quả quan sát"],
        [
            ["1 (Demo nhanh nhất)", "python -m unittest discover -s tests -v", "Chạy 8 bài kiểm thử (Merkle tree, vòng đời CoC, chặn RBAC, giả lập sửa/xóa/tráo DB). Kết quả: Ran 8 tests ... OK."],
            ["2", "python scripts/prepare_data_and_eda.py", "Đọc data/adf_fp.csv, tính SHA-256 checksum, thống kê 9.721 dòng và xuất data/manifest.json + results/eda_summary.json."],
            ["3", "python scripts/run_experiments.py", "Chạy ma trận thực nghiệm 3 seeds (42, 1337, 2025) trên 1k/5k/9.721 dòng & 6 kịch bản tấn công A1–A6 (~5-10 giây)."],
            ["4", "python scripts/generate_figures.py", "Vẽ lại toàn bộ biểu đồ PNG vào thư mục figures/ từ số liệu trong results/."],
        ],
    )

    doc.add_paragraph(
        "Tóm tắt nhanh cấu trúc thư mục src/ (nếu thầy yêu cầu mở code xem):\n"
        "• src/schema.py: Định nghĩa EventType (5 loại) và EvidenceEvent (9 trường, có prev_root) + canonical_bytes().\n"
        "• src/access_control.py: Ma trận RBAC 4 vai trò (COLLECTOR, CUSTODIAN, ANALYST, AUDITOR) & AccessDeniedError.\n"
        "• src/crypto_utils.py: Sinh khóa và ký/xác minh chữ ký số Ed25519.\n"
        "• src/merkle.py: Cây Merkle chuẩn RFC 6962 (0x00 cho lá, 0x01 cho nút trong), cập nhật O(log N) & Inclusion Proof.\n"
        "• src/baseline_store.py vs. src/merkle_coc_store.py: Hai lớp lưu trữ SQLite dùng để đối chứng trực tiếp."
    )

    # =========================================================================
    # PHAN 3: CAU HOI PHAN BIEN (Q&A)
    # =========================================================================
    doc.add_heading("PHẦN 3. CÁC CÂU HỎI GIẢNG VIÊN CÓ THỂ HỎI & GỢI Ý TRẢ LỜI", level=1)

    doc.add_heading("3.1. Nhóm câu hỏi về Bài báo gốc (Ebert et al., 2025 — DOI: 10.1093/cybsec/tyaf019)", level=2)
    add_qa(
        doc, 1,
        "Bài báo gốc nói về 'safety science' trong báo cáo sự cố, sao em lại làm về Merkle Log?",
        "Dạ bài báo gốc đề xuất áp dụng khoa học an toàn (từ ngành hàng không/y tế) để thiết kế hệ thống báo cáo sự cố an ninh mạng: "
        "mở rộng phân loại sang cả các sự kiện suýt xảy ra (near-miss) và đảm bảo trách nhiệm giải trình liên tổ chức. "
        "Tuy nhiên bài báo mới dừng ở mức quy trình con người, chưa có cơ chế kỹ thuật bảo vệ log. Vì đề tài yêu cầu 'tái lập có chọn lọc và bổ sung biến thể', "
        "em kế thừa phân loại NEAR_MISS_ALERT của bài báo rồi giải quyết đúng lỗ hổng bảo mật bằng Ed25519, RBAC và Merkle Log."
    )
    add_qa(
        doc, 2,
        "Phương pháp của em có 'độ chính xác' cao hơn bài báo gốc bao nhiêu?",
        "Dạ em không so trực tiếp Accuracy với bài báo gốc, vì bài báo gốc là nghiên cứu định tính về quy trình, không có mô hình thuật toán hay số liệu định lượng. "
        "Thay vào đó, em đo hiệu quả bằng Tỷ lệ phát hiện giả mạo (Tamper Detection Rate) khi đối chứng với hệ thống nền Baseline: "
        "Baseline chỉ bắt được 16,7% (3/18 lượt tấn công), còn Merkle-CoC bắt được 100% (18/18 lượt) với thời gian xác minh 1 sự kiện dưới 0,24 ms."
    )
    add_qa(
        doc, 3,
        "5 khoảng trống của bài báo gốc mà em nêu ra lấy từ đâu?",
        "Dạ khi đọc kỹ bài báo tyaf019, bài báo tập trung vào 4 nguyên tắc xã hội-kỹ thuật (tích hợp workflow, liên kết tổ chức, an toàn tâm lý, trách nhiệm chung) "
        "nhưng hoàn toàn bỏ ngỏ lớp bảo chứng dữ liệu: (1) không có chống sửa/xóa log bằng mật mã, (2) không có chữ ký số khi bàn giao, "
        "(3) không định nghĩa lược đồ JSON và phân quyền RBAC, (4) chưa test trước hành vi anti-forensics, và (5) chưa có benchmark hiệu năng."
    )

    doc.add_heading("3.2. Nhóm câu hỏi về Kỹ thuật, Code & Dữ liệu của dự án", level=2)
    add_qa(
        doc, 4,
        "Tại sao dùng Ed25519 mà không dùng RSA?",
        "Dạ Ed25519 có khóa công khai rất gọn (32 byte), chữ ký chỉ 64 byte, tốc độ ký và xác minh nhanh hơn nhiều so với RSA-2048/4096, "
        "rất phù hợp cho hệ thống ghi nhận hàng nghìn sự kiện nhật ký liên tục mà vẫn đảm bảo mức an toàn tương đương 128-bit."
    )
    add_qa(
        doc, 5,
        "Tiền tố 0x00 và 0x01 theo chuẩn RFC 6962 trong merkle.py dùng để làm gì?",
        "Dạ đây là kỹ thuật tách miền (domain separation) giữa nút lá và nút cha. Nút lá băm SHA256(0x00 || dữ_liệu), nút cha băm SHA256(0x01 || Trái || Phải). "
        "Nếu không có 2 byte phân biệt này, kẻ tấn công có thể thực hiện tấn công tiền ảnh thứ hai (second-preimage attack) bằng cách ghép 2 mã băm làm giả thành 1 nút lá."
    )
    add_qa(
        doc, 6,
        "Tại sao đã có Merkle Tree rồi mà trong EvidenceEvent còn gắn thêm prev_root?",
        "Dạ prev_root gắn giá trị Merkle Root ngay trước đó vào nội dung được ký Ed25519 của sự kiện kế tiếp. "
        "Nhờ vậy, mỗi chữ ký không chỉ khóa nội dung sự kiện hiện tại mà còn khóa chặt vị trí thứ tự thời gian của nó trong chuỗi, "
        "ngăn chặn triệt để hành vi tráo đổi thứ tự 2 sự kiện (kịch bản A4)."
    )
    add_qa(
        doc, 7,
        "Nếu kẻ tấn công chiếm quyền máy chủ rồi sửa luôn cả bảng checkpoints trong SQLite thì sao?",
        "Dạ theo Threat Model ở Chương 2, Checkpoint (chỉ gồm tree_size và merkle_root 32 byte) phải được Auditor ký số Ed25519 "
        "và lưu/đối chiếu bên ngoài cơ sở dữ liệu cục bộ (hoặc gửi tới dịch vụ đóng dấu thời gian RFC 3161 ở hướng phát triển). "
        "Vì kẻ tấn công không có khóa bí mật của Auditor nên không thể tự ký Checkpoint giả được."
    )
    add_qa(
        doc, 8,
        "Tại sao không dùng Blockchain luôn mà dùng SQLite + Merkle Log?",
        "Dạ mục tiêu đồ án cần một nguyên mẫu gọn nhẹ, chạy tái lập nhanh trên máy cục bộ để đo lường hiệu năng có kiểm soát. "
        "SQLite + Merkle Log đạt được tính chất chống sửa/xóa tương đương sổ cái chỉ-thêm mà không tốn chi phí đồng thuận nặng nề; "
        "khi triển khai thực tế liên tổ chức chỉ cần neo định kỳ 32 byte Merkle Root lên Blockchain hoặc TSA."
    )
    add_qa(
        doc, 9,
        "Tại sao trên biểu đồ EDA (c) em lại nói có rò rỉ dữ liệu ở 4 cờ nhị phân, và bộ adf_fp.csv được dùng như thế nào?",
        "Dạ khi kiểm tra thống kê file adf_fp.csv, em thấy 4 cột cờ (Log_Cleared, Timestomped, Encoded_Payload, Encrypted_Channel) có P(AF=1 | flag=1) = 100%, "
        "và cột Action cũng phân tách hoàn toàn nhãn Uses_Anti_Forensics theo luật sinh dữ liệu. Do đó em rất trung thực: "
        "không dùng bộ dữ liệu mô phỏng này để khoe điểm số AI, mà chỉ dùng 9.721 dòng sự kiện của nó làm luồng đầu vào để kiểm thử bảo mật và đo tốc độ xử lý của hệ thống Merkle-CoC."
    )
    add_qa(
        doc, 10,
        "Tại sao Verify 1 sự kiện chỉ tốn ~0,24 ms và Proof chỉ 448 byte khi dữ liệu lên tới 9.721 dòng?",
        "Dạ vì cây Merkle là cây nhị phân cân bằng, chiều cao cây là log2(9721) ≈ 14 tầng. Để chứng minh 1 nút lá nằm trong cây, "
        "ta chỉ cần 14 mã băm láng giềng dọc đường đi lên gốc (14 × 32 byte = 448 byte) và băm lại đúng 14 lần thay vì đọc cả 9.721 dòng. "
        "Đó là lý do độ phức tạp xác minh chỉ là O(log N)."
    )

    OUT_PATH.parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(OUT_PATH))
    print(f"Created: {OUT_PATH}")


if __name__ == "__main__":
    main()
