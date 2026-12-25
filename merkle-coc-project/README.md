# Merkle-CoC: Tự động hóa Chain of Custody và Kiểm tra Toàn vẹn bằng Merkle Log

Nguyên mẫu thực nghiệm và khung đánh giá tái lập cho đề tài cuối kỳ: xây dựng hệ thống ghi nhận nhận / bàn giao / phân tích chứng cứ số có chữ ký Ed25519, kiểm soát truy cập theo vai trò (RBAC), và nhật ký toàn vẹn bằng cây Merkle (RFC 6962 domain-separated SHA-256) trên SQLite.

## Tài liệu nền chính
- Ebert, N., Schaltegger, T., Ambuehl, B., Geppert, T., Trammell, A., Knieps, M., & Zimmermann, V. (2025). *Learning from safety science: designing incident reporting systems in cybersecurity*. Journal of Cybersecurity, 11(1), tyaf019. DOI: `10.1093/cybsec/tyaf019`.

## Cấu trúc thư mục
- `data/`: Bộ dữ liệu `adf_fp.csv` và `manifest.json` (SHA-256 checksum, schema, chất lượng dữ liệu).
- `src/`: Mã nguồn lõi (`schema.py`, `crypto_utils.py`, `access_control.py`, `merkle.py`, `baseline_store.py`, `merkle_coc_store.py`).
- `tests/`: Unit test, Integration test, Negative RBAC test và Tamper test (`test_merkle_coc.py`).
- `scripts/`: Script EDA (`prepare_data_and_eda.py`), chạy ma trận thực nghiệm 3 seed (`run_experiments.py`), vẽ biểu đồ (`generate_figures.py`), tạo báo cáo Word và Slide PowerPoint (`build_report_and_slides.py`).
- `results/`: Dữ liệu thô thực nghiệm (`eda_summary.json`, `experiment_results.json`, các file `.csv`).
- `figures/`: 4 biểu đồ định lượng độ phân giải cao.
- `docs/`: Báo cáo Word hoàn chỉnh (`Bao_Cao_Cuoi_Ky_Merkle_CoC.docx`) và Slide thuyết trình (`Slide_Thuyet_Trinh_Merkle_CoC.pptx`).

## Cách tái lập toàn bộ kết quả
```powershell
python scripts/prepare_data_and_eda.py
python -m unittest discover -s tests -v
python scripts/run_experiments.py
python scripts/generate_figures.py
python scripts/build_report_and_slides.py
```
