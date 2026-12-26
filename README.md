# Hệ thống Trí tuệ Nhân tạo Nội bộ — DLA AI

Hệ thống Local AI dành cho **Trường Đại học Kinh tế Công nghiệp Long An (DLA)** vận hành hoàn toàn nội bộ trên Windows (Ollama + Open WebUI + Qwen3 14B + BGE-M3), hỗ trợ chọn & xem trước biểu mẫu trực quan và xuất tệp Microsoft Word (`.docx`) chuẩn **102 biểu mẫu gốc DLA** và **Nghị định 30/2020/NĐ-CP**.

## Cấu trúc thư mục chính
- `DLA AI.exe`: Ứng dụng Desktop khởi động nhanh (có khay hệ thống & mở nhanh thư mục văn bản đã xuất).
- `TAI-LIEU-HUONG-DAN-DLA-AI.pdf`: Bộ tài liệu hướng dẫn sử dụng & quản trị 8 trang trình Lãnh đạo.
- `kho-du-lieu/`:
  - `01-bieu-mau-van-ban/`: 102 biểu mẫu `.docx` hiện hành chia 6 nhóm nghiệp vụ.
  - `02-quy-dinh-quy-che/`: Nghị định 30/2020/NĐ-CP, QĐ 68/QĐ-DLA và hướng dẫn nội bộ.
  - `03-bao-cao-tai-lieu/`: Mẫu báo cáo & kế hoạch.
  - `99-luu-tru-va-tai-nguyen/`: Mẫu cũ lưu trữ (2019/2023), logo, phông chữ (không nạp vào AI).
- `van-ban-da-soan/`: Nơi lưu tự động bản sao các tệp Word (`.docx`) đã xuất.
- `scripts/`: Động cơ khóa định dạng XML V3 (`docx_template_filler.py`), bộ lọc tương tác 2 bước (`dla_template_filter.py`), bộ dựng chuẩn Nghị định 30 (`xuat_word.py`), bộ kết xuất xem trước (`build_template_previews.py`), cấu hình cổng (`setup_dla_ai.py`) và đồng bộ kho tri thức (`sync_knowledge.py`).
- `train-bieu-mau.bat`: Nhấp đúp để tự động đồng bộ biểu mẫu mới + tạo ảnh/PDF xem trước.

## Cài đặt nhanh trên máy mới
1. Cài đặt **Ollama** và tải mô hình:
   ```powershell
   ollama pull qwen3:14b
   ollama pull gemma3:4b
   ollama pull bge-m3
   ```
2. Tạo môi trường ảo Python 3.12 và cài thư viện từ `requirements.txt`:
   ```powershell
   python -m venv venv
   .\venv\Scripts\pip install -r requirements.txt
   ```
3. Sao chép `.env.example` thành `.env`, khởi động cổng bằng `start-dla-ai.bat` (hoặc `DLA AI.exe`), sau đó chạy `train-bieu-mau.bat` để khởi tạo phân quyền, bộ xem trước và đồng bộ toàn bộ 102 biểu mẫu.
