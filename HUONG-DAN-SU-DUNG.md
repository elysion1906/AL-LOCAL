# HƯỚNG DẪN VẬN HÀNH & SỬ DỤNG CỔNG DLA AI
**Trường Đại học Kinh tế Công nghiệp Long An (DLA)**  
Hệ thống Local AI nội bộ vận hành hoàn toàn trên máy chủ cục bộ (GPU NVIDIA RTX 5060 Ti 16GB), bảo mật tuyệt đối dữ liệu của Trường.

---

## 1. Thành phần hệ thống đã cài đặt

| Thành phần | Chi tiết | Vai trò |
| --- | --- | --- |
| **Ollama** | Dịch vụ chạy nền tại `http://127.0.0.1:11434` | Động cơ chạy mô hình AI cục bộ trên GPU |
| **Mô hình Qwen3 14B** | `qwen3:14b` (9.3 GB) | Mô hình chính cho tiếng Việt hành chính, soạn thảo, phân tích & quản lý |
| **Mô hình Gemma 3 4B** | `gemma3:4b` (3.4 GB) | Mô hình siêu nhẹ, tốc độ cao cho tác vụ nhanh (email, tóm tắt, dịch) |
| **Mô hình nhúng bge-m3** | `bge-m3` (1.2 GB) | Mô hình vector hóa tiếng Việt cho tìm kiếm Kho tri thức (RAG) chính xác |
| **Cổng DLA AI (Open WebUI)** | `E:\Al Local\venv` + dữ liệu tại `E:\Al Local\data\open-webui` | Giao diện web truy cập qua trình duyệt, quản lý tài khoản & phân quyền |

---

## 2. Cách khởi động & truy cập Cổng DLA AI

1. **Cách nhanh nhất (1 chạm):** Nhấp đúp ứng dụng **`DLA AI.exe`** ngay trên màn hình **Desktop** (hoặc tại `E:\Al Local\DLA AI.exe`).
   - Ứng dụng tự kiểm tra/khởi chạy ngầm Ollama + Cổng DLA AI (không hiện cửa sổ dòng lệnh đen), mở giao diện dạng phần mềm Desktop riêng biệt và thu gọn xuống **khay hệ thống** (góc dưới phải màn hình, có logo DLA).
   - Chuột phải vào biểu tượng DLA dưới khay hệ thống để: **Mở ứng dụng**, **Mở thư mục Biểu mẫu**, **Huấn luyện lại Biểu mẫu**, **Sao chép địa chỉ LAN**, hoặc **Thoát & Dừng Cổng DLA AI**.
2. *(Cách dự phòng)*: Nhấp đúp tệp **`E:\Al Local\start-dla-ai.bat`** nếu muốn xem trực tiếp log trên cửa sổ dòng lệnh.
3. Địa chỉ truy cập trình duyệt:
   - Trên chính máy này: **`http://localhost:8080`**
   - Từ máy tính khác trong mạng nội bộ (LAN) của Trường: **`http://172.16.31.41:8080`** *(cần mở cổng TCP `8080` trên Windows Firewall nếu muốn các phòng ban khác truy cập).*

---

## 3. Quản lý tài khoản & Phân quyền người dùng (RBAC)

### Tài khoản đăng nhập mặc định (dùng tên ngắn, không cần gõ `@dla.edu.vn`)
| Vai trò / Nhóm phân quyền | Tên đăng nhập | Mật khẩu |
| --- | --- | --- |
| **Quản trị viên (Admin)** — *Ban Giám hiệu & Lãnh đạo* | `admin` | `admin123` |
| **Ban Giám hiệu (Mẫu)** — *Ban Giám hiệu & Lãnh đạo* | `lanhdao` | `lanhdao123` |
| **Cán bộ Quản lý (Mẫu)** — *Cán bộ Quản lý & Phòng Ban* | `quanly` | `quanly123` |
| **Giảng viên DLA (Mẫu)** — *Giảng viên & Nhân viên* | `giangvien` | `giangvien123` |

*(Khuyến nghị: Khi triển khai chính thức, đổi mật khẩu trong mục Cài đặt tài khoản; nếu đổi mật khẩu `admin`, cập nhật lại dòng `DLA_ADMIN_PASSWORD` trong tệp `E:\Al Local\.env` để công cụ `train-bieu-mau.bat` hoạt động tự động).*

### Cơ chế duyệt tài khoản an toàn
- Cổng đã bật chế độ **`DEFAULT_USER_ROLE=pending`**: Khi cán bộ/giảng viên tự đăng ký tài khoản mới, tài khoản sẽ ở trạng thái **Chờ duyệt (Pending)** — chưa thể truy cập dữ liệu nội bộ cho đến khi Quản trị viên phê duyệt.
- **Cách duyệt & gán nhóm quyền:**
  1. Đăng nhập bằng tài khoản Admin -> nhấp vào ảnh đại diện góc dưới/trên -> chọn **Bảng quản trị (Admin Panel)** -> **Người dùng (Users)**.
  2. Chuyển vai trò tài khoản mới từ `Pending` sang `User` (hoặc `Admin`), hoặc bấm **Thêm người dùng** để tạo trực tiếp.
  3. Chuyển sang mục **Nhóm (Groups)** và thêm tài khoản vào 1 trong 3 nhóm đã thiết lập sẵn:

| Nhóm phân quyền | Đối tượng | Quyền hạn |
| --- | --- | --- |
| **Ban Giám hiệu & Lãnh đạo** | Hiệu trưởng, Phó Hiệu trưởng, Ban Lãnh đạo | Toàn quyền 5 trợ lý Management AI, xem & cập nhật cả 3 Kho tri thức |
| **Cán bộ Quản lý & Phòng Ban** | Trưởng/Phó Phòng, Khoa, Trung tâm | Dùng toàn bộ 5 trợ lý Management AI, soạn thảo, phân tích & cập nhật biểu mẫu/báo cáo |
| **Giảng viên & Nhân viên** | Giảng viên, chuyên viên | Dùng `DLA Soạn thảo Văn bản`, `DLA Tra cứu Quy định`, `DLA Trợ lý Nhanh`; chỉ đọc kho biểu mẫu & quy định (không sửa/xóa dữ liệu gốc) |

---

## 4. Cách đưa Biểu mẫu & Quy định vào thư mục để AI học (Training)

Hệ thống đã tạo sẵn 3 thư mục dữ liệu trực quan tại **`E:\Al Local\kho-du-lieu\`**:

```text
E:\Al Local\kho-du-lieu\
├── 01-bieu-mau-van-ban\    <-- Thả BIỂU MẪU văn bản chuẩn (.docx, .pdf, .xlsx, .txt, .md)
├── 02-quy-dinh-quy-che\    <-- Thả Quy định, Quy chế, Nội quy, Nghị định 30/2020/NĐ-CP
└── 03-bao-cao-tai-lieu\    <-- Thả Báo cáo mẫu, số liệu, tài liệu phục vụ phân tích
```

### Quy trình 3 bước để AI học biểu mẫu và thử soạn thảo:
1. **Bước 1:** Copy toàn bộ tệp biểu mẫu (`.docx`, `.pdf`, `.xlsx`, `.txt`, `.md`) vào thư mục **`E:\Al Local\kho-du-lieu\01-bieu-mau-van-ban\`**.  
   *(Nên đặt tên tệp rõ ràng theo loại văn bản, ví dụ: `Mau-To-trinh-DLA.docx`, `Mau-Cong-van-DLA.docx`, `Mau-Quyet-dinh-DLA.docx`).*
2. **Bước 2:** Nhấp đúp tệp **`E:\Al Local\train-bieu-mau.bat`**.  
   Hệ thống sẽ tự động:
   - Đọc nguyên vẹn bố cục bảng biểu (quốc hiệu, tiêu ngữ, chữ ký, bảng số liệu), tiêu đề và các trường cần điền.
   - Đẩy dữ liệu vào Kho tri thức **`DLA - Biểu mẫu văn bản`** trên cổng DLA AI.
   - Tự động cập nhật danh mục biểu mẫu vào trợ lý **`DLA Soạn thảo Văn bản`** để AI bám sát 100% đúng mẫu.
3. **Bước 3:** Mở trình duyệt vào **`http://localhost:8080`**, chọn trợ lý **`DLA Soạn thảo Văn bản`** và yêu cầu thử, ví dụ:
   > *"Liệt kê các biểu mẫu hiện có trong kho dữ liệu DLA."*  
   > *"Soạn cho tôi một Tờ trình theo đúng biểu mẫu `Mau-To-trinh-DLA` về việc xin chủ trương tổ chức Hội nghị Khoa học Sinh viên năm 2026..."*

*(Khi thêm, sửa hoặc xóa bất kỳ tệp nào trong `kho-du-lieu`, chỉ cần chạy lại `train-bieu-mau.bat` là hệ thống tự đồng bộ thông minh, không bị trùng lặp.)*

---

## 5. Bộ 4 Trợ lý DLA AI (Management AI) đã cài sẵn

Trên màn hình trò chuyện của Cổng DLA AI, chọn trợ lý phù hợp ở góc trên bên trái:

1. **`DLA Soạn thảo Văn bản (Xuất Word)`** *(Qwen3 14B — xuất trực tiếp `.docx`)*: Soạn Công văn, Tờ trình, Quyết định, Thông báo, Kế hoạch, Biên bản, Đơn từ và **xuất thẳng tệp Word đúng nguyên mẫu gốc DLA**.
2. **`DLA Tra cứu Quy định`** *(Qwen3 14B — gắn Quy định & Quy chế)*: Tra cứu điều khoản chính xác từ Quy chế `68/QĐ-DLA`, Nghị định `30/2020/NĐ-CP` có trích dẫn văn bản gốc, không bịa đặt.
3. **`DLA Phân tích & Báo cáo`** *(Qwen3 14B — gắn Tài liệu & Báo cáo)*: Tóm tắt tài liệu đính kèm, đối chiếu số liệu, tổng hợp báo cáo & lập bảng phân công kế hoạch.
4. **`DLA Trợ lý Nhanh (Gemma 3)`** *(Gemma 3 4B)*: Phản hồi siêu nhanh cho soạn email, sửa chính tả, tóm tắt đoạn ngắn và dịch thuật.

---

## 6. Mẹo hữu ích & Bảo trì

- **Đính kèm tệp trực tiếp khi chat:** Ngoài kho dữ liệu dùng chung, người dùng có thể bấm dấu **`+`** ở khung nhập để tải trực tiếp tệp Word/PDF/Excel riêng lẻ lên nhờ AI phân tích ngay lập tức.
- **Xuất văn bản sang file Word (`.docx`) chuẩn thể thức A4:** Nếu muốn xuất nhanh một văn bản Markdown (`.md`) sang `.docx` chuẩn Times New Roman 13pt và căn lề Nghị định 30/2020/NĐ-CP, chạy lệnh:
  ```powershell
  "E:\Al Local\venv\Scripts\python.exe" "E:\Al Local\scripts\xuat_word.py" duong_dan_file.md
  ```
- **Sao lưu dữ liệu:** Toàn bộ tài khoản, lịch sử trò chuyện, kho tri thức và biểu mẫu nằm gọn trong hai thư mục `E:\Al Local\data` và `E:\Al Local\kho-du-lieu`. Chỉ cần sao lưu 2 thư mục này định kỳ.
