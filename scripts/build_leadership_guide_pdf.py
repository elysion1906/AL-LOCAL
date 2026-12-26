"""
Tạo bộ Tài liệu Hướng dẫn Sử dụng & Quản trị Hệ thống DLA AI dạng PDF trang trọng cho Lãnh đạo
Trường Đại học Kinh tế Công nghiệp Long An (DLA).
Xuất trực tiếp tại: E:\Al Local\TAI-LIEU-HUONG-DAN-DLA-AI.pdf
"""

from pathlib import Path
import base64
import subprocess
import sys

BASE_DIR = Path(r"E:\Al Local")
ASSETS_DIR = BASE_DIR / "data" / "guide_assets"
LOGO_PATH = BASE_DIR / "data" / "dla-logo.png"
HTML_OUT = ASSETS_DIR / "huong_dan_dla_ai.html"
PDF_OUT = BASE_DIR / "TAI-LIEU-HUONG-DAN-DLA-AI.pdf"
EDGE_EXE = Path(r"C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe")
if not EDGE_EXE.exists():
    EDGE_EXE = Path(r"C:\Program Files\Microsoft\Edge\Application\msedge.exe")


def img_data_uri(path: Path) -> str:
    data = path.read_bytes()
    b64 = base64.b64encode(data).decode("ascii")
    return f"data:image/png;base64,{b64}"


def build_html() -> str:
    logo_uri = img_data_uri(LOGO_PATH)
    s_login = img_data_uri(ASSETS_DIR / "01_login.png")
    s_home = img_data_uri(ASSETS_DIR / "02_home.png")
    s_step1 = img_data_uri(ASSETS_DIR / "03_step1_preview.png")
    s_step2 = img_data_uri(ASSETS_DIR / "04_step2_export.png")
    s_gallery = img_data_uri(ASSETS_DIR / "05_gallery.png")
    s_viewer = img_data_uri(ASSETS_DIR / "06_viewer.png")
    o_ttr = img_data_uri(ASSETS_DIR / "out_totrinh.png")
    o_don = img_data_uri(ASSETS_DIR / "out_donnghiphep.png")
    o_nd30 = img_data_uri(ASSETS_DIR / "out_nd30.png")

    return rf"""<!DOCTYPE html>
<html lang="vi">
<head>
  <meta charset="UTF-8" />
  <title>Tài liệu Hướng dẫn Sử dụng & Quản trị Hệ thống DLA AI</title>
  <style>
    @page {{
      size: A4;
      margin: 15mm 14mm 16mm 14mm;
      @bottom-left {{
        content: "Trường Đại học Kinh tế Công nghiệp Long An (DLA) — Tài liệu Hướng dẫn Hệ thống DLA AI";
        font-family: "Segoe UI", Arial, sans-serif;
        font-size: 8.5pt;
        color: #64748b;
      }}
      @bottom-right {{
        content: "Trang " counter(page) " / " counter(pages);
        font-family: "Segoe UI", Arial, sans-serif;
        font-size: 8.5pt;
        font-weight: 600;
        color: #0b4f8c;
      }}
    }}
    @page :first {{
      margin: 0;
      @bottom-left {{ content: none; }}
      @bottom-right {{ content: none; }}
    }}

    * {{ box-sizing: border-box; margin: 0; padding: 0; }}
    body {{
      font-family: "Segoe UI", Arial, sans-serif;
      font-size: 10pt;
      line-height: 1.5;
      color: #1e293b;
      background: #fff;
      -webkit-print-color-adjust: exact;
      print-color-adjust: exact;
    }}

    /* === COVER PAGE === */
    .cover {{
      width: 100%;
      height: 297mm;
      position: relative;
      display: flex;
      flex-direction: column;
      justify-content: space-between;
      background: linear-gradient(160deg, #073663 0%, #0b4f8c 52%, #1368b4 100%);
      color: #fff;
      padding: 20mm 18mm 18mm 18mm;
      page-break-after: always;
      overflow: hidden;
    }}
    .cover::before {{
      content: "";
      position: absolute;
      right: -55mm;
      top: -55mm;
      width: 145mm;
      height: 145mm;
      border-radius: 50%;
      background: rgba(250, 204, 21, 0.12);
    }}
    .cover::after {{
      content: "";
      position: absolute;
      left: -40mm;
      bottom: -45mm;
      width: 120mm;
      height: 120mm;
      border-radius: 50%;
      background: rgba(255, 255, 255, 0.06);
    }}
    .cover-top {{
      text-align: center;
      position: relative;
      z-index: 2;
      border-bottom: 1.5px solid rgba(255,255,255,0.28);
      padding-bottom: 8mm;
    }}
    .cover-org-sub {{
      font-size: 10.5pt;
      letter-spacing: 1.4px;
      text-transform: uppercase;
      color: #dbeafe;
      font-weight: 600;
    }}
    .cover-org {{
      font-size: 14pt;
      font-weight: 800;
      letter-spacing: 0.6px;
      margin-top: 3px;
      color: #fff;
    }}
    .cover-center {{
      text-align: center;
      position: relative;
      z-index: 2;
      margin: auto 0;
    }}
    .cover-logo-wrap {{
      width: 44mm;
      height: 44mm;
      margin: 0 auto 10mm auto;
      border-radius: 50%;
      background: #fff;
      padding: 3.5mm;
      box-shadow: 0 10px 30px rgba(0, 0, 0, 0.28);
      display: flex;
      align-items: center;
      justify-content: center;
    }}
    .cover-logo-wrap img {{
      width: 100%;
      height: 100%;
      object-fit: contain;
    }}
    .cover-badge {{
      display: inline-block;
      background: #facc15;
      color: #0f172a;
      font-weight: 800;
      font-size: 9.5pt;
      letter-spacing: 1px;
      padding: 4px 14px;
      border-radius: 999px;
      text-transform: uppercase;
      margin-bottom: 6mm;
    }}
    .cover-title {{
      font-size: 25pt;
      font-weight: 800;
      line-height: 1.25;
      margin-bottom: 5mm;
      color: #fff;
    }}
    .cover-subtitle {{
      font-size: 12pt;
      line-height: 1.55;
      color: #e0f2fe;
      max-width: 158mm;
      margin: 0 auto 10mm auto;
    }}
    .cover-highlights {{
      display: grid;
      grid-template-columns: repeat(3, 1fr);
      gap: 4.5mm;
      text-align: left;
      margin-top: 4mm;
    }}
    .cover-card {{
      background: rgba(255,255,255,0.12);
      border: 1px solid rgba(255,255,255,0.22);
      border-radius: 10px;
      padding: 4.5mm;
    }}
    .cover-card b {{
      display: block;
      color: #fde047;
      font-size: 10pt;
      margin-bottom: 2px;
    }}
    .cover-card span {{
      font-size: 8.8pt;
      color: #f1f5f9;
      line-height: 1.4;
      display: block;
    }}
    .cover-footer {{
      position: relative;
      z-index: 2;
      border-top: 1px solid rgba(255,255,255,0.25);
      padding-top: 5mm;
      display: flex;
      justify-content: space-between;
      font-size: 9.2pt;
      color: #dbeafe;
    }}

    /* === SECTION TYPOGRAPHY === */
    .page-break {{ page-break-before: always; }}
    .section-header {{
      display: flex;
      align-items: center;
      gap: 9px;
      border-bottom: 2.5px solid #0b4f8c;
      padding-bottom: 5px;
      margin: 0 0 11px 0;
    }}
    .section-num {{
      background: #0b4f8c;
      color: #fff;
      font-weight: 800;
      font-size: 10pt;
      padding: 3px 10px;
      border-radius: 6px;
      letter-spacing: 0.4px;
      white-space: nowrap;
      flex-shrink: 0;
    }}
    h2 {{
      font-size: 13.2pt;
      color: #0b4f8c;
      font-weight: 800;
      text-transform: uppercase;
      letter-spacing: 0.2px;
    }}
    h3 {{
      font-size: 11pt;
      color: #0f3c68;
      font-weight: 700;
      margin: 11px 0 5px 0;
    }}
    p {{ margin-bottom: 6px; text-align: justify; }}
    ul, ol {{ margin: 4px 0 8px 18px; }}
    li {{ margin-bottom: 3.5px; }}
    code {{
      font-family: Consolas, "Courier New", monospace;
      font-size: 8.8pt;
      background: #f1f5f9;
      color: #0f172a;
      padding: 1px 5px;
      border-radius: 4px;
      border: 1px solid #e2e8f0;
    }}

    /* === CARDS & CALLOUTS === */
    .kpi-grid {{
      display: grid;
      grid-template-columns: repeat(4, 1fr);
      gap: 8px;
      margin: 8px 0 12px 0;
    }}
    .kpi {{
      background: #f8fafc;
      border: 1px solid #cbd5e1;
      border-top: 3.5px solid #0b4f8c;
      border-radius: 8px;
      padding: 8px 10px;
      text-align: center;
    }}
    .kpi .val {{ font-size: 15pt; font-weight: 800; color: #0b4f8c; line-height: 1.15; }}
    .kpi .lbl {{ font-size: 8.2pt; color: #475569; margin-top: 2px; font-weight: 600; }}

    .callout {{
      background: #eff6ff;
      border-left: 4px solid #0b4f8c;
      border-radius: 0 8px 8px 0;
      padding: 8px 12px;
      margin: 8px 0 10px 0;
      font-size: 9.4pt;
    }}
    .callout.warn {{
      background: #fefce8;
      border-left-color: #eab308;
    }}
    .callout.ok {{
      background: #f0fdf4;
      border-left-color: #16a34a;
    }}
    .callout b {{ color: #0f172a; }}

    /* === TABLES === */
    table {{
      width: 100%;
      border-collapse: collapse;
      margin: 5px 0 9px 0;
      font-size: 8.6pt;
    }}
    th {{
      background: #0b4f8c;
      color: #fff;
      font-weight: 700;
      text-align: left;
      padding: 5px 7px;
      border: 1px solid #0b4f8c;
    }}
    td {{
      padding: 4.5px 7px;
      border: 1px solid #cbd5e1;
      vertical-align: top;
    }}
    tr:nth-child(even) td {{ background: #f8fafc; }}

    /* === FOLDER TREE === */
    .tree-box {{
      background: #0f172a;
      color: #e2e8f0;
      font-family: Consolas, "Courier New", monospace;
      font-size: 8.4pt;
      line-height: 1.5;
      padding: 11px 14px;
      border-radius: 9px;
      margin: 6px 0 11px 0;
      white-space: pre;
      border-left: 4px solid #facc15;
    }}
    .tree-box .dir {{ color: #7dd3fc; font-weight: 700; }}
    .tree-box .exe {{ color: #fde047; font-weight: 700; }}
    .tree-box .cmt {{ color: #94a3b8; }}

    /* === SCREENSHOT FIGURES === */
    .fig {{
      border: 1px solid #cbd5e1;
      border-radius: 9px;
      overflow: hidden;
      background: #fff;
      box-shadow: 0 3px 10px rgba(15, 23, 42, 0.08);
      margin: 7px 0 10px 0;
      page-break-inside: avoid;
    }}
    .fig img {{
      width: 100%;
      height: auto;
      display: block;
      border-bottom: 1px solid #e2e8f0;
    }}
    .fig.compact img {{
      max-height: 95mm;
      object-fit: contain;
      background: #fff;
    }}
    .page1-tight .kpi-grid {{ margin: 5px 0 7px 0; }}
    .page1-tight .kpi {{ padding: 5px 6px; }}
    .page1-tight .kpi .val {{ font-size: 13pt; }}
    .page1-tight h3 {{ margin: 6px 0 3px 0; font-size: 10.4pt; }}
    .page1-tight table {{ margin: 3px 0 6px 0; font-size: 8.2pt; }}
    .page1-tight th {{ padding: 4px 6px; }}
    .page1-tight td {{ padding: 3.5px 6px; }}
    .page1-tight .fig {{ margin: 4px 0 0 0; }}
    .page1-tight .fig.mini img {{ max-height: 41mm; }}
    .page1-tight .fig-cap {{ padding: 4px 7px; font-size: 8pt; }}
    .fig.mini img {{
      max-height: 54mm;
      object-fit: contain;
      background: #fff;
    }}
    .fig-cap {{
      background: #f8fafc;
      padding: 5.5px 10px;
      font-size: 8.6pt;
      color: #334155;
      text-align: center;
    }}
    .fig-cap b {{ color: #0b4f8c; }}

    .two-col {{
      display: grid;
      grid-template-columns: 1fr 1fr;
      gap: 10px;
      align-items: start;
      page-break-inside: avoid;
    }}
    .three-col {{
      display: grid;
      grid-template-columns: repeat(3, 1fr);
      gap: 9px;
      align-items: start;
      page-break-inside: avoid;
    }}

    /* === STEP BADGES === */
    .step-row {{
      display: flex;
      gap: 10px;
      margin: 6px 0 8px 0;
      align-items: flex-start;
    }}
    .step-badge {{
      flex-shrink: 0;
      width: 24px;
      height: 24px;
      border-radius: 50%;
      background: #0b4f8c;
      color: #fff;
      font-weight: 800;
      font-size: 10pt;
      display: flex;
      align-items: center;
      justify-content: center;
      margin-top: 1px;
    }}
    .flow-bar {{
      display: grid;
      grid-template-columns: 1fr 22px 1fr 22px 1fr 22px 1fr;
      align-items: center;
      gap: 4px;
      margin: 8px 0 11px 0;
    }}
    .flow-node {{
      background: #eff6ff;
      border: 1.5px solid #93c5fd;
      border-radius: 8px;
      padding: 7px 6px;
      text-align: center;
      font-size: 8.4pt;
    }}
    .flow-node b {{ display: block; color: #0b4f8c; font-size: 8.8pt; margin-bottom: 2px; }}
    .flow-arrow {{ text-align: center; font-weight: 800; color: #0b4f8c; font-size: 12pt; }}

    .doc-card {{
      border: 1px solid #cbd5e1;
      border-radius: 8px;
      overflow: hidden;
      background: #fff;
      box-shadow: 0 3px 10px rgba(15, 23, 42, 0.08);
    }}
    .doc-card-head {{
      background: #0b4f8c;
      color: #fff;
      font-size: 8.6pt;
      font-weight: 700;
      padding: 5px 8px;
      text-align: center;
    }}
    .doc-card img {{
      width: 100%;
      height: auto;
      display: block;
    }}
    .doc-card-foot {{
      background: #f8fafc;
      padding: 5px 7px;
      font-size: 8pt;
      color: #475569;
      border-top: 1px solid #e2e8f0;
      text-align: center;
    }}
  </style>
</head>
<body>

  <!-- ==================== TRANG 1: BÌA ==================== -->
  <section class="cover">
    <div class="cover-top">
      <div class="cover-org-sub">Bộ Giáo dục và Đào tạo</div>
      <div class="cover-org">TRƯỜNG ĐẠI HỌC KINH TẾ CÔNG NGHIỆP LONG AN (DLA)</div>
    </div>

    <div class="cover-center">
      <div class="cover-logo-wrap">
        <img src="{logo_uri}" alt="Logo DLA" />
      </div>
      <div class="cover-badge">Tài liệu dành cho Ban Giám hiệu & Cán bộ Quản lý</div>
      <div class="cover-title">HƯỚNG DẪN SỬ DỤNG &amp; QUẢN TRỊ<br/>HỆ THỐNG TRÍ TUỆ NHÂN TẠO NỘI BỘ<br/>DLA AI</div>
      <div class="cover-subtitle">
        Cổng Soạn thảo Văn bản Hành chính — Xem trước Biểu mẫu trực quan<br/>
        Xuất tệp Microsoft Word (.docx) chuẩn mẫu Trường DLA &amp; <span style="white-space:nowrap">Nghị định 30/2020/NĐ-CP</span>
      </div>

      <div class="cover-highlights">
        <div class="cover-card">
          <b>🔒 100% Bảo mật Nội bộ</b>
          <span>Vận hành hoàn toàn trên máy chủ nội bộ (Local AI + GPU RTX 5060 Ti 16GB), không gửi dữ liệu ra Internet.</span>
        </div>
        <div class="cover-card">
          <b>📄 102 Biểu mẫu Chuẩn DLA</b>
          <span>Khóa định dạng XML trực tiếp trên phôi Word gốc, có xem trước từng trang và xác nhận 2 bước trước khi xuất.</span>
        </div>
        <div class="cover-card">
          <b>⚖️ Chuẩn Nghị định 30</b>
          <span>Tự động hỏi xác nhận và dựng tệp Word chuẩn Phụ lục I – NĐ 30/2020/NĐ-CP khi chưa có biểu mẫu riêng.</span>
        </div>
      </div>
    </div>

    <div class="cover-footer">
      <span>Phiên bản hệ thống: <b>DLA AI V4.0</b> (100% Tiếng Việt)</span>
      <span>Thư mục triển khai: <b>E:\Al Local</b></span>
      <span>Tây Ninh, Tháng 12/2026</span>
    </div>
  </section>

  <!-- ==================== TRANG 2: TỔNG QUAN & TRUY CẬP ==================== -->
  <section class="page1-tight">
    <div class="section-header">
      <span class="section-num">PHẦN 1</span>
      <h2>Tổng quan hệ thống, Truy cập &amp; Phân quyền</h2>
    </div>

    <p>
      <b>Cổng DLA AI</b> là hệ thống trợ lý trí tuệ nhân tạo vận hành hoàn toàn nội bộ tại
      <b>Trường Đại học Kinh tế Công nghiệp Long An</b>, được xây dựng trên nền tảng mô hình ngôn ngữ lớn nội bộ
      (<b>Qwen3 14B</b> xử lý tiếng Việt hành chính chuyên sâu, kết hợp <b>BGE-M3</b> tra cứu ngữ nghĩa) chạy trực tiếp
      trên Windows với tăng tốc GPU (<b>NVIDIA GeForce RTX 5060 Ti 16GB</b>, không cần Docker).
    </p>

    <div class="kpi-grid">
      <div class="kpi"><div class="val">102</div><div class="lbl">Biểu mẫu .docx DLA<br/>đã huấn luyện &amp; xem trước</div></div>
      <div class="kpi"><div class="val">6 Nhóm</div><div class="lbl">Nghiệp vụ chuẩn hóa<br/>Hành chính – Đào tạo – NCKH</div></div>
      <div class="kpi"><div class="val">2 Bước</div><div class="lbl">Xem trước mẫu &amp; Xác nhận<br/>trước khi xuất file Word</div></div>
      <div class="kpi"><div class="val">100%</div><div class="lbl">Tiếng Việt &amp; Nội bộ<br/>An toàn dữ liệu Nhà trường</div></div>
    </div>

    <h3>1.1. Cách khởi động và địa chỉ truy cập</h3>
    <table>
      <thead>
        <tr><th style="width:28%">Phương thức truy cập</th><th style="width:42%">Đường dẫn / Địa chỉ</th><th style="width:30%">Ghi chú sử dụng</th></tr>
      </thead>
      <tbody>
        <tr>
          <td><b>Ứng dụng Desktop (Khuyên dùng)</b></td>
          <td>Nhấp đúp <code>DLA AI.exe</code> ngoài màn hình Desktop<br/>(hoặc <code>E:\Al Local\DLA AI.exe</code>)</td>
          <td>Tự khởi động dịch vụ ngầm, mở cửa sổ riêng mang logo DLA và đặt biểu tượng gọn dưới khay hệ thống.</td>
        </tr>
        <tr>
          <td><b>Trình duyệt trên máy chủ</b></td>
          <td><code>http://localhost:8080</code></td>
          <td>Truy cập trực tiếp bằng Microsoft Edge hoặc Google Chrome.</td>
        </tr>
        <tr>
          <td><b>Truy cập từ máy tính trong mạng LAN</b></td>
          <td><code>http://172.16.31.41:8080</code></td>
          <td>Cán bộ, giảng viên kết nối chung mạng nội bộ Trường có thể dùng trực tiếp không cần cài đặt.</td>
        </tr>
        <tr>
          <td><b>Kho Biểu Mẫu trực quan (102 mẫu)</b></td>
          <td><code>http://localhost:8080/static/template_previews/index.html</code></td>
          <td>Tìm kiếm, lọc 6 nhóm nghiệp vụ và xem trước trực tiếp từng trang của mọi biểu mẫu gốc DLA.</td>
        </tr>
      </tbody>
    </table>

    <h3>1.2. Tài khoản đăng nhập nhanh &amp; 3 Nhóm phân quyền (RBAC)</h3>
    <p>Hệ thống đã cấu hình đăng nhập bằng <b>tên ngắn gọn</b> (không cần nhập đuôi <code>@dla.edu.vn</code>):</p>
    <table>
      <thead>
        <tr><th style="width:16%">Tên đăng nhập</th><th style="width:16%">Mật khẩu</th><th style="width:28%">Nhóm phân quyền</th><th style="width:40%">Phạm vi quyền hạn</th></tr>
      </thead>
      <tbody>
        <tr><td><code>admin</code></td><td><code>admin123</code></td><td>Quản trị viên (Ban Giám hiệu)</td><td>Toàn quyền quản trị hệ thống, duyệt tài khoản mới, cấu hình kho dữ liệu và soạn thảo văn bản.</td></tr>
        <tr><td><code>lanhdao</code></td><td><code>lanhdao123</code></td><td>Ban Giám hiệu &amp; Lãnh đạo</td><td>Sử dụng đầy đủ chức năng xem mẫu, soạn thảo &amp; xuất file Word, quản lý kho tri thức.</td></tr>
        <tr><td><code>quanly</code></td><td><code>quanly123</code></td><td>Cán bộ Quản lý &amp; Phòng Ban</td><td>Trưởng/Phó phòng, Khoa, Trung tâm: soạn thảo văn bản, xem trước và đề xuất cập nhật biểu mẫu.</td></tr>
        <tr><td><code>giangvien</code></td><td><code>giangvien123</code></td><td>Giảng viên &amp; Nhân viên</td><td>Sử dụng soạn thảo đơn từ, biểu mẫu theo quy định (không chỉnh sửa kho dữ liệu gốc).</td></tr>
      </tbody>
    </table>

    <div class="two-col">
      <div class="fig mini">
        <img src="{s_login}" alt="Màn hình đăng nhập DLA AI" />
        <div class="fig-cap"><b>Hình 1:</b> Màn hình đăng nhập Cổng DLA AI mang logo chính thức của Trường (hỗ trợ tên đăng nhập ngắn gọn).</div>
      </div>
      <div class="fig mini">
        <img src="{s_home}" alt="Giao diện chính DLA AI" />
        <div class="fig-cap"><b>Hình 2:</b> Giao diện chính tinh gọn — hiển thị duy nhất trợ lý <b>DLA Soạn thảo Văn bản (Xuất Word)</b> và 4 gợi ý nhanh.</div>
      </div>
    </div>
  </section>

  <!-- ==================== TRANG 3: CẤU TRÚC THƯ MỤC & LƯU TRỮ ==================== -->
  <section class="page-break">
    <div class="section-header">
      <span class="section-num">PHẦN 2</span>
      <h2>Đường dẫn Thư mục &amp; Quy cách Lưu trữ Dữ liệu</h2>
    </div>

    <p>
      Toàn bộ mã nguồn, kho biểu mẫu gốc, cơ sở dữ liệu và tệp Word xuất ra được tổ chức tập trung, khoa học
      trong duy nhất một thư mục gốc tại ổ đĩa dữ liệu <code>E:\Al Local\</code> để thuận tiện sao lưu, bàn giao và cập nhật lâu dài.
    </p>

    <h3>2.1. Sơ đồ cây thư mục tổng thể tại <code>E:\Al Local\</code></h3>
    <div class="tree-box"><span class="dir">E:\Al Local\</span>
├── <span class="exe">DLA AI.exe</span>                  <span class="cmt"># Ứng dụng Desktop khởi động 1 cú nhấp (đã copy bản sao ra Desktop)</span>
├── <span class="exe">train-bieu-mau.bat</span>          <span class="cmt"># Nhấp đúp để tự động huấn luyện &amp; tạo ảnh xem trước khi thêm mẫu mới</span>
├── <span class="exe">start-dla-ai.bat</span>            <span class="cmt"># Tệp khởi động dịch vụ thủ công (dự phòng cho kỹ thuật viên)</span>
├── TAI-LIEU-HUONG-DAN-DLA-AI.pdf <span class="cmt"># Bộ tài liệu hướng dẫn sử dụng này</span>
├── <span class="dir">kho-du-lieu\</span>                <span class="cmt"># KHO DỮ LIỆU ĐẦU VÀO (Nơi cán bộ quản trị bỏ/cập nhật biểu mẫu)</span>
│   ├── <span class="dir">01-bieu-mau-van-ban\</span>    <span class="cmt"># [Đang huấn luyện] 102 mẫu .docx hiện hành phân theo 6 nhóm nghiệp vụ</span>
│   │   ├── 01_HANH_CHINH_TONG_HOP\   <span class="cmt"># 31 mẫu (Tờ trình, Công văn, Quyết định, Thông báo, Biên bản, Thư mời...)</span>
│   │   ├── 02_NHAN_SU\               <span class="cmt"># 18 mẫu (Đơn nghỉ phép, Đơn đăng ký lịch, Quyết định nhân sự...)</span>
│   │   ├── 03_THI_DUA_KHEN_THUONG\   <span class="cmt"># 08 mẫu (Giấy khen, Quyết định &amp; Tờ trình khen thưởng)</span>
│   │   ├── 04_DAO_TAO\               <span class="cmt"># 03 mẫu (Biên bản đào tạo, Quy chế, Thanh tra &amp; Bảo vệ)</span>
│   │   ├── 05_NGHIEN_CUU_KHOA_HOC\   <span class="cmt"># 24 mẫu (Đăng ký, Giám sát, Phê duyệt &amp; Tổng kết đề tài GV/SV)</span>
│   │   └── 06_CONG_TAC_SINH_VIEN\    <span class="cmt"># 18 mẫu (Đơn xác nhận, Khen thưởng sinh viên, Thẻ sinh viên)</span>
│   ├── <span class="dir">02-quy-dinh-quy-che\</span>    <span class="cmt"># 03 văn bản (Nghị định 30/2020/NĐ-CP, QĐ 68 Quy chế ĐT, HD Tờ trình)</span>
│   ├── <span class="dir">03-bao-cao-tai-lieu\</span>    <span class="cmt"># 02 tài liệu báo cáo mẫu</span>
│   └── <span class="dir">99-luu-tru-va-tai-nguyen\</span> <span class="cmt"># 119 tệp mẫu cũ 2019/2023, logo, font, file .doc gốc (KHÔNG nạp vào AI)</span>
├── <span class="dir">van-ban-da-soan\</span>            <span class="cmt"># KHO LƯU BẢN SAO TỆP WORD (.docx) ĐÃ XUẤT (tự đặt tên kèm ngày giờ)</span>
├── <span class="dir">scripts\</span>                    <span class="cmt"># Mã nguồn động cơ khóa XML V3, bộ lọc 2 bước, xuất NĐ 30 &amp; đồng bộ</span>
├── <span class="dir">data\</span>                       <span class="cmt"># Cơ sở dữ liệu người dùng Open WebUI, log đồng bộ &amp; chỉ mục mẫu</span>
└── <span class="dir">venv\</span>                       <span class="cmt"># Môi trường Python 3.12 độc lập &amp; thư mục static phục vụ trình xem trước</span></div>

    <h3>2.2. Quy tắc phân loại và lưu trữ bên trong <code>kho-du-lieu\</code></h3>
    <table>
      <thead>
        <tr><th style="width:27%">Thư mục con</th><th style="width:13%">Số tệp</th><th style="width:18%">Trạng thái AI</th><th style="width:42%">Quy cách lưu trữ &amp; Mục đích sử dụng</th></tr>
      </thead>
      <tbody>
        <tr>
          <td><code>01-bieu-mau-van-ban\</code></td>
          <td><b>102</b> <code>.docx</code><br/>(6 nhóm)</td>
          <td><b>Đọc trực tiếp &amp; xem trước</b></td>
          <td>Chứa toàn bộ biểu mẫu đang có hiệu lực. Mỗi nhóm nghiệp vụ là 1 thư mục con (có thể chia thêm thư mục loại văn bản như <code>Cong_van</code>, <code>To trinh _ ke hoach</code>, <code>Don_nghi_phep</code>...).</td>
        </tr>
        <tr>
          <td><code>02-quy-dinh-quy-che\</code></td>
          <td><b>03</b> tệp</td>
          <td><b>Đã nạp kho tri thức</b></td>
          <td>Lưu <i>Nghị định 30/2020/NĐ-CP</i>, <i>Quyết định 68/QĐ-DLA</i> và <i>Hướng dẫn Email – Tờ trình nội bộ DLA</i> làm căn cứ đối chiếu thể thức.</td>
        </tr>
        <tr>
          <td><code>03-bao-cao-tai-lieu\</code></td>
          <td><b>02</b> tệp</td>
          <td><b>Đã nạp kho tri thức</b></td>
          <td>Lưu mẫu báo cáo tóm tắt tham dự hội thảo và báo cáo kế hoạch công tác tháng.</td>
        </tr>
        <tr>
          <td><code>99-luu-tru-va-tai-nguyen\</code></td>
          <td><b>119</b> tệp</td>
          <td><b>Tách riêng (không nạp AI)</b></td>
          <td>Lưu các mẫu cũ từ năm 2019–2023 (<code>09_LUU TRU</code>), bộ phông chữ, logo và bản dự phòng <code>.doc</code>/<code>.xls</code> cũ nhằm tránh AI lấy nhầm biểu mẫu hết hiệu lực.</td>
        </tr>
      </tbody>
    </table>

    <div class="callout ok">
      <b>📁 Lưu trữ tự động sản phẩm đầu ra:</b> Mọi văn bản Word (<code>.docx</code>) sau khi soạn thảo đều được hệ thống
      <b>vừa hiển thị nút tải trực tiếp trong khung chat</b>, vừa <b>tự động lưu 01 bản sao dự phòng kèm dấu thời gian</b> tại
      <code>E:\Al Local\van-ban-da-soan\</code> (ví dụ: <code>To_trinh_xin_chu_truong_Cong_DLA_AI_2027_20261226_113619.docx</code>).
      Người dùng có thể bấm chuột phải vào biểu tượng logo DLA dưới khay hệ thống Windows → chọn <b>"Mở thư mục Văn bản đã xuất (Word)"</b> để truy cập ngay.
    </div>
  </section>

  <!-- ==================== TRANG 4: QUY TRÌNH SỬ DỤNG 2 BƯỚC ==================== -->
  <section class="page-break">
    <div class="section-header">
      <span class="section-num">PHẦN 3</span>
      <h2>Hướng dẫn Sử dụng Quy trình Soạn thảo 2 Bước (Có Xem trước)</h2>
    </div>

    <p>
      Để đảm bảo tuyệt đối <b>đúng biểu mẫu trước khi soạn</b> và không bao giờ xuất nhầm mẫu, Cổng DLA AI vận hành theo
      <b>quy trình tương tác 2 bước bắt buộc</b> hoàn toàn bằng tiếng Việt:
    </p>

    <div class="flow-bar">
      <div class="flow-node"><b>1. Nhập yêu cầu</b>Mô tả văn bản cần soạn bằng tiếng Việt tự nhiên</div>
      <div class="flow-arrow">➜</div>
      <div class="flow-node"><b>2. Chọn &amp; Xem trước</b>AI gợi ý mẫu phù hợp + hiện ảnh xem trước ngay</div>
      <div class="flow-arrow">➜</div>
      <div class="flow-node"><b>3. Xác nhận mẫu</b>Nhắn <code>Xác nhận</code>, số <code>1</code>/<code>2</code> hoặc <code>NĐ 30</code></div>
      <div class="flow-arrow">➜</div>
      <div class="flow-node"><b>4. Tải file Word</b>Nhận tệp <code>.docx</code> chuẩn 100% bố cục gốc</div>
    </div>

    <h3>3.1. Bước 1 — Nhập yêu cầu, chọn và xem trước biểu mẫu trực tiếp trong khung chat</h3>
    <div class="step-row">
      <div class="step-badge">1</div>
      <div>
        Mở cuộc trò chuyện mới trên <code>http://localhost:8080</code> và nhập yêu cầu soạn thảo (ví dụ:
        <i>"Soạn Tờ trình xin chủ trương Hiệu trưởng cho Phòng CNTT triển khai Cổng DLA AI trong tháng 01/2027"</i>).
        Trong chưa tới <b>01 giây</b>, hệ thống liệt kê các mẫu đúng loại văn bản (không gợi ý chéo loại) kèm
        <b>ảnh xem trước trang đầu ngay trong khung chat</b> và đường dẫn <b>Xem toàn trang trên giao diện</b>.
      </div>
    </div>

    <div class="fig">
      <img src="{s_step1}" alt="Bước 1 chọn và xem trước mẫu trong chat" />
      <div class="fig-cap"><b>Hình 3:</b> Giao diện Bước 1 trong khung chat — hiển thị danh sách mẫu Tờ trình phù hợp, nút xem toàn trang và hình xem trước trực tiếp Mẫu số 1.</div>
    </div>

    <div class="callout">
      <b>💡 Các thao tác linh hoạt ở Bước 1 trước khi chốt soạn thảo:</b>
      <ul>
        <li>Nhắn <code>Xem 2</code> (hoặc <code>Xem 3</code>) để chuyển ảnh xem trước sang mẫu số 2 / số 3 ngay trong khung chat.</li>
        <li>Bấm <b>👁️ Xem toàn trang trên giao diện</b> để mở cửa sổ xem rõ từng trang mẫu gốc (kích thước lớn A4).</li>
        <li>Nhắn <code>Xác nhận</code> (hoặc gõ số <code>1</code>, <code>2</code>, <code>3</code>...) để chốt mẫu áp dụng và bắt đầu soạn thảo.</li>
        <li>Nhắn <code>NĐ 30</code> nếu muốn chuyển sang soạn mới theo chuẩn Nghị định 30/2020/NĐ-CP của Trường.</li>
      </ul>
    </div>
  </section>

  <!-- ==================== TRANG 5: XÁC NHẬN, TẢI FILE & XEM TOÀN TRANG ==================== -->
  <section class="page-break">
    <h3>3.2. Xem toàn trang mẫu gốc &amp; Bước 2 — Xác nhận xuất tệp Word (<code>.docx</code>)</h3>
    <p>
      Khi bấm vào liên kết <b>"👁️ Xem toàn trang trên giao diện"</b>, trình xem trước hiển thị sắc nét toàn bộ các trang của
      biểu mẫu gốc (không lỗi hiển thị PDF), đi kèm các nút <b>Chọn áp dụng mẫu này</b>, <b>Mở bản PDF</b> và <b>Tải phôi Word</b>.
    </p>

    <div class="fig compact">
      <img src="{s_viewer}" alt="Trình xem trước toàn trang biểu mẫu gốc" />
      <div class="fig-cap"><b>Hình 4:</b> Trình xem trước toàn trang biểu mẫu gốc DLA (<code>viewer.html</code>) — cho phép kiểm tra kỹ tiêu đề, mục lục và chữ ký trước khi áp dụng.</div>
    </div>

    <div class="step-row">
      <div class="step-badge">2</div>
      <div>
        Sau khi kiểm tra đúng mẫu, người dùng chỉ cần nhắn <code>1</code> hoặc <code>Xác nhận</code>.
        Động cơ <b>Khóa Định Dạng XML V3</b> sẽ điền nội dung hành chính 100% tiếng Việt vào đúng các trường trống của tệp
        <code>.docx</code> gốc (tự xóa nền tô vàng hướng dẫn, khử lỗi lặp gạch đầu dòng, không tự bịa số văn bản hay ngày ký)
        và trả về thẻ tải file Word chỉ với 01 cú nhấp chuột.
      </div>
    </div>

    <div class="fig compact">
      <img src="{s_step2}" alt="Bước 2 thẻ tải file Word hoàn chỉnh" />
      <div class="fig-cap"><b>Hình 5:</b> Kết quả Bước 2 sau khi xác nhận — hiển thị nút tải file Word trực tiếp, đường dẫn bản sao lưu trên máy và mục cần điền tay trước khi trình ký.</div>
    </div>
  </section>

  <!-- ==================== TRANG 6: KHO 102 BIỂU MẪU & TRƯỜNG HỢP CHƯA CÓ MẪU (NĐ 30) ==================== -->
  <section class="page-break">
    <h3>3.3. Duyệt &amp; Tìm kiếm trực quan trong Kho 102 Biểu Mẫu Chuẩn DLA</h3>
    <p>
      Ngoài việc để AI tự gợi ý, cán bộ có thể bấm nút <b>"Xem kho biểu mẫu chuẩn của Trường DLA"</b> ngay màn hình chính
      (hoặc mở trực tiếp <code>http://localhost:8080/static/template_previews/index.html</code>) để tìm kiếm nhanh theo từ khóa,
      lọc theo 6 nhóm nghiệp vụ, xem trực tiếp từng trang ở khung bên phải rồi bấm <b>"📋 Chọn áp dụng mẫu này"</b> để dán lệnh vào khung chat.
    </p>

    <div class="fig">
      <img src="{s_gallery}" alt="Kho Biểu Mẫu Chuẩn DLA" />
      <div class="fig-cap"><b>Hình 6:</b> Giao diện Kho Biểu Mẫu Chuẩn DLA — cột trái tìm kiếm &amp; lọc 6 nhóm nghiệp vụ + mẫu chuẩn NĐ 30; cột phải hiển thị trực tiếp các trang mẫu gốc.</div>
    </div>

    <h3>3.4. Xử lý thông minh khi văn bản CHƯA CÓ biểu mẫu riêng (Chuẩn Nghị định 30/2020/NĐ-CP)</h3>
    <div class="callout warn">
      <b>⚖️ Cơ chế hỏi xác nhận an toàn theo Nghị định 30/2020/NĐ-CP:</b>
      <ol>
        <li>Khi người dùng yêu cầu soạn loại văn bản chưa có mẫu riêng trong kho 102 biểu mẫu (ví dụ: <i>Thông báo tổ chức khám sức khỏe định kỳ</i>, <i>Quy chế sử dụng phòng máy</i>...), hệ thống <b>không tự ý ghép sai vào mẫu khác</b>.</li>
        <li>Ở Bước 1, hệ thống thông báo rõ chưa có mẫu riêng, hiển thị <b>ảnh xem trước khung chuẩn Nghị định 30/2020/NĐ-CP mang thể thức Trường DLA</b> (cùng 1–2 mẫu gần nhất để tham khảo nếu cần) và <b>hỏi xác nhận</b>.</li>
        <li>Sau khi người dùng nhắn <code>Xác nhận</code> hoặc <code>NĐ 30</code>, hệ thống tự động dựng tệp Word hoàn chỉnh chuẩn <b>Phụ lục I – Nghị định 30/2020/NĐ-CP</b>: khổ giấy A4, căn lề chuẩn (Trái 30mm, Phải 15mm, Trên 20mm, Dưới 20mm), Quốc hiệu – Tiêu ngữ có đường kẻ chuẩn tỷ lệ, phông <i>Times New Roman</i> 13–14pt, bảng biểu Word thật, đánh số trang tự động từ trang 2 và khối Nơi nhận – Chữ ký <i>HIỆU TRƯỞNG / PGS.TS. Lê Đình Tuấn</i>.</li>
      </ol>
    </div>
  </section>

  <!-- ==================== TRANG 7: MINH HỌA SẢN PHẨM WORD THỰC TẾ ==================== -->
  <section class="page-break">
    <div class="section-header">
      <span class="section-num">PHẦN 4</span>
      <h2>Minh họa Sản phẩm Tệp Word (<code>.docx</code>) Thực tế Xuất từ DLA AI</h2>
    </div>

    <p>
      Dưới đây là hình ảnh <b>03 tệp Word thực tế</b> do DLA AI tự động soạn thảo và xuất ra (chụp trực tiếp từ Microsoft Word,
      chưa chỉnh sửa tay), minh chứng độ chuẩn xác của <b>Kiến trúc Khóa Định Dạng XML V3</b> và bộ dựng văn bản <b>Nghị định 30/2020/NĐ-CP</b>:
    </p>

    <div class="three-col">
      <div class="doc-card">
        <div class="doc-card-head">Mẫu A: Tờ trình (Phôi gốc DLA)</div>
        <img src="{o_ttr}" alt="Tờ trình xuất thực tế" />
        <div class="doc-card-foot">
          <b>HC_TTr_Xin_chu_truong_HT.docx</b><br/>
          Giữ nguyên header <code>TTr-CT/ĐX | V1.9.2023</code>, xóa sạch nền tô vàng, gạch đầu dòng đơn sắc nét, in đậm đầu mục rõ ràng.
        </div>
      </div>

      <div class="doc-card">
        <div class="doc-card-head">Mẫu B: Đơn nghỉ phép (Phôi cũ 2 cột)</div>
        <img src="{o_don}" alt="Đơn nghỉ phép xuất thực tế" />
        <div class="doc-card-foot">
          <b>NS_Don_nghi_phep_duoi_3_ngay.docx</b><br/>
          Bảo toàn tuyệt đối 2 cột Quốc hiệu, 2 đường kẻ ngang, 3 dòng <code>Kính gửi</code> thẳng hàng và phần giải quyết phía dưới.
        </div>
      </div>

      <div class="doc-card">
        <div class="doc-card-head">Mẫu C: Chuẩn Nghị định 30/2020</div>
        <img src="{o_nd30}" alt="Thông báo NĐ 30 xuất thực tế" />
        <div class="doc-card-foot">
          <b>Khung chuẩn NĐ 30 — Trường DLA</b><br/>
          Tự dựng khi chưa có mẫu riêng: lề 30–15–20–20mm, Quốc hiệu – Tiêu ngữ, mục I–V mạch lạc, chữ ký Hiệu trưởng gọn 1 trang.
        </div>
      </div>
    </div>

    <div class="callout ok" style="margin-top: 12px;">
      <b>✅ Điểm nổi bật về chất lượng văn thư đã được xử lý tự động bởi DLA AI V4:</b>
      <ul>
        <li><b>Khóa cứng thành phần cố định:</b> Quốc hiệu, Tiêu ngữ, Tên Trường, Header mã hiệu, Căn cứ pháp lý có sẵn và Chữ ký cố định không bao giờ bị xô lệch khi AI điền nội dung.</li>
        <li><b>Không lặp gạch đầu dòng &amp; không sót rác phôi cũ:</b> Tự phát hiện Auto-Bullet ẩn của Word (<code>&lt;w:numPr&gt;</code>), tự gỡ nền tô vàng hướng dẫn và ký tự trắng ẩn <code>#FFFFFF</code> vốn tồn tại trong các phôi cũ.</li>
        <li><b>Thuần 100% tiếng Việt &amp; trung thực số liệu:</b> Tự động lọc sạch ký tự lạ, không tự bịa số văn bản hay ngày ký khi chưa cung cấp (giữ dấu chấm <code>........</code> lịch sự để văn thư vào sổ).</li>
      </ul>
    </div>
  </section>

  <!-- ==================== TRANG 8: CẬP NHẬT BIỂU MẪU MỚI & QUẢN TRỊ ==================== -->
  <section class="page-break">
    <div class="section-header">
      <span class="section-num">PHẦN 5</span>
      <h2>Hướng dẫn Cập nhật Biểu mẫu Mới &amp; Quản trị Vận hành</h2>
    </div>

    <p>
      Hệ thống được thiết kế linh hoạt: <b>không viết cứng theo từng mẫu</b> mà đọc trực tiếp cấu trúc XML của tệp Word gốc.
      Do đó, khi Nhà trường ban hành biểu mẫu mới hoặc sửa đổi biểu mẫu cũ, cán bộ quản trị chỉ cần thực hiện <b>02 thao tác đơn giản</b>:
    </p>

    <h3>5.1. Quy trình 2 bước thêm / cập nhật biểu mẫu mới</h3>
    <div class="step-row">
      <div class="step-badge">1</div>
      <div>
        <b>Chép tệp biểu mẫu mới vào thư mục:</b> Copy tệp <code>.docx</code> (hoặc kể cả <code>.doc</code> cũ) vào đúng nhóm nghiệp vụ bên trong
        <code>E:\Al Local\kho-du-lieu\01-bieu-mau-van-ban\</code> (nếu thay thế mẫu cũ, hãy chuyển mẫu cũ sang <code>99-luu-tru-va-tai-nguyen\</code>).
      </div>
    </div>
    <div class="step-row">
      <div class="step-badge">2</div>
      <div>
        <b>Nhấp đúp chạy tệp <code>E:\Al Local\train-bieu-mau.bat</code>:</b> Script tự động thực hiện toàn bộ chu trình trong vài giây:
        (a) Tự chuyển file <code>.doc</code> cũ sang <code>.docx</code> chuẩn;
        (b) Tự kết xuất ảnh + PDF xem trước toàn trang cho mẫu mới;
        (c) Tự cập nhật lên trang <b>Kho Biểu Mẫu DLA</b> và đồng bộ vào hệ thống AI (chỉ xử lý các tệp thay đổi, bỏ qua tệp cũ).
      </div>
    </div>

    <h3>5.2. 04 nguyên tắc vàng khi thiết kế biểu mẫu mới để AI điền chuẩn 100%</h3>
    <table>
      <thead>
        <tr><th style="width:24%">Nguyên tắc</th><th style="width:42%">Cách thực hiện chuẩn</th><th style="width:34%">Lợi ích mang lại</th></tr>
      </thead>
      <tbody>
        <tr>
          <td><b>1. Đặt tên tệp rõ nghĩa</b></td>
          <td>Đặt theo cấu trúc <i>[Nhóm]_[Loại VB]_[Nội dung]</i>, ví dụ: <code>HC_TTr_De_xuat_mua_sam.docx</code>, <code>DT_TB_Lich_thi.docx</code>.</td>
          <td>Giúp bộ lọc nhận diện và đề xuất trúng mẫu ngay ở Bước 1 với độ chính xác tuyệt đối.</td>
        </tr>
        <tr>
          <td><b>2. Đánh dấu khe cần điền</b></td>
          <td>Để dấu chấm <code>........</code> hoặc gợi ý ngắn trong ngoặc vuông như <code>[Lý do đề xuất]</code>, <code>[Kinh phí dự kiến]</code> tại vị trí cần AI điền.</td>
          <td>Hệ thống tự động mở khóa đúng dòng cần điền, khóa cứng các dòng cố định và tự xóa ngoặc vuông khi xuất file.</td>
        </tr>
        <tr>
          <td><b>3. Dùng bảng ẩn viền</b></td>
          <td>Kẻ bảng 2 cột không viền cho khung Quốc hiệu – Tiêu ngữ và khung Nơi nhận – Chữ ký (hạn chế căn cột bằng dấu cách thủ công).</td>
          <td>Đảm bảo tên đơn vị dài hay ngắn cột Quốc hiệu bên phải vẫn đứng thẳng hàng tuyệt đối.</td>
        </tr>
        <tr>
          <td><b>4. Tách mẫu hết hiệu lực</b></td>
          <td>Chuyển các mẫu cũ đã thay thế vào thư mục <code>99-luu-tru-va-tai-nguyen\</code> rồi chạy lại <code>train-bieu-mau.bat</code>.</td>
          <td>Hệ thống tự gỡ mẫu cũ khỏi Kho Biểu Mẫu và bộ nhớ AI, không bao giờ soạn nhầm phiên bản lỗi thời.</td>
        </tr>
      </tbody>
    </table>

    <h3>5.3. Xử lý nhanh các thao tác quản trị thường dùng</h3>
    <table>
      <thead>
        <tr><th style="width:32%">Nhu cầu quản trị</th><th style="width:68%">Cách thao tác nhanh</th></tr>
      </thead>
      <tbody>
        <tr>
          <td><b>Khởi động hệ thống sau khi bật máy</b></td>
          <td>Nhấp đúp biểu tượng <b>DLA AI</b> trên Desktop. Đợi khoảng 5–10 giây để ứng dụng tự mở giao diện Cổng DLA AI.</td>
        </tr>
        <tr>
          <td><b>Xem lại tất cả file Word đã soạn</b></td>
          <td>Bấm chuột phải vào logo DLA ở khay hệ thống (góc dưới phải màn hình) → chọn <b>"Mở thư mục Văn bản đã xuất (Word)"</b> (mở <code>E:\Al Local\van-ban-da-soan</code>).</td>
        </tr>
        <tr>
          <td><b>Tạo thêm tài khoản hoặc đổi mật khẩu</b></td>
          <td>Đăng nhập tài khoản <code>admin</code> → bấm ảnh đại diện góc dưới trái → <b>Bảng quản trị (Admin Panel)</b> → mục <b>Người dùng &amp; Nhóm</b> để cấp tài khoản hoặc phê duyệt đăng ký mới.</td>
        </tr>
        <tr>
          <td><b>Sao lưu định kỳ hệ thống</b></td>
          <td>Chỉ cần sao chép định kỳ 2 thư mục <code>E:\Al Local\kho-du-lieu\</code> và <code>E:\Al Local\data\open-webui\</code> sang ổ đĩa dự phòng của Nhà trường.</td>
        </tr>
      </tbody>
    </table>

    <div class="callout" style="margin-top: 10px; text-align: center;">
      <b>TRƯỜNG ĐẠI HỌC KINH TẾ CÔNG NGHIỆP LONG AN (DLA)</b><br/>
      Hệ thống Trí tuệ Nhân tạo Nội bộ <b>DLA AI</b> — Sẵn sàng phục vụ công tác quản lý, điều hành và soạn thảo văn bản chuẩn hóa.
    </div>
  </section>

</body>
</html>
"""


def main():
    ASSETS_DIR.mkdir(parents=True, exist_ok=True)
    html = build_html()
    HTML_OUT.write_text(html, encoding="utf-8")
    print("Wrote HTML:", HTML_OUT)

    cmd = [
        str(EDGE_EXE),
        "--headless=new",
        "--disable-gpu",
        "--no-pdf-header-footer",
        f"--print-to-pdf={PDF_OUT}",
        HTML_OUT.as_uri(),
    ]
    proc = subprocess.run(cmd, capture_output=True, text=True)
    if proc.returncode != 0 or not PDF_OUT.exists():
        print("Edge print-to-pdf error:", proc.returncode, proc.stderr)
        sys.exit(1)
    print(f"[OK] Generated executive PDF guide: {PDF_OUT} ({PDF_OUT.stat().st_size:,} bytes)")


if __name__ == "__main__":
    main()
