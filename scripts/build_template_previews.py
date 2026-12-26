"""
Tạo bản xem trước trực quan (PDF + ảnh PNG trang 1) cho toàn bộ biểu mẫu gốc DLA
và xây dựng giao diện web duyệt/xem trước 100% tiếng Việt tại:
    http://localhost:8080/static/template_previews/index.html
    http://localhost:8080/static/template_previews/viewer.html?id=<slug>

Tự động chạy tăng dần (chỉ kết xuất lại các tệp mới thêm hoặc vừa chỉnh sửa),
và tự dọn các bản xem trước của biểu mẫu đã bị xóa khỏi thư mục `01-bieu-mau-van-ban`.
"""

from pathlib import Path
import hashlib
import json
import re
import shutil
import sys
import unicodedata
from typing import Dict, List

from PIL import Image, ImageDraw, ImageFont
from docx import Document as DocxDocument
import pypdfium2 as pdfium
import win32com.client

BASE_DIR = Path(__file__).resolve().parent.parent
SCRIPTS_DIR = BASE_DIR / "scripts"
if str(SCRIPTS_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPTS_DIR))

from xuat_word import build_nd30_docx

TEMPLATES_ROOT = BASE_DIR / "kho-du-lieu" / "01-bieu-mau-van-ban"
STATIC_ROOT = BASE_DIR / "venv" / "Lib" / "site-packages" / "open_webui" / "static"
PREVIEW_ROOT = STATIC_ROOT / "template_previews"
PDF_DIR = PREVIEW_ROOT / "pdfs"
IMG_DIR = PREVIEW_ROOT / "imgs"
DOCX_DL_DIR = PREVIEW_ROOT / "docx"
CATALOG_JSON = PREVIEW_ROOT / "catalog.json"
STATE_JSON = BASE_DIR / "data" / "preview_render_state.json"

GROUP_LABELS_VI = {
    "01_HANH_CHINH_TONG_HOP": "Hành chính Tổng hợp",
    "02_NHAN_SU": "Nhân sự & Lao động",
    "03_THI_DUA_KHEN_THUONG": "Thi đua & Khen thưởng",
    "04_DAO_TAO": "Đào tạo & Khảo thí",
    "05_NGHIEN_CUU_KHOA_HOC": "Nghiên cứu Khoa học",
    "06_CONG_TAC_SINH_VIEN": "Công tác Sinh viên",
    "ND30_CHUAN_TRUONG": "Chuẩn Nghị định 30/2020/NĐ-CP",
}

SUBGROUP_LABELS_VI = {
    "Bien_ban": "Biên bản",
    "Cong_van": "Công văn",
    "Gioi thieu_con dau_chuc danh_chu ky": "Giới thiệu con dấu & chữ ký",
    "Phieu_trinh": "Phiếu trình",
    "Quan_ly_cong_viec": "Quản lý công việc",
    "Quyet_dinh_hanh_chinh": "Quyết định hành chính",
    "Thong_bao": "Thông báo",
    "Thu_cam_on": "Thư cảm ơn",
    "Thu_moi": "Thư mời",
    "To trinh _ ke hoach": "Tờ trình & Kế hoạch",
    "Tuong_trinh": "Tường trình",
    "Don_dang_ky_lich": "Đơn đăng ký lịch làm việc",
    "Don_khac": "Đơn đề nghị khác",
    "Don_nghi_phep": "Đơn xin nghỉ phép",
    "Quyet_dinh_nhan_su": "Quyết định nhân sự",
    "Giay_khen": "Giấy khen",
    "Quyet_dinh": "Quyết định",
    "To_trinh": "Tờ trình",
    "Bien_ban_dao_tao": "Biên bản đào tạo",
    "Quy_che_dao_tao": "Quy chế đào tạo",
    "Thanh_tra_bao_ve": "Thanh tra & Bảo vệ",
    "Dang_ky_de_tai": "Đăng ký đề tài NCKH",
    "Giam_sat_de_tai": "Giám sát đề tài NCKH",
    "Quyet_dinh_phe_duyet_de_tai": "Quyết định phê duyệt đề tài",
    "Tong_ket_de_tai": "Tổng kết đề tài NCKH",
    "Don_xac_nhan": "Đơn & Giấy xác nhận",
    "Khen_thuong_sinh_vien": "Khen thưởng sinh viên",
    "The_sinh_vien": "Thẻ sinh viên",
}


def _strip_accents(text: str) -> str:
    text = text.replace("đ", "d").replace("Đ", "D")
    nfd = unicodedata.normalize("NFD", text)
    return "".join(ch for ch in nfd if unicodedata.category(ch) != "Mn")


def make_slug(rel_path: str) -> str:
    norm = _strip_accents(rel_path).lower()
    norm = re.sub(r"\.docx$", "", norm)
    norm = re.sub(r"[^a-z0-9]+", "_", norm).strip("_")
    h = hashlib.md5(rel_path.encode("utf-8")).hexdigest()[:6]
    return f"{norm[:72]}_{h}"


def humanize_template_name(filename: str) -> str:
    stem = Path(filename).stem
    clean = stem.replace("_", " ").strip()
    clean = re.sub(r"\s+", " ", clean)
    return clean


def _render_docx_fallback_preview(src_docx: Path, pdf_out: Path, png_out: Path) -> None:
    """Fallback dựng ảnh A4 + PDF phông Times New Roman trực tiếp từ python-docx khi MS Word COM từ chối mở tệp cũ."""
    doc = DocxDocument(str(src_docx))
    w, h = 1190, 1684  # A4 tỷ lệ ~144 DPI
    margin_x, margin_y = 95, 95
    max_w = w - 2 * margin_x

    def _load_font(name: str, size: int):
        for path in (Path(r"C:\Windows\Fonts") / name, Path(r"C:\Windows\Fonts\arial.ttf")):
            if path.exists():
                try:
                    return ImageFont.truetype(str(path), size)
                except Exception:
                    pass
        return ImageFont.load_default()

    f_reg = _load_font("times.ttf", 24)
    f_bold = _load_font("timesbd.ttf", 24)
    f_small = _load_font("times.ttf", 20)

    pages: List[Image.Image] = []
    img = Image.new("RGB", (w, h), "white")
    draw = ImageDraw.Draw(img)
    y = margin_y

    def _new_page():
        nonlocal img, draw, y
        pages.append(img)
        img = Image.new("RGB", (w, h), "white")
        draw = ImageDraw.Draw(img)
        y = margin_y

    def _draw_wrapped(text: str, font, align: str = "left", x_start: int = margin_x, width_limit: int = max_w):
        nonlocal y
        words = text.split()
        if not words:
            y += 16
            return
        line = ""
        for wd in words:
            cand = f"{line} {wd}".strip()
            bbox = draw.textbbox((0, 0), cand, font=font)
            if (bbox[2] - bbox[0]) <= width_limit or not line:
                line = cand
            else:
                if y + 34 > h - margin_y:
                    _new_page()
                lb = draw.textbbox((0, 0), line, font=font)
                lw = lb[2] - lb[0]
                x = x_start + (width_limit - lw) // 2 if align == "center" else (x_start + width_limit - lw if align == "right" else x_start)
                draw.text((x, y), line, fill="#0f172a", font=font)
                y += 32
                line = wd
        if line:
            if y + 34 > h - margin_y:
                _new_page()
            lb = draw.textbbox((0, 0), line, font=font)
            lw = lb[2] - lb[0]
            x = x_start + (width_limit - lw) // 2 if align == "center" else (x_start + width_limit - lw if align == "right" else x_start)
            draw.text((x, y), line, fill="#0f172a", font=font)
            y += 34

    # Duyệt đúng thứ tự đoạn văn & bảng
    from docx.oxml.ns import qn as _qn
    p_tag, tbl_tag = _qn("w:p"), _qn("w:tbl")
    pi, ti = 0, 0
    for child in doc.element.body.iterchildren():
        if child.tag == p_tag:
            if pi < len(doc.paragraphs):
                p = doc.paragraphs[pi]
                txt = (p.text or "").strip()
                if txt:
                    is_bold = any(r.bold for r in p.runs if r.text.strip()) or txt.isupper()
                    align = "center" if (p.alignment == 1) else ("right" if p.alignment == 2 else "left")
                    _draw_wrapped(txt, f_bold if is_bold else f_reg, align=align)
            pi += 1
        elif child.tag == tbl_tag:
            if ti < len(doc.tables):
                tbl = doc.tables[ti]
                for row in tbl.rows:
                    cells = []
                    seen = set()
                    for c in row.cells:
                        if c._tc not in seen:
                            seen.add(c._tc)
                            cells.append(" ".join(cp.text.strip() for cp in c.paragraphs if cp.text.strip()))
                    row_txt = "   |   ".join(c for c in cells if c)
                    if row_txt:
                        _draw_wrapped(row_txt, f_small, align="left")
                y += 10
            ti += 1

    pages.append(img)
    png_out.parent.mkdir(parents=True, exist_ok=True)
    pdf_out.parent.mkdir(parents=True, exist_ok=True)
    pages[0].resize((920, int(920 * h / w)), Image.Resampling.LANCZOS).save(str(png_out), format="PNG", optimize=True)
    pages[0].save(str(pdf_out), format="PDF", resolution=144.0, save_all=True, append_images=pages[1:])


def _render_pdf_all_pages_to_png(pdf_path: Path, slug: str, target_width: int = 980, max_pages: int = 8) -> List[str]:
    """Kết xuất toàn bộ các trang PDF sang ảnh PNG sắc nét (tránh lỗi hộp đen plugin PDF iframe trên một số trình duyệt)."""
    pdf = pdfium.PdfDocument(str(pdf_path))
    urls: List[str] = []
    try:
        total_pages = min(len(pdf), max_pages)
        IMG_DIR.mkdir(parents=True, exist_ok=True)
        for p_idx in range(total_pages):
            page = pdf[p_idx]
            w_pt, _ = page.get_size()
            scale = max(1.2, min(2.4, target_width / max(w_pt, 1.0)))
            bitmap = page.render(scale=scale)
            pil_img = bitmap.to_pil()
            fname = f"{slug}.png" if p_idx == 0 else f"{slug}_p{p_idx + 1}.png"
            out_p = IMG_DIR / fname
            pil_img.save(str(out_p), format="PNG", optimize=True)
            urls.append(f"/static/template_previews/imgs/{fname}")
    finally:
        pdf.close()
    return urls


def _render_pdf_page1_to_png(pdf_path: Path, png_path: Path, target_width: int = 920) -> None:
    slug = png_path.stem
    _render_pdf_all_pages_to_png(pdf_path, slug, target_width=target_width)


def _ensure_nd30_sample_docx(out_docx: Path) -> Path:
    """Tạo tệp mẫu minh họa chuẩn Nghị định 30/2020/NĐ-CP mang thể thức Trường DLA để xem trước trên giao diện."""
    spec = {
        "co_quan_chu_quan": "BỘ GIÁO DỤC VÀ ĐÀO TẠO",
        "co_quan_ban_hanh": "TRƯỜNG ĐẠI HỌC\nKINH TẾ CÔNG NGHIỆP LONG AN",
        "so_ky_hieu": "Số: ....../DLA-......",
        "dia_danh_ngay_thang": "Tây Ninh, ngày .... tháng .... năm 202...",
        "loai_van_ban": "TÊN LOẠI VĂN BẢN (THÔNG BÁO / BÁO CÁO / KẾ HOẠCH / QUYẾT ĐỊNH)",
        "trich_yeu": "Về việc trích yếu nội dung văn bản theo chuẩn Nghị định 30/2020/NĐ-CP",
        "kinh_gui": ["Các Phòng, Khoa, Trung tâm trực thuộc Trường Đại học Kinh tế Công nghiệp Long An"],
        "can_cu": [
            "Căn cứ Nghị định số 30/2020/NĐ-CP ngày 05/3/2020 của Chính phủ về công tác văn thư;",
            "Căn cứ Quy chế tổ chức và hoạt động của Trường Đại học Kinh tế Công nghiệp Long An.",
        ],
        "noi_dung": (
            "I. MỤC ĐÍCH, YÊU CẦU\n"
            "Văn bản được soạn thảo theo đúng khổ giấy A4, căn lề chuẩn (Trái 30mm, Phải 15mm, Trên 20mm, Dưới 20mm), "
            "phông chữ Times New Roman cỡ 13–14pt, đánh số trang tự động từ trang thứ 2 theo đúng Phụ lục I - Nghị định 30/2020/NĐ-CP.\n"
            "II. NỘI DUNG TRIỂN KHAI\n"
            "1. Bố cục rõ ràng theo từng mục lớn, tiểu mục và gạch đầu dòng chuẩn văn thư.\n"
            "- Các đầu việc, trách nhiệm của đơn vị chủ trì và đơn vị phối hợp được trình bày rành mạch.\n"
            "- Hỗ trợ dựng bảng biểu Word thật có kẻ khung và tiêu đề lặp lại khi qua trang.\n"
            "| STT | Nội dung công việc | Đơn vị thực hiện | Thời hạn |\n"
            "| --- | --- | --- | --- |\n"
            "| 1 | Chuẩn bị hồ sơ và kế hoạch chi tiết | Đơn vị chủ trì | Theo tiến độ |\n"
            "| 2 | Tổng hợp báo cáo trình Ban Giám hiệu | Đơn vị phối hợp | Theo quy định |\n"
            "Đề nghị các đơn vị nghiêm túc triển khai thực hiện."
        ),
        "noi_nhan": [
            "- Như trên;",
            "- Ban Giám hiệu (để báo cáo);",
            "- Lưu: VT, Đơn vị soạn thảo.",
        ],
        "chuc_vu_ky": "HIỆU TRƯỞNG",
        "nguoi_ky": "PGS.TS. Lê Đình Tuấn",
    }
    build_nd30_docx(spec, out_docx)
    return out_docx


def _write_viewer_and_gallery_html() -> None:
    """Ghi 2 trang HTML 100% tiếng Việt: trình xem trước toàn trang (viewer.html) và Kho Biểu Mẫu DLA (index.html)."""
    viewer_html = r"""<!DOCTYPE html>
<html lang="vi" translate="no" class="notranslate">
<head>
  <meta charset="UTF-8" />
  <meta name="google" content="notranslate" />
  <meta name="viewport" content="width=device-width, initial-scale=1.0" />
  <title>Xem trước Biểu mẫu gốc — DLA AI</title>
  <link rel="icon" href="/static/favicon.png" />
  <style>
    * { box-sizing: border-box; margin: 0; padding: 0; font-family: "Segoe UI", system-ui, -apple-system, sans-serif; }
    body { background: #f1f5f9; color: #0f172a; height: 100vh; display: flex; flex-direction: column; }
    header {
      background: #0b4f8c; color: #fff; padding: 10px 18px;
      display: flex; align-items: center; justify-content: space-between; gap: 12px;
      box-shadow: 0 2px 6px rgba(15,23,42,.15);
    }
    .brand { display: flex; align-items: center; gap: 10px; min-width: 0; }
    .brand img { width: 34px; height: 34px; border-radius: 50%; background: #fff; padding: 2px; }
    .title-box { min-width: 0; }
    .title-box h1 { font-size: 15px; font-weight: 700; white-space: nowrap; overflow: hidden; text-overflow: ellipsis; }
    .title-box p { font-size: 12px; color: #dbeafe; margin-top: 2px; }
    .actions { display: flex; align-items: center; gap: 8px; flex-shrink: 0; }
    .btn {
      border: none; border-radius: 8px; padding: 8px 13px; font-size: 13px; font-weight: 600;
      cursor: pointer; text-decoration: none; display: inline-flex; align-items: center; gap: 6px;
      transition: .15s ease;
    }
    .btn-primary { background: #facc15; color: #0f172a; }
    .btn-primary:hover { background: #eab308; }
    .btn-light { background: rgba(255,255,255,.16); color: #fff; }
    .btn-light:hover { background: rgba(255,255,255,.26); }
    main {
      flex: 1; overflow-y: auto; background: #cbd5e1; padding: 24px 16px 40px;
      display: flex; flex-direction: column; align-items: center; gap: 18px;
    }
    .page-sheet {
      width: min(860px, 96vw); background: #fff; border-radius: 6px; flex-shrink: 0;
      box-shadow: 0 6px 24px rgba(15,23,42,.18); overflow: hidden; border: 1px solid #94a3b8;
    }
    .page-sheet img { width: 100%; height: auto; display: block; }
    .page-label {
      font-size: 12px; color: #475569; background: #f8fafc; padding: 5px 12px;
      border-bottom: 1px solid #e2e8f0; display: flex; justify-content: space-between;
    }
    .toast {
      position: fixed; bottom: 22px; left: 50%; transform: translateX(-50%);
      background: #0f172a; color: #fff; padding: 10px 18px; border-radius: 10px;
      font-size: 13px; box-shadow: 0 8px 24px rgba(0,0,0,.25); display: none; z-index: 999;
    }
  </style>
</head>
<body>
  <header>
    <div class="brand">
      <img src="/static/favicon.png" alt="Logo DLA" />
      <div class="title-box">
        <h1 id="tpl-title">Đang tải biểu mẫu gốc DLA...</h1>
        <p id="tpl-meta">Trường Đại học Kinh tế Công nghiệp Long An</p>
      </div>
    </div>
    <div class="actions">
      <button class="btn btn-primary" id="btn-copy">📋 Chọn áp dụng mẫu này</button>
      <a class="btn btn-light" id="btn-pdf" href="#" target="_blank">📄 Mở bản PDF</a>
      <a class="btn btn-light" id="btn-download" href="#" download>⬇️ Tải phôi Word</a>
      <a class="btn btn-light" href="/static/template_previews/index.html">📂 Kho Biểu mẫu DLA</a>
    </div>
  </header>
  <main id="pages-container"></main>
  <div class="toast" id="toast"></div>

  <script>
    const params = new URLSearchParams(window.location.search);
    const id = params.get("id") || "";
    const toast = document.getElementById("toast");
    function showToast(msg) {
      toast.textContent = msg;
      toast.style.display = "block";
      setTimeout(() => { toast.style.display = "none"; }, 3400);
    }

    fetch("/static/template_previews/catalog.json?v=" + Date.now())
      .then(r => {
        if (!r.ok) throw new Error("HTTP " + r.status);
        return r.json();
      })
      .then(data => {
        const item = (data.items || []).find(x => x.slug === id) || (data.nd30 && data.nd30.slug === id ? data.nd30 : null);
        if (!item) {
          document.getElementById("tpl-title").textContent = "Không tìm thấy biểu mẫu yêu cầu";
          return;
        }
        document.title = "Xem trước: " + item.display_name + " — DLA AI";
        document.getElementById("tpl-title").textContent = item.display_name;
        document.getElementById("tpl-meta").textContent = "Nhóm: " + item.group_vi + (item.filename ? " • Tệp gốc: " + item.filename : "");
        document.getElementById("btn-pdf").href = item.pdf_url;

        const container = document.getElementById("pages-container");
        container.innerHTML = "";
        const pages = (item.page_imgs && item.page_imgs.length) ? item.page_imgs : [item.img_url];
        pages.forEach((src, i) => {
          const sheet = document.createElement("div");
          sheet.className = "page-sheet";
          sheet.innerHTML = '<div class="page-label"><span>' + item.display_name + '</span><span>Trang ' + (i + 1) + ' / ' + pages.length + '</span></div>' +
            '<img src="' + src + '" alt="Trang ' + (i + 1) + '" />';
          container.appendChild(sheet);
        });
        const dlBtn = document.getElementById("btn-download");
        if (item.docx_url) {
          dlBtn.href = item.docx_url;
        } else {
          dlBtn.style.display = "none";
        }
        document.getElementById("btn-copy").onclick = () => {
          const cmd = item.is_nd30 ? "Xác nhận soạn theo NĐ 30" : ("Áp dụng mẫu: " + item.filename);
          if (navigator.clipboard && navigator.clipboard.writeText) {
            navigator.clipboard.writeText(cmd).then(() => {
              showToast('Đã sao chép lệnh "' + cmd + '" — hãy dán vào khung chat DLA AI để xác nhận soạn thảo!');
            }).catch(() => {
              prompt("Sao chép lệnh này dán vào khung chat DLA AI:", cmd);
            });
          } else {
            prompt("Sao chép lệnh này dán vào khung chat DLA AI:", cmd);
          }
        };
      })
      .catch(err => {
        document.getElementById("tpl-title").textContent = "Lỗi khi tải danh mục biểu mẫu (" + err.message + ")";
      });
  </script>
</body>
</html>
"""

    gallery_html = r"""<!DOCTYPE html>
<html lang="vi" translate="no" class="notranslate">
<head>
  <meta charset="UTF-8" />
  <meta name="google" content="notranslate" />
  <meta name="viewport" content="width=device-width, initial-scale=1.0" />
  <title>Kho Biểu Mẫu Chuẩn DLA — Xem trước & Chọn áp dụng</title>
  <link rel="icon" href="/static/favicon.png" />
  <style>
    * { box-sizing: border-box; margin: 0; padding: 0; font-family: "Segoe UI", system-ui, -apple-system, sans-serif; }
    body { background: #f8fafc; color: #0f172a; height: 100vh; display: flex; flex-direction: column; overflow: hidden; }
    header {
      background: linear-gradient(90deg, #0b4f8c 0%, #1366b0 100%);
      color: #fff; padding: 12px 20px; display: flex; align-items: center; justify-content: space-between;
      box-shadow: 0 2px 8px rgba(15,23,42,.15);
    }
    .brand { display: flex; align-items: center; gap: 12px; }
    .brand img { width: 40px; height: 40px; border-radius: 50%; background: #fff; padding: 2px; }
    .brand h1 { font-size: 17px; font-weight: 700; }
    .brand p { font-size: 12px; color: #dbeafe; margin-top: 2px; }
    .back-btn {
      background: rgba(255,255,255,.18); color: #fff; text-decoration: none;
      padding: 8px 14px; border-radius: 8px; font-size: 13px; font-weight: 600;
    }
    .back-btn:hover { background: rgba(255,255,255,.28); }
    .layout { flex: 1; display: flex; min-height: 0; }
    .sidebar {
      width: 420px; max-width: 44vw; background: #fff; border-right: 1px solid #e2e8f0;
      display: flex; flex-direction: column; min-height: 0;
    }
    .controls { padding: 12px; border-bottom: 1px solid #e2e8f0; display: flex; flex-direction: column; gap: 8px; }
    .search-input {
      width: 100%; padding: 9px 12px; border: 1px solid #cbd5e1; border-radius: 8px;
      font-size: 13.5px; outline: none;
    }
    .search-input:focus { border-color: #0b4f8c; box-shadow: 0 0 0 3px rgba(11,79,140,.12); }
    .tabs { display: flex; flex-wrap: wrap; gap: 6px; }
    .tab {
      border: 1px solid #cbd5e1; background: #f8fafc; color: #334155;
      padding: 5px 10px; border-radius: 999px; font-size: 12px; font-weight: 600; cursor: pointer;
    }
    .tab.active { background: #0b4f8c; color: #fff; border-color: #0b4f8c; }
    .count-bar { font-size: 12px; color: #64748b; padding: 6px 12px; background: #f8fafc; border-bottom: 1px solid #e2e8f0; }
    .list { flex: 1; overflow-y: auto; padding: 8px; }
    .item {
      padding: 10px 12px; border-radius: 10px; border: 1px solid transparent; cursor: pointer;
      margin-bottom: 6px; transition: .12s ease;
    }
    .item:hover { background: #f1f5f9; }
    .item.active { background: #eff6ff; border-color: #3b82f6; }
    .item-name { font-size: 13.5px; font-weight: 600; color: #0f172a; line-height: 1.35; }
    .item-sub { font-size: 11.5px; color: #64748b; margin-top: 3px; display: flex; justify-content: space-between; gap: 6px; }
    .badge {
      background: #e2e8f0; color: #334155; padding: 1px 7px; border-radius: 999px; font-size: 11px; white-space: nowrap;
    }
    .item.nd30 .badge { background: #fef08a; color: #854d0e; }
    .preview-pane { flex: 1; display: flex; flex-direction: column; min-width: 0; background: #e2e8f0; }
    .preview-bar {
      background: #fff; padding: 10px 16px; border-bottom: 1px solid #e2e8f0;
      display: flex; align-items: center; justify-content: space-between; gap: 12px;
    }
    .preview-info h2 { font-size: 15px; font-weight: 700; color: #0f172a; }
    .preview-info p { font-size: 12px; color: #64748b; margin-top: 2px; }
    .preview-actions { display: flex; gap: 8px; flex-shrink: 0; }
    .btn {
      border: none; border-radius: 8px; padding: 8px 13px; font-size: 13px; font-weight: 600;
      cursor: pointer; text-decoration: none; display: inline-flex; align-items: center; gap: 6px;
    }
    .btn-apply { background: #0b4f8c; color: #fff; }
    .btn-apply:hover { background: #093d6d; }
    .btn-dl { background: #f1f5f9; color: #0f172a; border: 1px solid #cbd5e1; }
    .btn-dl:hover { background: #e2e8f0; }
    .pages-scroll {
      flex: 1; overflow-y: auto; padding: 20px 18px 36px; background: #cbd5e1;
      display: flex; flex-direction: column; align-items: center; gap: 16px;
    }
    .page-sheet {
      width: min(800px, 100%); background: #fff; border-radius: 6px; flex-shrink: 0;
      box-shadow: 0 5px 18px rgba(15,23,42,.16); overflow: hidden; border: 1px solid #94a3b8;
    }
    .page-sheet img { width: 100%; height: auto; display: block; }
    .page-label {
      font-size: 11.5px; color: #475569; background: #f8fafc; padding: 4px 12px;
      border-bottom: 1px solid #e2e8f0; display: flex; justify-content: space-between;
    }
    .toast {
      position: fixed; bottom: 22px; left: 50%; transform: translateX(-50%);
      background: #0f172a; color: #fff; padding: 11px 20px; border-radius: 10px;
      font-size: 13.5px; box-shadow: 0 8px 24px rgba(0,0,0,.25); display: none; z-index: 999;
    }
  </style>
</head>
<body>
  <header>
    <div class="brand">
      <img src="/static/favicon.png" alt="Logo DLA" />
      <div>
        <h1>Kho Biểu Mẫu Chuẩn — Trường Đại học Kinh tế Công nghiệp Long An</h1>
        <p>Xem trước trực tiếp từng biểu mẫu gốc trước khi chọn áp dụng soạn thảo trên DLA AI</p>
      </div>
    </div>
    <a class="back-btn" href="/">⬅️ Quay lại khung chat DLA AI</a>
  </header>

  <div class="layout">
    <aside class="sidebar">
      <div class="controls">
        <input id="search" class="search-input" type="text" placeholder="🔍 Tìm tên biểu mẫu (vd: tờ trình, công văn, nghỉ phép, quyết định)..." />
        <div class="tabs" id="tabs"></div>
      </div>
      <div class="count-bar" id="count-bar">Đang tải danh sách biểu mẫu...</div>
      <div class="list" id="list"></div>
    </aside>

    <section class="preview-pane">
      <div class="preview-bar">
        <div class="preview-info">
          <h2 id="p-title">Chọn một biểu mẫu ở cột bên trái để xem trước</h2>
          <p id="p-sub">Hiển thị nguyên bản từ tệp Word gốc của Trường DLA</p>
        </div>
        <div class="preview-actions">
          <button class="btn btn-apply" id="btn-apply" disabled>📋 Chọn áp dụng mẫu này</button>
          <a class="btn btn-dl" id="btn-pdf" href="#" target="_blank" style="display:none">📄 Mở PDF</a>
          <a class="btn btn-dl" id="btn-dl" href="#" download style="display:none">⬇️ Tải phôi Word</a>
        </div>
      </div>
      <div class="pages-scroll" id="pages-scroll"></div>
    </section>
  </div>
  <div class="toast" id="toast"></div>

  <script>
    let allItems = [];
    let selectedGroup = "ALL";
    let activeItem = null;
    const toast = document.getElementById("toast");

    function showToast(msg) {
      toast.textContent = msg;
      toast.style.display = "block";
      setTimeout(() => { toast.style.display = "none"; }, 3400);
    }

    function normalizeVi(s) {
      return (s || "").toLowerCase().normalize("NFD").replace(/[\u0300-\u036f]/g, "").replace(/đ/g, "d");
    }

    function selectItem(item) {
      activeItem = item;
      document.getElementById("p-title").textContent = item.display_name;
      document.getElementById("p-sub").textContent = "Nhóm: " + item.group_vi + (item.filename ? " • Tệp gốc: " + item.filename : "");
      const scroll = document.getElementById("pages-scroll");
      scroll.innerHTML = "";
      scroll.scrollTop = 0;
      const pages = (item.page_imgs && item.page_imgs.length) ? item.page_imgs : [item.img_url];
      pages.forEach((src, i) => {
        const sheet = document.createElement("div");
        sheet.className = "page-sheet";
        sheet.innerHTML = '<div class="page-label"><span>' + item.display_name + '</span><span>Trang ' + (i + 1) + ' / ' + pages.length + '</span></div>' +
          '<img src="' + src + '" alt="Trang ' + (i + 1) + '" />';
        scroll.appendChild(sheet);
      });
      const btnPdf = document.getElementById("btn-pdf");
      btnPdf.href = item.pdf_url;
      btnPdf.style.display = "inline-flex";
      const btnApply = document.getElementById("btn-apply");
      btnApply.disabled = false;
      const btnDl = document.getElementById("btn-dl");
      if (item.docx_url) {
        btnDl.href = item.docx_url;
        btnDl.style.display = "inline-flex";
      } else {
        btnDl.style.display = "none";
      }
      renderList();
    }

    function renderTabs() {
      const groups = [["ALL", "Tất cả"]];
      const seen = new Set();
      allItems.forEach(it => {
        if (!seen.has(it.group_vi)) {
          seen.add(it.group_vi);
          groups.push([it.group_vi, it.group_vi]);
        }
      });
      const el = document.getElementById("tabs");
      el.innerHTML = "";
      groups.forEach(([key, label]) => {
        const b = document.createElement("button");
        b.className = "tab" + (selectedGroup === key ? " active" : "");
        b.textContent = label;
        b.onclick = () => { selectedGroup = key; renderTabs(); renderList(); };
        el.appendChild(b);
      });
    }

    function renderList() {
      const q = normalizeVi(document.getElementById("search").value.trim());
      const filtered = allItems.filter(it => {
        if (selectedGroup !== "ALL" && it.group_vi !== selectedGroup) return false;
        if (!q) return true;
        return normalizeVi(it.display_name + " " + it.filename + " " + it.group_vi).includes(q);
      });
      document.getElementById("count-bar").textContent = "Hiển thị " + filtered.length + " / " + allItems.length + " biểu mẫu";
      const list = document.getElementById("list");
      list.innerHTML = "";
      filtered.forEach(it => {
        const div = document.createElement("div");
        div.className = "item" + (it.is_nd30 ? " nd30" : "") + (activeItem && activeItem.slug === it.slug ? " active" : "");
        div.innerHTML = '<div class="item-name">' + it.display_name + '</div>' +
          '<div class="item-sub"><span>' + (it.filename || "Mẫu tổng quát chuẩn Trường") + '</span><span class="badge">' + it.group_vi + '</span></div>';
        div.onclick = () => selectItem(it);
        list.appendChild(div);
      });
    }

    document.getElementById("search").addEventListener("input", renderList);
    document.getElementById("btn-apply").onclick = () => {
      if (!activeItem) return;
      const cmd = activeItem.is_nd30 ? "Xác nhận soạn theo NĐ 30" : ("Áp dụng mẫu: " + activeItem.filename);
      if (navigator.clipboard && navigator.clipboard.writeText) {
        navigator.clipboard.writeText(cmd).then(() => {
          showToast('Đã sao chép lệnh "' + cmd + '" — hãy dán vào khung chat DLA AI để xác nhận soạn thảo!');
        }).catch(() => {
          prompt("Sao chép lệnh này dán vào khung chat DLA AI:", cmd);
        });
      } else {
        prompt("Sao chép lệnh này dán vào khung chat DLA AI:", cmd);
      }
    };

    fetch("/static/template_previews/catalog.json?v=" + Date.now())
      .then(r => {
        if (!r.ok) throw new Error("HTTP " + r.status);
        return r.json();
      })
      .then(data => {
        allItems = [...(data.items || [])];
        if (data.nd30) allItems.push(data.nd30);
        renderTabs();
        renderList();
        if (allItems.length) selectItem(allItems[0]);
      })
      .catch(err => {
        document.getElementById("count-bar").textContent = "Lỗi tải danh mục biểu mẫu (" + err.message + ")";
      });
  </script>
</body>
</html>
"""

    PREVIEW_ROOT.mkdir(parents=True, exist_ok=True)
    (PREVIEW_ROOT / "viewer.html").write_text(viewer_html, encoding="utf-8")
    (PREVIEW_ROOT / "index.html").write_text(gallery_html, encoding="utf-8")


def convert_legacy_doc_files_in_templates() -> int:
    """Tự động chuyển mọi tệp .doc cũ mới thả vào `01-bieu-mau-van-ban` sang .docx chuẩn."""
    doc_files = [
        p for p in TEMPLATES_ROOT.rglob("*.doc")
        if p.is_file() and not p.name.startswith("~$") and not p.with_suffix(".docx").exists()
    ]
    if not doc_files:
        return 0
    word = win32com.client.DispatchEx("Word.Application")
    word.Visible = False
    word.DisplayAlerts = 0
    converted = 0
    try:
        for src in doc_files:
            dst = src.with_suffix(".docx")
            try:
                doc = word.Documents.Open(str(src), ReadOnly=True)
                doc.SaveAs2(str(dst), FileFormat=16)  # wdFormatXMLDocument (.docx)
                doc.Close(False)
                converted += 1
                print(f"[AUTO-DOCX] Đã chuyển đổi {src.name} -> {dst.name}")
            except Exception as e:
                print(f"[WARN] Không thể chuyển {src.name}: {e}")
    finally:
        word.Quit()
    return converted


def build_all_previews(force: bool = False) -> Dict:
    PDF_DIR.mkdir(parents=True, exist_ok=True)
    IMG_DIR.mkdir(parents=True, exist_ok=True)
    DOCX_DL_DIR.mkdir(parents=True, exist_ok=True)

    # 1. Tự động chuyển đổi nếu có file .doc cũ mới được thêm vào
    convert_legacy_doc_files_in_templates()

    prev_state: Dict[str, str] = {}
    if not force and STATE_JSON.exists():
        try:
            prev_state = json.loads(STATE_JSON.read_text(encoding="utf-8"))
        except Exception:
            prev_state = {}

    docx_files = sorted(
        p for p in TEMPLATES_ROOT.rglob("*.docx")
        if p.is_file() and not p.name.startswith("~$")
    )

    to_render: List[tuple[Path, str, str]] = []
    new_state: Dict[str, str] = {}
    catalog_items: List[Dict] = []
    valid_slugs = set()

    for f in docx_files:
        rel = str(f.relative_to(TEMPLATES_ROOT)).replace("\\", "/")
        slug = make_slug(rel)
        valid_slugs.add(slug)
        sig = f"{f.stat().st_size}_{int(f.stat().st_mtime)}"
        new_state[rel] = sig

        pdf_out = PDF_DIR / f"{slug}.pdf"
        png_out = IMG_DIR / f"{slug}.png"
        dl_out = DOCX_DL_DIR / f"{slug}.docx"

        if force or prev_state.get(rel) != sig or not pdf_out.exists() or not png_out.exists():
            to_render.append((f, rel, slug))
        if not dl_out.exists() or prev_state.get(rel) != sig:
            shutil.copy2(f, dl_out)

        parts = rel.split("/")
        top_grp = parts[0] if len(parts) > 1 else "Chung"
        sub_grp = parts[1] if len(parts) > 2 else ""
        group_vi = GROUP_LABELS_VI.get(top_grp, top_grp.replace("_", " "))
        sub_vi = SUBGROUP_LABELS_VI.get(sub_grp, sub_grp.replace("_", " ")) if sub_grp else ""

        catalog_items.append({
            "slug": slug,
            "rel_path": rel,
            "filename": f.name,
            "display_name": humanize_template_name(f.name),
            "group_code": top_grp,
            "group_vi": group_vi,
            "subgroup_vi": sub_vi,
            "pdf_url": f"/static/template_previews/pdfs/{slug}.pdf",
            "img_url": f"/static/template_previews/imgs/{slug}.png",
            "viewer_url": f"/static/template_previews/viewer.html?id={slug}",
            "docx_url": f"/static/template_previews/docx/{slug}.docx",
            "is_nd30": False,
        })

    # Chuẩn bị mẫu minh họa Nghị định 30/2020/NĐ-CP chuẩn Trường DLA
    nd30_slug = "nd30_chuan_truong_dla"
    valid_slugs.add(nd30_slug)
    nd30_docx = DOCX_DL_DIR / f"{nd30_slug}.docx"
    nd30_pdf = PDF_DIR / f"{nd30_slug}.pdf"
    nd30_png = IMG_DIR / f"{nd30_slug}.png"
    need_nd30 = force or not nd30_pdf.exists() or not nd30_png.exists() or not nd30_docx.exists()
    if need_nd30:
        _ensure_nd30_sample_docx(nd30_docx)
        to_render.append((nd30_docx, "_nd30_", nd30_slug))

    # Kết xuất hàng loạt sang PDF bằng Microsoft Word COM (có tự khởi tạo lại nếu COM ngắt kết nối) + PNG bằng pypdfium2
    if to_render:
        print(f"[PREVIEW] Đang kết xuất xem trước PDF + ảnh cho {len(to_render)} biểu mẫu qua Microsoft Word...")
        def _new_word():
            w = win32com.client.DispatchEx("Word.Application")
            w.Visible = False
            w.DisplayAlerts = 0
            return w

        word = _new_word()
        ok_cnt = 0
        try:
            for idx, (src_docx, rel, slug) in enumerate(to_render, 1):
                pdf_out = PDF_DIR / f"{slug}.pdf"
                png_out = IMG_DIR / f"{slug}.png"
                for attempt in range(2):
                    try:
                        doc = word.Documents.Open(str(src_docx), ReadOnly=True, ConfirmConversions=False)
                        doc.ExportAsFixedFormat(str(pdf_out), 17)  # wdExportFormatPDF
                        doc.Close(False)
                        _render_pdf_page1_to_png(pdf_out, png_out)
                        ok_cnt += 1
                        break
                    except Exception as e:
                        if attempt == 0:
                            try:
                                word.Quit()
                            except Exception:
                                pass
                            word = _new_word()
                        else:
                            try:
                                _render_docx_fallback_preview(src_docx, pdf_out, png_out)
                                ok_cnt += 1
                                print(f"  [FALLBACK-OK] Đã dựng xem trước dự phòng cho '{src_docx.name}'")
                            except Exception as e2:
                                print(f"  [WARN] Lỗi kết xuất xem trước '{src_docx.name}': {e} / {e2}")
                if idx % 20 == 0 or idx == len(to_render):
                    print(f"  [PREVIEW] Tiến độ: {idx}/{len(to_render)} ({ok_cnt} thành công)")
        finally:
            try:
                word.Quit()
            except Exception:
                pass

    # Bảo đảm mọi PDF đã kết xuất đều có đầy đủ ảnh PNG từng trang (page_imgs)
    for item in catalog_items:
        slug = item["slug"]
        pdf_p = PDF_DIR / f"{slug}.pdf"
        if pdf_p.exists():
            # Nếu chưa có trang phụ thì render nhanh toàn bộ trang từ PDF có sẵn (~0.02s/file)
            page_imgs = []
            if (IMG_DIR / f"{slug}.png").exists():
                page_imgs.append(f"/static/template_previews/imgs/{slug}.png")
                for pno in range(2, 9):
                    if (IMG_DIR / f"{slug}_p{pno}.png").exists():
                        page_imgs.append(f"/static/template_previews/imgs/{slug}_p{pno}.png")
                    else:
                        break
            if len(page_imgs) <= 1:
                try:
                    page_imgs = _render_pdf_all_pages_to_png(pdf_p, slug, target_width=980)
                except Exception:
                    pass
            item["page_imgs"] = page_imgs or [item["img_url"]]
        else:
            item["page_imgs"] = [item["img_url"]]

    nd30_page_imgs = [f"/static/template_previews/imgs/{nd30_slug}.png"]
    if nd30_pdf.exists():
        try:
            nd30_page_imgs = _render_pdf_all_pages_to_png(nd30_pdf, nd30_slug, target_width=980)
        except Exception:
            pass

    # Dọn các tệp xem trước cũ của những biểu mẫu đã bị xóa
    for folder, ext in ((PDF_DIR, ".pdf"), (IMG_DIR, ".png"), (DOCX_DL_DIR, ".docx")):
        for existing in folder.glob(f"*{ext}"):
            base_slug = re.sub(r"_p\d+$", "", existing.stem)
            if base_slug not in valid_slugs:
                try:
                    existing.unlink()
                except Exception:
                    pass

    nd30_meta = {
        "slug": nd30_slug,
        "rel_path": "",
        "filename": "Mau_Chuan_ND30_2020_DLA.docx",
        "display_name": "Mẫu chuẩn Nghị định 30/2020/NĐ-CP (Thể thức Trường DLA)",
        "group_code": "ND30_CHUAN_TRUONG",
        "group_vi": GROUP_LABELS_VI["ND30_CHUAN_TRUONG"],
        "subgroup_vi": "Áp dụng khi chưa có biểu mẫu riêng",
        "pdf_url": f"/static/template_previews/pdfs/{nd30_slug}.pdf",
        "img_url": f"/static/template_previews/imgs/{nd30_slug}.png",
        "page_imgs": nd30_page_imgs,
        "viewer_url": f"/static/template_previews/viewer.html?id={nd30_slug}",
        "docx_url": f"/static/template_previews/docx/{nd30_slug}.docx",
        "is_nd30": True,
    }

    catalog_data = {
        "total": len(catalog_items),
        "items": catalog_items,
        "nd30": nd30_meta,
    }
    CATALOG_JSON.write_text(json.dumps(catalog_data, ensure_ascii=False, indent=2), encoding="utf-8")
    STATE_JSON.parent.mkdir(parents=True, exist_ok=True)
    STATE_JSON.write_text(json.dumps(new_state, ensure_ascii=False, indent=2), encoding="utf-8")
    _write_viewer_and_gallery_html()
    print(f"[OK] Đã tạo xong bộ xem trước cho {len(catalog_items)} biểu mẫu DLA + mẫu chuẩn NĐ 30 tại {PREVIEW_ROOT}")
    return catalog_data


if __name__ == "__main__":
    force_flag = "--force" in sys.argv
    build_all_previews(force=force_flag)
