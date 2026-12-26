"""
Bộ dựng tệp Microsoft Word (.docx) chuẩn thể thức Phụ lục I - Nghị định 30/2020/NĐ-CP
cho Trường Đại học Kinh tế Công nghiệp Long An (DLA).

Hỗ trợ 2 chế độ:
1. `build_nd30_docx(spec, output_path)`: Dựng văn bản hành chính hoàn chỉnh chuẩn Nghị định 30/2020/NĐ-CP
   (Khổ A4, lề 30-15-20-20mm, khung 2 cột ẩn viền Quốc hiệu - Tiêu ngữ có đường kẻ ngang chuẩn tỷ lệ,
   Tên loại & Trích yếu, Kính gửi, Căn cứ, Nội dung phân cấp có thụt đầu dòng 1.27cm, Bảng biểu Word thật,
   Khung Nơi nhận 11pt & Chữ ký, đánh số trang từ trang 2).
2. `markdown_to_docx(input_path, output_path)`: CLI tương thích ngược chuyển nhanh tệp .md sang .docx.

Cách dùng CLI:
    python scripts/xuat_word.py duong_dan_file.md [ten_file_xuat.docx]
"""

from pathlib import Path
from typing import Any, Dict, List, Optional
import re
import sys

from docx import Document
from docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Mm, Pt

SCRIPTS_DIR = Path(__file__).resolve().parent
if str(SCRIPTS_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPTS_DIR))

from docx_template_filler import (
    _split_text_and_markdown_tables,
    build_native_word_table,
)


def set_vietnamese_font(
    run,
    font_name: str = "Times New Roman",
    size_pt: float = 13,
    bold: bool = False,
    italic: bool = False,
) -> None:
    """Khóa đủ 4 thuộc tính phông chữ XML (ascii, hAnsi, eastAsia, cs) để tiếng Việt hiển thị chuẩn 100%."""
    run.font.name = font_name
    rpr = run._element.get_or_add_rPr()
    rfonts = rpr.find(qn("w:rFonts"))
    if rfonts is None:
        rfonts = OxmlElement("w:rFonts")
        rpr.insert(0, rfonts)
    rfonts.set(qn("w:ascii"), font_name)
    rfonts.set(qn("w:hAnsi"), font_name)
    rfonts.set(qn("w:eastAsia"), font_name)
    rfonts.set(qn("w:cs"), font_name)
    run.font.size = Pt(size_pt)
    run.bold = bold
    run.italic = italic


def add_inline_formatted_runs(
    paragraph,
    text: str,
    size_pt: float = 13,
    base_bold: bool = False,
    base_italic: bool = False,
    font_name: str = "Times New Roman",
) -> None:
    """Phân tích **in đậm** và *in nghiêng* trong câu và tạo các run Word thật chuẩn Times New Roman."""
    token_pattern = re.compile(r"(\*\*[^*]+\*\*|\*[^*\n]+\*)")
    for part in token_pattern.split(text):
        if not part:
            continue
        is_b = base_bold
        is_i = base_italic
        clean = part
        if part.startswith("**") and part.endswith("**") and len(part) > 4:
            is_b = True
            clean = part[2:-2]
        elif part.startswith("*") and part.endswith("*") and len(part) > 2:
            is_i = True
            clean = part[1:-1]
        run = paragraph.add_run(clean)
        set_vietnamese_font(run, font_name=font_name, size_pt=size_pt, bold=is_b, italic=is_i)


def _configure_nd30_page_and_numbering(doc: Document) -> None:
    """Thiết lập khổ A4, lề chuẩn Nghị định 30 (Trái 30mm, Phải 15mm, Trên 20mm, Dưới 20mm) và số trang từ trang 2."""
    for section in doc.sections:
        section.page_width = Mm(210)
        section.page_height = Mm(297)
        section.top_margin = Mm(20)
        section.bottom_margin = Mm(20)
        section.left_margin = Mm(30)
        section.right_margin = Mm(15)
        section.header_distance = Mm(12)
        section.footer_distance = Mm(12)

        # Khoản 9 Mục II Phụ lục I NĐ30: Đánh số trang căn giữa ở lề trên từ trang thứ 2 trở đi
        section.different_first_page_header_footer = True
        hdr = section.header
        hp = hdr.paragraphs[0] if hdr.paragraphs else hdr.add_paragraph()
        hp.alignment = WD_ALIGN_PARAGRAPH.CENTER
        hp.paragraph_format.space_before = Pt(0)
        hp.paragraph_format.space_after = Pt(0)

        fld_run = hp.add_run()
        set_vietnamese_font(fld_run, size_pt=13)
        fld_begin = OxmlElement("w:fldChar")
        fld_begin.set(qn("w:fldCharType"), "begin")
        instr = OxmlElement("w:instrText")
        instr.set(qn("xml:space"), "preserve")
        instr.text = " PAGE "
        fld_sep = OxmlElement("w:fldChar")
        fld_sep.set(qn("w:fldCharType"), "separate")
        fld_end = OxmlElement("w:fldChar")
        fld_end.set(qn("w:fldCharType"), "end")
        fld_run._r.append(fld_begin)
        fld_run._r.append(instr)
        fld_run._r.append(fld_sep)
        fld_run._r.append(fld_end)


def _set_borderless_table_xml(tbl) -> None:
    """Ẩn hoàn toàn khung viền bảng (dùng cho bảng Quốc hiệu - Tiêu ngữ và bảng Nơi nhận - Chữ ký)."""
    tbl_pr = tbl._tbl.tblPr
    old_borders = tbl_pr.find(qn("w:tblBorders"))
    if old_borders is not None:
        tbl_pr.remove(old_borders)
    borders = OxmlElement("w:tblBorders")
    for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
        el = OxmlElement(f"w:{edge}")
        el.set(qn("w:val"), "none")
        el.set(qn("w:sz"), "0")
        el.set(qn("w:space"), "0")
        el.set(qn("w:color"), "auto")
        borders.append(el)
    tbl_pr.append(borders)


def _set_cell_padding_dxa(cell, top: int = 0, bottom: int = 0, left: int = 40, right: int = 40) -> None:
    tc_pr = cell._tc.get_or_add_tcPr()
    old_mar = tc_pr.find(qn("w:tcMar"))
    if old_mar is not None:
        tc_pr.remove(old_mar)
    tc_mar = OxmlElement("w:tcMar")
    for side, val in (("top", top), ("bottom", bottom), ("left", left), ("right", right)):
        node = OxmlElement(f"w:{side}")
        node.set(qn("w:w"), str(val))
        node.set(qn("w:type"), "dxa")
        tc_mar.append(node)
    tc_pr.append(tc_mar)


def _add_centered_horizontal_rule(
    container,
    container_width_mm: float,
    rule_width_mm: float,
    space_after_pt: float = 4.0,
) -> None:
    """
    Vẽ đường kẻ ngang liền nét chuẩn Nghị định 30 bằng viền dưới đoạn văn căn đối xứng (không dùng VML trôi toạ độ).
    Hiển thị chính xác 100% trên mọi phiên bản Microsoft Word, LibreOffice và xuất PDF.
    """
    indent_mm = max(0.0, (container_width_mm - rule_width_mm) / 2.0)
    p = container.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pf = p.paragraph_format
    pf.left_indent = Mm(indent_mm)
    pf.right_indent = Mm(indent_mm)
    pf.first_line_indent = Pt(0)
    pf.space_before = Pt(0)
    pf.space_after = Pt(space_after_pt)
    pf.line_spacing = 0.35

    r = p.add_run("")
    set_vietnamese_font(r, size_pt=2)

    p_pr = p._p.get_or_add_pPr()
    p_bdr = OxmlElement("w:pBdr")
    bottom = OxmlElement("w:bottom")
    bottom.set(qn("w:val"), "single")
    bottom.set(qn("w:sz"), "6")  # 0.75pt thanh mảnh chuẩn in hành chính
    bottom.set(qn("w:space"), "1")
    bottom.set(qn("w:color"), "000000")
    p_bdr.append(bottom)
    p_pr.append(p_bdr)


def _reset_para(p, align=WD_ALIGN_PARAGRAPH.CENTER, before_pt: float = 0, after_pt: float = 1, line_sp: float = 1.1):
    p.alignment = align
    pf = p.paragraph_format
    pf.left_indent = Pt(0)
    pf.right_indent = Pt(0)
    pf.first_line_indent = Pt(0)
    pf.space_before = Pt(before_pt)
    pf.space_after = Pt(after_pt)
    pf.line_spacing = line_sp
    return p


def build_nd30_docx(spec: Dict[str, Any], output_path: Path) -> Path:
    """
    Dựng tệp Word (.docx) hoàn chỉnh từ từ điển cấu trúc `spec` theo đúng Phụ lục I - Nghị định 30/2020/NĐ-CP.
    """
    doc = Document()
    _configure_nd30_page_and_numbering(doc)

    # Chuẩn hóa dữ liệu đầu vào
    loai_vb = str(spec.get("loai_van_ban") or "").strip().upper()
    is_cong_van = loai_vb in ("CÔNG VĂN", "CONG VAN")
    is_quyet_dinh = loai_vb in ("QUYẾT ĐỊNH", "QUYET DINH")

    cq_chu_quan = str(spec.get("co_quan_chu_quan") or "").strip()
    cq_ban_hanh = str(spec.get("co_quan_ban_hanh") or "TRƯỜNG ĐẠI HỌC\nKINH TẾ CÔNG NGHIỆP LONG AN").strip()

    # Tránh lặp tên Trường ở cả chủ quản và ban hành
    if cq_chu_quan and cq_chu_quan.replace("\n", " ").upper() == cq_ban_hanh.replace("\n", " ").upper():
        cq_chu_quan = "BỘ GIÁO DỤC VÀ ĐÀO TẠO"

    so_ky_hieu = str(spec.get("so_ky_hieu") or "").strip()
    if not so_ky_hieu:
        so_ky_hieu = "Số: ....../DLA" if is_cong_van else "Số: ....../......"
    elif not so_ky_hieu.lower().startswith("số"):
        so_ky_hieu = f"Số: {so_ky_hieu}"

    dia_danh_ngay = str(spec.get("dia_danh_ngay_thang") or "Tây Ninh, ngày .... tháng .... năm 202...").strip()
    trich_yeu = str(spec.get("trich_yeu") or "").strip()

    # 1. KHUNG ĐẦU VĂN BẢN (Bảng 2 cột ẩn viền: Trái 73mm | Phải 92mm = 165mm)
    left_w, right_w = 73.0, 92.0
    hdr_tbl = doc.add_table(rows=1, cols=2)
    hdr_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    hdr_tbl.autofit = False
    _set_borderless_table_xml(hdr_tbl)

    c_left = hdr_tbl.cell(0, 0)
    c_right = hdr_tbl.cell(0, 1)
    c_left.width = Mm(left_w)
    c_right.width = Mm(right_w)
    c_left.vertical_alignment = WD_ALIGN_VERTICAL.TOP
    c_right.vertical_alignment = WD_ALIGN_VERTICAL.TOP
    _set_cell_padding_dxa(c_left, top=0, bottom=0, left=20, right=40)
    _set_cell_padding_dxa(c_right, top=0, bottom=0, left=40, right=20)

    # Cột trái: Cơ quan chủ quản (12pt đứng) + Cơ quan ban hành (12pt ĐẬM) + đường kẻ 1/3-1/2 + Số ký hiệu (13pt)
    used_first_left = False
    if cq_chu_quan:
        for ln in [x.strip() for x in cq_chu_quan.replace("\\n", "\n").split("\n") if x.strip()]:
            lp = c_left.paragraphs[0] if not used_first_left else c_left.add_paragraph()
            used_first_left = True
            _reset_para(lp, WD_ALIGN_PARAGRAPH.CENTER, before_pt=0, after_pt=1, line_sp=1.08)
            r = lp.add_run(ln.upper())
            set_vietnamese_font(r, size_pt=12, bold=False)

    bh_lines = [x.strip() for x in cq_ban_hanh.replace("\\n", "\n").split("\n") if x.strip()]
    for ln in bh_lines:
        lp = c_left.paragraphs[0] if not used_first_left else c_left.add_paragraph()
        used_first_left = True
        _reset_para(lp, WD_ALIGN_PARAGRAPH.CENTER, before_pt=0, after_pt=1, line_sp=1.08)
        r = lp.add_run(ln.upper())
        set_vietnamese_font(r, size_pt=12, bold=True)

    # Đường kẻ dưới tên cơ quan ban hành (~28mm = ~40% độ dài dòng chữ)
    _add_centered_horizontal_rule(c_left, container_width_mm=left_w, rule_width_mm=28.0, space_after_pt=4.0)

    p_so = c_left.add_paragraph()
    _reset_para(p_so, WD_ALIGN_PARAGRAPH.CENTER, before_pt=1, after_pt=2, line_sp=1.1)
    r_so = p_so.add_run(so_ky_hieu)
    set_vietnamese_font(r_so, size_pt=13, bold=False)

    # Nếu là Công văn: đặt trích yếu "V/v ..." ngay dưới Số/Ký hiệu (12pt căn giữa)
    if is_cong_van and trich_yeu:
        vv_txt = trich_yeu
        if not re.match(r"^(v/v|về việc)\b", vv_txt.lower()):
            vv_txt = f"V/v {vv_txt[0].lower() + vv_txt[1:]}" if len(vv_txt) > 1 else f"V/v {vv_txt}"
        elif vv_txt.lower().startswith("về việc "):
            vv_txt = "V/v " + vv_txt[8:].strip()
        p_vv = c_left.add_paragraph()
        _reset_para(p_vv, WD_ALIGN_PARAGRAPH.CENTER, before_pt=1, after_pt=2, line_sp=1.08)
        r_vv = p_vv.add_run(vv_txt)
        set_vietnamese_font(r_vv, size_pt=12, bold=False)

    # Cột phải: Quốc hiệu (12pt ĐẬM) + Tiêu ngữ (13pt ĐẬM) + đường kẻ bằng độ dài Tiêu ngữ (~55mm) + Ngày tháng (13pt nghiêng)
    rp_qh = _reset_para(c_right.paragraphs[0], WD_ALIGN_PARAGRAPH.CENTER, before_pt=0, after_pt=1, line_sp=1.08)
    r_qh = rp_qh.add_run("CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM")
    set_vietnamese_font(r_qh, size_pt=12, bold=True)

    rp_tn = _reset_para(c_right.add_paragraph(), WD_ALIGN_PARAGRAPH.CENTER, before_pt=1, after_pt=1, line_sp=1.08)
    r_tn = rp_tn.add_run("Độc lập - Tự do - Hạnh phúc")
    set_vietnamese_font(r_tn, size_pt=13, bold=True)

    _add_centered_horizontal_rule(c_right, container_width_mm=right_w, rule_width_mm=55.0, space_after_pt=5.0)

    rp_dt = _reset_para(c_right.add_paragraph(), WD_ALIGN_PARAGRAPH.CENTER, before_pt=2, after_pt=2, line_sp=1.1)
    r_dt = rp_dt.add_run(dia_danh_ngay)
    set_vietnamese_font(r_dt, size_pt=13, italic=True)

    # 2. TÊN LOẠI VĂN BẢN & TRÍCH YẾU (Đối với văn bản có tên loại)
    if not is_cong_van and loai_vb:
        p_title = doc.add_paragraph()
        _reset_para(p_title, WD_ALIGN_PARAGRAPH.CENTER, before_pt=12, after_pt=2, line_sp=1.15)
        p_title.paragraph_format.keep_with_next = True
        r_title = p_title.add_run(loai_vb)
        set_vietnamese_font(r_title, size_pt=14, bold=True)

        if trich_yeu:
            p_sub = doc.add_paragraph()
            _reset_para(p_sub, WD_ALIGN_PARAGRAPH.CENTER, before_pt=1, after_pt=2, line_sp=1.15)
            p_sub.paragraph_format.keep_with_next = True
            r_sub = p_sub.add_run(trich_yeu.replace("**", ""))
            set_vietnamese_font(r_sub, size_pt=13.5, bold=True)
            _add_centered_horizontal_rule(doc, container_width_mm=165.0, rule_width_mm=46.0, space_after_pt=6.0)

    # 3. KÍNH GỬI (Nếu có)
    kinh_gui_raw = spec.get("kinh_gui") or []
    if isinstance(kinh_gui_raw, str):
        kinh_gui_list = [x.strip() for x in kinh_gui_raw.replace("\\n", "\n").split("\n") if x.strip()]
    elif isinstance(kinh_gui_raw, list):
        kinh_gui_list = [str(x).strip() for x in kinh_gui_raw if str(x).strip()]
    else:
        kinh_gui_list = []

    if kinh_gui_list:
        if len(kinh_gui_list) == 1:
            clean_kg = re.sub(r"^(kính gửi\s*:\s*|-+\s*)", "", kinh_gui_list[0], flags=re.IGNORECASE).strip()
            p_kg = doc.add_paragraph()
            _reset_para(
                p_kg,
                WD_ALIGN_PARAGRAPH.CENTER,
                before_pt=10 if is_cong_van else 4,
                after_pt=6,
                line_sp=1.15,
            )
            r1 = p_kg.add_run("Kính gửi: ")
            set_vietnamese_font(r1, size_pt=13.5, bold=True)
            r2 = p_kg.add_run(clean_kg)
            set_vietnamese_font(r2, size_pt=13.5, bold=True)
        else:
            for idx, item in enumerate(kinh_gui_list):
                clean_kg = re.sub(r"^(kính gửi\s*:\s*|-+\s*)", "", item, flags=re.IGNORECASE).strip()
                if not clean_kg.endswith((";", ".")):
                    clean_kg += ";" if idx < len(kinh_gui_list) - 1 else "."
                p_kg = doc.add_paragraph()
                _reset_para(
                    p_kg,
                    WD_ALIGN_PARAGRAPH.LEFT,
                    before_pt=(10 if is_cong_van else 4) if idx == 0 else 1,
                    after_pt=6 if idx == len(kinh_gui_list) - 1 else 1,
                    line_sp=1.15,
                )
                if idx == 0:
                    p_kg.paragraph_format.left_indent = Mm(32)
                    r1 = p_kg.add_run("Kính gửi: ")
                    set_vietnamese_font(r1, size_pt=13.5, bold=True)
                    r2 = p_kg.add_run(f"- {clean_kg}")
                    set_vietnamese_font(r2, size_pt=13.5, bold=True)
                else:
                    p_kg.paragraph_format.left_indent = Mm(54)
                    r2 = p_kg.add_run(f"- {clean_kg}")
                    set_vietnamese_font(r2, size_pt=13.5, bold=True)

    # 4. THẨM QUYỀN & CĂN CỨ BAN HÀNH (Chuẩn riêng cho QUYẾT ĐỊNH hoặc văn bản có Căn cứ)
    can_cu_raw = spec.get("can_cu") or []
    if isinstance(can_cu_raw, str):
        can_cu_list = [x.strip() for x in can_cu_raw.replace("\\n", "\n").split("\n") if x.strip()]
    elif isinstance(can_cu_raw, list):
        can_cu_list = [str(x).strip() for x in can_cu_raw if str(x).strip()]
    else:
        can_cu_list = []

    if is_quyet_dinh:
        tham_quyen = str(
            spec.get("tham_quyen_ban_hanh")
            or "HIỆU TRƯỞNG TRƯỜNG ĐẠI HỌC KINH TẾ CÔNG NGHIỆP LONG AN"
        ).strip().upper()
        p_tq = doc.add_paragraph()
        _reset_para(p_tq, WD_ALIGN_PARAGRAPH.CENTER, before_pt=6, after_pt=6, line_sp=1.15)
        p_tq.paragraph_format.keep_with_next = True
        r_tq = p_tq.add_run(tham_quyen)
        set_vietnamese_font(r_tq, size_pt=13.5, bold=True)

    for idx, cc in enumerate(can_cu_list):
        clean_cc = re.sub(r"^[-+•]\s*", "", cc).strip()
        if not clean_cc.lower().startswith("căn cứ"):
            clean_cc = f"Căn cứ {clean_cc}"
        if not clean_cc.endswith((";", ".")):
            clean_cc += ";" if (is_quyet_dinh or idx < len(can_cu_list) - 1) else "."
        p_cc = doc.add_paragraph()
        _reset_para(p_cc, WD_ALIGN_PARAGRAPH.JUSTIFY, before_pt=2, after_pt=3, line_sp=1.18)
        p_cc.paragraph_format.first_line_indent = Mm(12.7)
        add_inline_formatted_runs(p_cc, clean_cc, size_pt=13, base_italic=True)

    if is_quyet_dinh:
        p_qd_lbl = doc.add_paragraph()
        _reset_para(p_qd_lbl, WD_ALIGN_PARAGRAPH.CENTER, before_pt=6, after_pt=6, line_sp=1.15)
        p_qd_lbl.paragraph_format.keep_with_next = True
        r_qd_lbl = p_qd_lbl.add_run("QUYẾT ĐỊNH:")
        set_vietnamese_font(r_qd_lbl, size_pt=14, bold=True)

    # 5. PHẦN NỘI DUNG VĂN BẢN & BẢNG BIỂU ĐỘNG
    noi_dung = str(spec.get("noi_dung") or "").replace("\\n", "\n").strip()
    segments = _split_text_and_markdown_tables(noi_dung)

    roman_heading_re = re.compile(r"^(?:PHẦN|CHƯƠNG|MỤC)?\s*[IVXLCDM]+\.\s+.+", re.IGNORECASE)
    arabic_heading_re = re.compile(r"^\d+(?:\.\d+){0,2}\.\s+.+")
    dieu_re = re.compile(r"^(Điều\s+\d+[\.:])\s*(.*)$", re.IGNORECASE)
    bullet_re = re.compile(r"^([-–+•])\s+(.+)$")

    for kind, payload in segments:
        if kind == "table":
            # Thêm khoảng đệm nhỏ trước và sau bảng để bố cục thoáng đẹp
            build_native_word_table(doc, payload, total_width_mm=165.0)
            p_sp = doc.add_paragraph()
            _reset_para(p_sp, WD_ALIGN_PARAGRAPH.LEFT, before_pt=0, after_pt=2, line_sp=0.4)
            r_sp = p_sp.add_run("")
            set_vietnamese_font(r_sp, size_pt=3)
            continue

        for raw_ln in payload:
            ln = raw_ln.strip()
            if not ln:
                continue

            # Gỡ tiền tố Markdown Heading #, ##, ###
            md_level = 0
            if ln.startswith("### "):
                md_level = 3
                ln = ln[4:].strip()
            elif ln.startswith("## "):
                md_level = 2
                ln = ln[3:].strip()
            elif ln.startswith("# "):
                md_level = 1
                ln = ln[2:].strip()

            clean_unbold = ln.strip("*").strip()

            # Trường hợp 1: Điều 1., Điều 2. trong Quyết định / Quy chế / Hợp đồng
            m_dieu = dieu_re.match(clean_unbold)
            if m_dieu:
                p = doc.add_paragraph()
                _reset_para(p, WD_ALIGN_PARAGRAPH.JUSTIFY, before_pt=5, after_pt=3, line_sp=1.2)
                p.paragraph_format.first_line_indent = Mm(12.7)
                r_d = p.add_run(m_dieu.group(1) + " ")
                set_vietnamese_font(r_d, size_pt=13, bold=True)
                rest_d = m_dieu.group(2).strip()
                # Nếu tiêu đề Điều ngắn (<= 115 ký tự và không có dấu chấm giữa chừng) -> in đậm tiêu đề Điều
                if rest_d and len(rest_d) <= 115 and ". " not in rest_d:
                    add_inline_formatted_runs(p, rest_d, size_pt=13, base_bold=True)
                else:
                    add_inline_formatted_runs(p, rest_d, size_pt=13, base_bold=False)
                continue

            # Trường hợp 2: Mục lớn La Mã (I. ..., II. ...) hoặc # / ##
            if md_level in (1, 2) or roman_heading_re.match(clean_unbold):
                p = doc.add_paragraph()
                _reset_para(p, WD_ALIGN_PARAGRAPH.LEFT, before_pt=7, after_pt=3, line_sp=1.2)
                p.paragraph_format.keep_with_next = True
                heading_txt = clean_unbold.upper() if roman_heading_re.match(clean_unbold) or md_level == 1 else clean_unbold
                add_inline_formatted_runs(p, heading_txt, size_pt=13, base_bold=True)
                continue

            # Trường hợp 3: Tiểu mục 1., 1.1., 2. (ngắn gọn là tiêu đề mục) hoặc ###
            if md_level == 3 or (arabic_heading_re.match(clean_unbold) and len(clean_unbold) <= 120):
                p = doc.add_paragraph()
                _reset_para(p, WD_ALIGN_PARAGRAPH.LEFT, before_pt=5, after_pt=2.5, line_sp=1.2)
                p.paragraph_format.first_line_indent = Mm(12.7)
                p.paragraph_format.keep_with_next = True
                add_inline_formatted_runs(p, clean_unbold, size_pt=13, base_bold=True, base_italic=(md_level == 3))
                continue

            # Trường hợp 4: Dòng gạch đầu dòng (- ..., + ...)
            m_bul = bullet_re.match(ln)
            if m_bul:
                marker, b_body = m_bul.group(1), m_bul.group(2).strip()
                if marker in ("•", "–"):
                    marker = "-"
                p = doc.add_paragraph()
                _reset_para(p, WD_ALIGN_PARAGRAPH.JUSTIFY, before_pt=2, after_pt=2.5, line_sp=1.2)
                if marker == "+":
                    p.paragraph_format.left_indent = Mm(17.0)
                    p.paragraph_format.first_line_indent = Mm(-4.3)
                else:
                    p.paragraph_format.left_indent = Mm(12.7)
                    p.paragraph_format.first_line_indent = Mm(-4.2)
                add_inline_formatted_runs(p, f"{marker} {b_body}", size_pt=13)
                continue

            # Trường hợp 5: Đoạn văn hành chính chuẩn (căn đều 2 biên, thụt đầu dòng 1.27cm theo NĐ30)
            p = doc.add_paragraph()
            _reset_para(p, WD_ALIGN_PARAGRAPH.JUSTIFY, before_pt=2.5, after_pt=3.5, line_sp=1.2)
            p.paragraph_format.first_line_indent = Mm(12.7)
            add_inline_formatted_runs(p, ln, size_pt=13)

    # 6. KHỐI NƠI NHẬN (12pt đậm nghiêng + 11pt đứng) & QUYỀN HẠN, CHỨC VỤ CHỮ KÝ (13pt ĐẬM)
    noi_nhan_raw = spec.get("noi_nhan") or ["- Như trên;", "- Lưu: VT."]
    if isinstance(noi_nhan_raw, str):
        noi_nhan_list = [x.strip() for x in noi_nhan_raw.replace("\\n", "\n").split("\n") if x.strip()]
    elif isinstance(noi_nhan_raw, list):
        noi_nhan_list = [str(x).strip() for x in noi_nhan_raw if str(x).strip()]
    else:
        noi_nhan_list = ["- Như trên;", "- Lưu: VT."]

    chuc_vu_ky = str(spec.get("chuc_vu_ky") or "HIỆU TRƯỞNG").strip()
    nguoi_ky = str(spec.get("nguoi_ky") or "").strip()

    # Đoạn đệm nhỏ giữ khối chữ ký gắn với phần cuối văn bản
    ftr_tbl = doc.add_table(rows=1, cols=2)
    ftr_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    ftr_tbl.autofit = False
    _set_borderless_table_xml(ftr_tbl)

    tr_ftr = ftr_tbl.rows[0]._tr.get_or_add_trPr()
    tr_ftr.append(OxmlElement("w:cantSplit"))

    f_left = ftr_tbl.cell(0, 0)
    f_right = ftr_tbl.cell(0, 1)
    f_left.width = Mm(78.0)
    f_right.width = Mm(87.0)
    f_left.vertical_alignment = WD_ALIGN_VERTICAL.TOP
    f_right.vertical_alignment = WD_ALIGN_VERTICAL.TOP
    _set_cell_padding_dxa(f_left, top=120, bottom=0, left=20, right=40)
    _set_cell_padding_dxa(f_right, top=120, bottom=0, left=40, right=20)

    # Cột trái: Nơi nhận (12pt đậm nghiêng) + danh sách nơi nhận (11pt đứng)
    p_nn_hdr = _reset_para(f_left.paragraphs[0], WD_ALIGN_PARAGRAPH.LEFT, before_pt=4, after_pt=2, line_sp=1.1)
    r_nn_hdr = p_nn_hdr.add_run("Nơi nhận:")
    set_vietnamese_font(r_nn_hdr, size_pt=12, bold=True, italic=True)

    for idx, nn in enumerate(noi_nhan_list):
        clean_nn = nn.strip()
        if clean_nn.lower().startswith("nơi nhận"):
            continue
        if not clean_nn.startswith("-"):
            clean_nn = f"- {clean_nn}"
        if not clean_nn.endswith((";", ".")):
            clean_nn += "." if (idx == len(noi_nhan_list) - 1 or clean_nn.lower().startswith("- lưu")) else ";"
        p_nn = _reset_para(f_left.add_paragraph(), WD_ALIGN_PARAGRAPH.LEFT, before_pt=0.5, after_pt=1, line_sp=1.08)
        r_nn = p_nn.add_run(clean_nn)
        set_vietnamese_font(r_nn, size_pt=11, bold=False)

    # Cột phải: Chức vụ người ký (13pt IN HOA ĐẬM) + khoảng trống đóng dấu/ký + Họ tên người ký (13pt ĐẬM)
    cv_lines = [x.strip() for x in chuc_vu_ky.replace("\\n", "\n").split("\n") if x.strip()]
    for idx, cv_ln in enumerate(cv_lines):
        p_cv = f_right.paragraphs[0] if idx == 0 else f_right.add_paragraph()
        _reset_para(p_cv, WD_ALIGN_PARAGRAPH.CENTER, before_pt=4 if idx == 0 else 1, after_pt=1, line_sp=1.1)
        r_cv = p_cv.add_run(cv_ln.upper())
        set_vietnamese_font(r_cv, size_pt=13, bold=True)

    # Khoảng trống chuẩn để ký và đóng dấu (3 dòng ~ 36pt)
    for _ in range(3):
        p_blank = _reset_para(f_right.add_paragraph(), WD_ALIGN_PARAGRAPH.CENTER, before_pt=0, after_pt=0, line_sp=1.15)
        r_b = p_blank.add_run(" ")
        set_vietnamese_font(r_b, size_pt=12)

    if nguoi_ky and not any(k in nguoi_ky.lower() for k in ("[", "...", "điền")):
        p_nk = _reset_para(f_right.add_paragraph(), WD_ALIGN_PARAGRAPH.CENTER, before_pt=2, after_pt=2, line_sp=1.1)
        r_nk = p_nk.add_run(nguoi_ky.replace("**", "").strip())
        set_vietnamese_font(r_nk, size_pt=13, bold=True)

    output_path.parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(output_path))
    return output_path


def markdown_to_docx(input_path: Path, output_path: Path) -> None:
    """Chuyển tệp Markdown (.md) sang tệp Word (.docx) chuẩn khổ A4 Nghị định 30/2020/NĐ-CP."""
    text = input_path.read_text(encoding="utf-8-sig")
    lines = [ln.strip() for ln in text.splitlines() if ln.strip()]
    title = ""
    body_text = text
    if lines and lines[0].startswith("# "):
        title = lines[0][2:].strip()
        first_idx = text.find(lines[0])
        body_text = text[first_idx + len(lines[0]) :].strip()

    spec = {
        "co_quan_chu_quan": "BỘ GIÁO DỤC VÀ ĐÀO TẠO",
        "co_quan_ban_hanh": "TRƯỜNG ĐẠI HỌC\nKINH TẾ CÔNG NGHIỆP LONG AN",
        "so_ky_hieu": "Số: ....../DLA",
        "dia_danh_ngay_thang": "Tây Ninh, ngày .... tháng .... năm 202...",
        "loai_van_ban": title.upper() if title and len(title) <= 30 else "VĂN BẢN",
        "trich_yeu": title if title and len(title) > 30 else "",
        "noi_dung": body_text,
        "noi_nhan": ["- Như trên;", "- Lưu: VT."],
        "chuc_vu_ky": "HIỆU TRƯỞNG",
        "nguoi_ky": "",
    }
    build_nd30_docx(spec, output_path)
    print(f"[OK] Đã xuất file Word chuẩn thể thức Nghị định 30/2020/NĐ-CP tại: {output_path}")


if __name__ == "__main__":
    if len(sys.argv) < 2:
        print("Cách dùng: python scripts/xuat_word.py <file_input.md> [file_output.docx]")
        sys.exit(1)
    src = Path(sys.argv[1])
    dst = Path(sys.argv[2]) if len(sys.argv) >= 3 else src.with_suffix(".docx")
    markdown_to_docx(src, dst)
