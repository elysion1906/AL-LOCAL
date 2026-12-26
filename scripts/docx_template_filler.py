"""
Bộ xử lý biểu mẫu Word (.docx) V3 cho Trường Đại học Kinh tế Công nghiệp Long An (DLA).
Kiến trúc khóa định dạng XML 7 tầng:
1. Tách ô bảng đến từng dòng con (T{t}_R{r}_C{c}_P{p}) -> Khóa cứng các dòng Quốc hiệu, Tên Trường, Chữ ký cố định.
2. Bảo vệ tiêu đề 2 cột dùng dấu cách thủ công (P0 của các mẫu .doc cũ) -> thay tên Phòng/Khoa tại chỗ và cân bằng khoảng trắng.
3. Nhận diện tự động <w:numPr> / List Paragraph -> khử 100% lỗi lặp gạch đầu dòng (-  -) và phân cấp mục con (+ ).
4. Xóa sạch nền tô vàng hướng dẫn (<w:highlight>) trên toàn bộ tài liệu.
5. Bảo toàn khoảng trắng/tab đầu dòng (Kính gửi: - ..., ngày tháng) & xóa first_line_indent lệch trên tiêu đề căn giữa (CENTER).
6. Quét đồng bộ biến `don_vi`, `ky_hieu_don_vi` để không bao giờ sót [Tên đơn vị] / [Đơn vị], chuẩn hóa chỗ trống chấm (........).
7. Cắt dòng trống dư cuối trang để chống tràn sang trang 2 trắng.
"""

from copy import deepcopy
from pathlib import Path
from typing import Dict, List, Tuple, Optional, Any
import re
from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Mm, Pt
from docx.text.paragraph import Paragraph


BULLET_STRIP_RE = re.compile(r"^[-–—+•*]\s+")
CJK_STRAY_RE = re.compile(r"[\u3400-\u4dbf\u4e00-\u9fff\uf900-\ufaff]+")


def strip_stray_cjk(text: str) -> str:
    """Loại bỏ ký tự chữ Hán (nếu mô hình vô tình phát sinh) để đảm bảo kết quả 100% tiếng Việt."""
    cleaned = CJK_STRAY_RE.sub("", text or "")
    return re.sub(r"[ \t]{2,}", " ", cleaned)


def _paragraph_has_drawing(paragraph) -> bool:
    xml = paragraph._p.xml
    return ("<w:drawing" in xml) or ("<w:pict" in xml) or ("<v:shape" in xml)


def _is_spacebar_dual_header(text: str) -> bool:
    up = text.upper()
    return ("TRƯỜNG ĐẠI HỌC" in up) and ("CỘNG HÒA" in up)


def _paragraph_has_auto_bullet(paragraph) -> bool:
    """Kiểm tra đoạn văn có sẵn bullet/numbering tự động của Word (<w:numPr>) hoặc style List hay không."""
    ppr = paragraph._p.pPr
    if ppr is not None and ppr.numPr is not None:
        # Kiểm tra numId != 0 (numId=0 nghĩa là tắt numbering)
        num_id = ppr.numPr.find(qn("w:numId"))
        if num_id is None or num_id.get(qn("w:val")) != "0":
            return True
    st = paragraph.style
    while st is not None:
        try:
            st_ppr = st.element.pPr
            if st_ppr is not None and st_ppr.numPr is not None:
                num_id = st_ppr.numPr.find(qn("w:numId"))
                if num_id is None or num_id.get(qn("w:val")) != "0":
                    return True
        except Exception:
            pass
        st = getattr(st, "base_style", None)
    return False


def _remove_numpr_from_ppr(p_elm) -> None:
    """Tắt auto-bullet/numbering trên đoạn văn con vừa tách để không bị lặp bullet của đoạn cha."""
    ppr = p_elm.find(qn("w:pPr"))
    if ppr is None:
        ppr = OxmlElement("w:pPr")
        p_elm.insert(0, ppr)
    old_numpr = ppr.find(qn("w:numPr"))
    if old_numpr is not None:
        ppr.remove(old_numpr)
    # Đặt numId = 0 để chặn luôn numbering kế thừa từ List Paragraph style
    numpr = OxmlElement("w:numPr")
    num_id = OxmlElement("w:numId")
    num_id.set(qn("w:val"), "0")
    numpr.append(num_id)
    ppr.append(numpr)


def _run_color_hex(run) -> str:
    if run._r.rPr is None:
        return ""
    c = run._r.rPr.find(qn("w:color"))
    if c is None:
        return ""
    return (c.get(qn("w:val")) or "").strip().upper()


def _clean_rpr_highlights(rpr) -> None:
    """Xóa nền tô vàng (<w:highlight>) và màu chữ trắng ẩn / đỏ hướng dẫn (FFFFFF, FF0000) khỏi rPr."""
    if rpr is None:
        return
    for tag in ("w:highlight", "w:shd"):
        el = rpr.find(qn(tag))
        if el is not None:
            rpr.remove(el)
    col = rpr.find(qn("w:color"))
    if col is not None:
        cval = (col.get(qn("w:val")) or "").strip().upper()
        if cval in ("FFFFFF", "FF0000"):
            rpr.remove(col)


def _strip_all_document_highlights(doc: Document) -> None:
    """Quét toàn bộ tài liệu để gỡ sạch nền tô vàng hướng dẫn, ký tự 'T' màu trắng ẩn trong phôi cũ và dòng 'Lưu ý:' màu đỏ."""
    def _clean_p(p):
        # Xóa ký tự 'T' màu trắng ẩn (FFFFFF) có sẵn trước chữ 'Tây Ninh' trong 12 phôi mẫu cũ của DLA
        for idx, r in enumerate(p.runs):
            if _run_color_hex(r) == "FFFFFF" and r.text.strip() == "T":
                r.text = ""
                if idx + 1 < len(p.runs) and p.runs[idx + 1].text == " ":
                    p.runs[idx + 1].text = ""
        for r in p.runs:
            if r._r.rPr is not None:
                _clean_rpr_highlights(r._r.rPr)
        full = p.text
        if "T Tây Ninh," in full:
            for r in p.runs:
                if "T Tây Ninh," in r.text:
                    r.text = r.text.replace("T Tây Ninh,", "Tây Ninh,")

    # Xóa các đoạn ghi chú hướng dẫn màu đỏ thuần túy ('Lưu ý: ...') nếu còn sót trong mẫu kế hoạch sự kiện
    for p in list(doc.paragraphs):
        txt = (p.text or "").strip()
        if txt.lower().startswith("lưu ý:") and any(_run_color_hex(r) == "FF0000" for r in p.runs if r.text.strip()):
            p._p.getparent().remove(p._p)
            continue
        _clean_p(p)

    for tbl in doc.tables:
        seen = set()
        for row in tbl.rows:
            for cell in row.cells:
                if cell._tc in seen:
                    continue
                seen.add(cell._tc)
                for p in cell.paragraphs:
                    _clean_p(p)


def _get_template_rpr(paragraph):
    """Lấy rPr chuẩn của đoạn văn (ưu tiên run chữ dài nhất không phải ký tự trắng ẩn FFFFFF)."""
    valid_runs = [
        r for r in paragraph.runs
        if r.text.strip() and r._r.rPr is not None and _run_color_hex(r) != "FFFFFF"
    ]
    if valid_runs:
        best_run = max(valid_runs, key=lambda r: len(r.text.strip()))
        rpr = deepcopy(best_run._r.rPr)
        _clean_rpr_highlights(rpr)
        return rpr
    for r in paragraph.runs:
        if r.text.strip() and r._r.rPr is not None:
            rpr = deepcopy(r._r.rPr)
            _clean_rpr_highlights(rpr)
            return rpr
    if paragraph.runs and paragraph.runs[0]._r.rPr is not None:
        rpr = deepcopy(paragraph.runs[0]._r.rPr)
        _clean_rpr_highlights(rpr)
        return rpr
    return None


def _ensure_vietnamese_font(rpr) -> None:
    rfonts = rpr.find(qn("w:rFonts"))
    if rfonts is None:
        rfonts = OxmlElement("w:rFonts")
        rpr.insert(0, rfonts)
    fname = rfonts.get(qn("w:ascii")) or rfonts.get(qn("w:hAnsi")) or "Times New Roman"
    rfonts.set(qn("w:ascii"), fname)
    rfonts.set(qn("w:hAnsi"), fname)
    rfonts.set(qn("w:eastAsia"), fname)
    rfonts.set(qn("w:cs"), fname)


def _add_formatted_runs(paragraph, text: str, template_rpr) -> None:
    token_pattern = re.compile(r"(\*\*[^*]+\*\*|\*[^*\n]+\*)")
    parts = token_pattern.split(text)
    for part in parts:
        if not part:
            continue
        is_bold = False
        is_italic = False
        clean_text = part
        if part.startswith("**") and part.endswith("**") and len(part) > 4:
            is_bold = True
            clean_text = part[2:-2]
        elif part.startswith("*") and part.endswith("*") and len(part) > 2:
            is_italic = True
            clean_text = part[1:-1]

        run = paragraph.add_run(clean_text)
        rpr = deepcopy(template_rpr) if template_rpr is not None else OxmlElement("w:rPr")
        _clean_rpr_highlights(rpr)
        _ensure_vietnamese_font(rpr)
        if is_bold and rpr.find(qn("w:b")) is None:
            rpr.append(OxmlElement("w:b"))
        if is_italic and rpr.find(qn("w:i")) is None:
            rpr.append(OxmlElement("w:i"))
        if run._r.rPr is not None:
            run._r.remove(run._r.rPr)
        run._r.insert(0, rpr)


def _clear_paragraph_runs(paragraph) -> None:
    p_elm = paragraph._p
    for child in list(p_elm):
        if child.tag != qn("w:pPr"):
            p_elm.remove(child)


def _fix_centered_paragraph_indent(paragraph, in_table: bool = False) -> None:
    """Nếu đoạn ngoài bảng được căn giữa (CENTER) mà bị dính first_line_indent từ Normal -> xóa indent để căn giữa chuẩn."""
    if in_table:
        return
    if paragraph.alignment == WD_ALIGN_PARAGRAPH.CENTER:
        pf = paragraph.paragraph_format
        pf.first_line_indent = Pt(0)
        pf.left_indent = Pt(0)
        pf.right_indent = Pt(0)


def _polish_body_paragraph_spacing(paragraph, in_table: bool = False) -> None:
    if in_table:
        return
    pf = paragraph.paragraph_format
    if pf.line_spacing is None or (isinstance(pf.line_spacing, (int, float)) and pf.line_spacing <= 1.05):
        pf.line_spacing = 1.15
    if pf.space_after is None or pf.space_after.pt < 3:
        pf.space_after = Pt(3.5)


def _insert_sub_paragraph_after(
    ref_paragraph,
    text: str,
    template_rpr,
    parent_had_auto_bullet: bool,
    parent_had_literal_prefix: bool = False,
):
    """
    Chèn đoạn phụ ngay sau ref_paragraph:
    - Nếu đoạn cha có auto-bullet (<w:numPr>), gỡ <w:numPr> khỏi đoạn con và trình bày cấp 2 ('+ ...', thụt lề 1.25cm)
      để không bao giờ bị lặp bullet '-  -'!
    - Nếu đoạn cha đã có sẵn tiền tố '+ ' hoặc '- ' thủ công (parent_had_literal_prefix), giữ nguyên y hệt lề đoạn cha để thẳng hàng tuyệt đối!
    """
    new_p_elm = OxmlElement("w:p")
    ref_ppr = ref_paragraph._p.find(qn("w:pPr"))
    if ref_ppr is not None:
        new_p_elm.append(deepcopy(ref_ppr))

    clean_line = text.strip()
    is_bullet_line = bool(BULLET_STRIP_RE.match(clean_line))

    if parent_had_auto_bullet:
        _remove_numpr_from_ppr(new_p_elm)
        body_txt = BULLET_STRIP_RE.sub("", clean_line).strip()
        clean_line = f"+ {body_txt}"

    ref_paragraph._p.addnext(new_p_elm)
    new_para = Paragraph(new_p_elm, ref_paragraph._parent)

    if parent_had_auto_bullet:
        new_para.paragraph_format.left_indent = Pt(42)
        new_para.paragraph_format.first_line_indent = Pt(-12)
    elif is_bullet_line and not parent_had_literal_prefix:
        new_para.paragraph_format.left_indent = Pt(28)
        new_para.paragraph_format.first_line_indent = Pt(-12)

    _add_formatted_runs(new_para, clean_line, template_rpr)
    _polish_body_paragraph_spacing(new_para, in_table=False)
    return new_para


def _update_spacebar_dual_header_in_place(paragraph, don_vi: str) -> None:
    """
    Cập nhật tên đơn vị (vd: PHÒNG ĐÀO TẠO) ngay trong tiêu đề 2 cột dùng dấu cách thủ công (P0 của các mẫu .doc cũ)
    mà giữ nguyên tuyệt đối vị trí cột phải 'Độc lập – Tự do – Hạnh phúc' và 2 đường kẻ ngang VML!
    """
    if not don_vi:
        return
    dv_upper = don_vi.strip().upper()
    for idx, r in enumerate(paragraph.runs):
        if "PHÒNG/KHOA" in r.text.upper():
            old_len = len(r.text)
            r.text = dv_upper
            diff = len(dv_upper) - old_len
            # Cân bằng lại số dấu cách ở các run khoảng trắng kế tiếp để cột phải không bị xê dịch
            if diff > 0:
                rem = diff
                for nr in paragraph.runs[idx + 1 :]:
                    if nr.text and nr.text.strip() == "" and " " in nr.text:
                        take = min(len(nr.text) - 1, rem)
                        if take > 0:
                            nr.text = nr.text[:-take]
                            rem -= take
                        if rem <= 0:
                            break
            elif diff < 0:
                for nr in paragraph.runs[idx + 1 :]:
                    if nr.text and nr.text.strip() == "":
                        nr.text = nr.text + (" " * (-diff))
                        break
            return


def _is_markdown_table_line(line: str) -> bool:
    s = line.strip()
    return s.startswith("|") and s.endswith("|") and s.count("|") >= 2


def _parse_markdown_table_lines(table_lines: List[str]) -> List[List[str]]:
    parsed_rows: List[List[str]] = []
    for idx, tl in enumerate(table_lines):
        cells = [c.strip().replace("<br>", "\n").replace("<br/>", "\n") for c in tl.strip().strip("|").split("|")]
        if idx == 1 and all(not c.replace("-", "").replace(":", "").strip() for c in cells):
            continue
        if any(c.replace("-", "").replace(":", "").strip() for c in cells) or idx != 1:
            parsed_rows.append(cells)
    return parsed_rows


def _split_text_and_markdown_tables(raw_text: str) -> List[Tuple[str, Any]]:
    """
    Tách chuỗi văn bản có chứa bảng Markdown thành danh sách tuần tự:
      - ("text", [dòng 1, dòng 2, ...])
      - ("table", [[cột 1, cột 2, ...], ...])
    Nếu không có bảng Markdown hợp lệ (>= 2 dòng), trả về duy nhất 1 khối ("text", lines).
    """
    raw_lines = [ln.rstrip() for ln in raw_text.split("\n")]
    segments: List[Tuple[str, Any]] = []
    buf_text: List[str] = []
    i = 0
    n = len(raw_lines)
    while i < n:
        ln = raw_lines[i]
        if _is_markdown_table_line(ln):
            j = i
            tbl_block: List[str] = []
            while j < n and _is_markdown_table_line(raw_lines[j]):
                tbl_block.append(raw_lines[j].strip())
                j += 1
            parsed = _parse_markdown_table_lines(tbl_block) if len(tbl_block) >= 2 else []
            if len(parsed) >= 2:
                if buf_text:
                    segments.append(("text", buf_text))
                    buf_text = []
                segments.append(("table", parsed))
                i = j
                continue
        if ln.strip():
            buf_text.append(ln.strip())
        i += 1
    if buf_text:
        segments.append(("text", buf_text))
    return segments


def _set_table_grid_borders_xml(tbl) -> None:
    """Thiết lập viền khung đơn chuẩn in ấn 0.5pt trực tiếp trên XML (không phụ thuộc style 'Table Grid' của mẫu cũ)."""
    tbl_pr = tbl._tbl.tblPr
    old_borders = tbl_pr.find(qn("w:tblBorders"))
    if old_borders is not None:
        tbl_pr.remove(old_borders)
    borders = OxmlElement("w:tblBorders")
    for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
        el = OxmlElement(f"w:{edge}")
        el.set(qn("w:val"), "single")
        el.set(qn("w:sz"), "4")
        el.set(qn("w:space"), "0")
        el.set(qn("w:color"), "000000")
        borders.append(el)
    tbl_pr.append(borders)


def _set_cell_margins_and_shading(cell, fill_hex: Optional[str] = None) -> None:
    tc_pr = cell._tc.get_or_add_tcPr()
    old_mar = tc_pr.find(qn("w:tcMar"))
    if old_mar is not None:
        tc_pr.remove(old_mar)
    tc_mar = OxmlElement("w:tcMar")
    for side, dxa in (("top", "70"), ("bottom", "70"), ("left", "100"), ("right", "100")):
        node = OxmlElement(f"w:{side}")
        node.set(qn("w:w"), dxa)
        node.set(qn("w:type"), "dxa")
        tc_mar.append(node)
    tc_pr.append(tc_mar)

    if fill_hex:
        old_shd = tc_pr.find(qn("w:shd"))
        if old_shd is not None:
            tc_pr.remove(old_shd)
        shd = OxmlElement("w:shd")
        shd.set(qn("w:val"), "clear")
        shd.set(qn("w:color"), "auto")
        shd.set(qn("w:fill"), fill_hex)
        tc_pr.append(shd)


def _compute_smart_col_widths_mm(rows: List[List[str]], total_mm: float, cols: int) -> List[float]:
    if cols <= 0:
        return []
    weights = []
    headers = [rows[0][c].strip().lower() if c < len(rows[0]) else "" for c in range(cols)]
    for c in range(cols):
        h = headers[c]
        max_len = max((len(r[c].strip()) for r in rows if c < len(r)), default=4)
        if h in ("stt", "tt", "số tt"):
            w = 1.0
        elif any(k in h for k in ("đơn vị tính", "đvt", "số lượng", "sl")):
            w = 1.6
        elif any(k in h for k in ("thời gian", "thời hạn", "tiến độ", "ngày", "kinh phí", "thành tiền", "đơn giá", "số tiền")):
            w = 2.3
        else:
            w = max(2.2, min(6.5, max_len / 9.0))
        weights.append(w)
    s = sum(weights) or 1.0
    return [round(total_mm * w / s, 2) for w in weights]


def _guess_cell_alignment(col_idx: int, header_low: str, val: str) -> WD_ALIGN_PARAGRAPH:
    v = val.strip()
    if header_low in ("stt", "tt", "số tt") or re.fullmatch(r"\d{1,3}", v):
        return WD_ALIGN_PARAGRAPH.CENTER
    if re.fullmatch(r"[\d\.,]+(\s*(đ|đồng|vnđ|%))?", v.lower()):
        return WD_ALIGN_PARAGRAPH.RIGHT
    if re.fullmatch(r"\d{1,2}/\d{1,2}(/\d{2,4})?(\s*[-–]\s*\d{1,2}/\d{1,2}(/\d{2,4})?)?", v):
        return WD_ALIGN_PARAGRAPH.CENTER
    return WD_ALIGN_PARAGRAPH.LEFT


def build_native_word_table(doc: Document, parsed_rows: List[List[str]], total_width_mm: Optional[float] = None):
    """Dựng bảng Word thật chuẩn Nghị định 30/2020/NĐ-CP (Times New Roman 12pt, kẻ viền 0.5pt, lặp tiêu đề trang)."""
    cols = max(len(r) for r in parsed_rows)
    if total_width_mm is None:
        try:
            sec = doc.sections[0]
            total_width_mm = (sec.page_width - sec.left_margin - sec.right_margin) / Mm(1)
            if total_width_mm < 100 or total_width_mm > 260:
                total_width_mm = 165.0
        except Exception:
            total_width_mm = 165.0

    col_widths_mm = _compute_smart_col_widths_mm(parsed_rows, total_width_mm, cols)
    tbl = doc.add_table(rows=len(parsed_rows), cols=cols)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl.autofit = False
    _set_table_grid_borders_xml(tbl)

    headers_low = [parsed_rows[0][c].strip().lower() if c < len(parsed_rows[0]) else "" for c in range(cols)]

    base_rpr = OxmlElement("w:rPr")
    _ensure_vietnamese_font(base_rpr)
    sz = OxmlElement("w:sz")
    sz.set(qn("w:val"), "24")  # 12pt
    sz_cs = OxmlElement("w:szCs")
    sz_cs.set(qn("w:val"), "24")
    base_rpr.append(sz)
    base_rpr.append(sz_cs)

    for r_idx, row_vals in enumerate(parsed_rows):
        row = tbl.rows[r_idx]
        tr_pr = row._tr.get_or_add_trPr()
        tr_pr.append(OxmlElement("w:cantSplit"))
        if r_idx == 0:
            tr_pr.append(OxmlElement("w:tblHeader"))

        for c_idx in range(cols):
            val = row_vals[c_idx].strip() if c_idx < len(row_vals) else ""
            cell = row.cells[c_idx]
            cell.width = Mm(col_widths_mm[c_idx])
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            _set_cell_margins_and_shading(cell, fill_hex="F2F2F2" if r_idx == 0 else None)

            p = cell.paragraphs[0]
            _clear_paragraph_runs(p)
            p.paragraph_format.space_before = Pt(2)
            p.paragraph_format.space_after = Pt(2)
            p.paragraph_format.line_spacing = 1.1
            p.paragraph_format.first_line_indent = Pt(0)
            p.paragraph_format.left_indent = Pt(0)

            if r_idx == 0:
                p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                clean_hdr = val.replace("**", "")
                _add_formatted_runs(p, f"**{clean_hdr}**" if clean_hdr else "", base_rpr)
            else:
                p.alignment = _guess_cell_alignment(c_idx, headers_low[c_idx], val)
                cell_lines = [cl.strip() for cl in val.split("\n") if cl.strip()]
                for l_i, cl in enumerate(cell_lines):
                    if l_i > 0 and p.runs:
                        p.runs[-1].add_break()
                    _add_formatted_runs(p, cl, base_rpr)

    return tbl


def _insert_paragraph_after_element(doc: Document, anchor_elm, ref_ppr, text: str, template_rpr):
    new_p_elm = OxmlElement("w:p")
    if ref_ppr is not None:
        new_p_elm.append(deepcopy(ref_ppr))
        _remove_numpr_from_ppr(new_p_elm)
    anchor_elm.addnext(new_p_elm)
    new_para = Paragraph(new_p_elm, doc)
    if BULLET_STRIP_RE.match(text.strip()):
        new_para.paragraph_format.left_indent = Pt(28)
        new_para.paragraph_format.first_line_indent = Pt(-12)
    else:
        new_para.paragraph_format.left_indent = Pt(0)
    _add_formatted_runs(new_para, text.strip(), template_rpr)
    _polish_body_paragraph_spacing(new_para, in_table=False)
    return new_para


def _replace_paragraph_smart(paragraph, new_text: str, in_table: bool = False) -> None:
    """
    Thay nội dung 1 đoạn văn với đầy đủ bảo vệ XML:
    - Bảo vệ đoạn chứa hình vẽ/đường kẻ VML
    - Bảo toàn khoảng trắng/tab đầu dòng (leading_ws) và dấu '- ' / '+ ' đầu dòng gốc
    - Tự gỡ dấu '- ' trùng lặp nếu đoạn có sẵn <w:numPr> auto-bullet của Word
    - Căn giữa chuẩn cho tiêu đề CENTER (gỡ first_line_indent lệch)
    - Tự động chuyển bảng Markdown (| ... |) thành Bảng kẻ khung Word thật ngay đúng vị trí!
    """
    orig_raw = paragraph.text or ""
    if _is_spacebar_dual_header(orig_raw):
        return  # Được xử lý riêng qua _update_spacebar_dual_header_in_place

    # Kiểm tra nếu đoạn ngoài bảng có nhúng bảng Markdown (| Cột 1 | Cột 2 |)
    if not in_table and "|" in new_text and not _paragraph_has_drawing(paragraph):
        segments = _split_text_and_markdown_tables(new_text)
        if any(kind == "table" for kind, _ in segments):
            doc_obj = paragraph.part.document
            template_rpr = _get_template_rpr(paragraph)
            ref_ppr = deepcopy(paragraph._p.find(qn("w:pPr"))) if paragraph._p.find(qn("w:pPr")) is not None else None
            has_auto_bullet = _paragraph_has_auto_bullet(paragraph)
            orig_stripped = orig_raw.lstrip(" \t")
            orig_dash_prefix = "- " if orig_stripped.startswith("- ") else ("+ " if orig_stripped.startswith("+ ") else "")

            anchor_elm = paragraph._p
            used_first_para = False

            for kind, payload in segments:
                if kind == "text":
                    t_lines = payload
                    if not used_first_para:
                        first_ln = t_lines[0]
                        if has_auto_bullet:
                            first_ln = BULLET_STRIP_RE.sub("", first_ln).strip()
                        elif orig_dash_prefix and not BULLET_STRIP_RE.match(first_ln):
                            first_ln = orig_dash_prefix + first_ln
                        _clear_paragraph_runs(paragraph)
                        _add_formatted_runs(paragraph, first_ln, template_rpr)
                        _fix_centered_paragraph_indent(paragraph, in_table=False)
                        _polish_body_paragraph_spacing(paragraph, in_table=False)
                        cur_para = paragraph
                        used_first_para = True
                        for extra_ln in t_lines[1:]:
                            cur_para = _insert_sub_paragraph_after(
                                cur_para,
                                extra_ln,
                                template_rpr,
                                parent_had_auto_bullet=has_auto_bullet,
                                parent_had_literal_prefix=bool(orig_dash_prefix),
                            )
                        anchor_elm = cur_para._p
                    else:
                        for extra_ln in t_lines:
                            np = _insert_paragraph_after_element(doc_obj, anchor_elm, ref_ppr, extra_ln, template_rpr)
                            anchor_elm = np._p
                elif kind == "table":
                    tbl = build_native_word_table(doc_obj, payload)
                    anchor_elm.addnext(tbl._tbl)
                    anchor_elm = tbl._tbl

            if not used_first_para:
                # Nếu slot bắt đầu thẳng bằng bảng mà không có dòng dẫn -> gỡ đoạn placeholder rỗng ở trên
                parent = paragraph._p.getparent()
                if parent is not None:
                    parent.remove(paragraph._p)
            return

    m_ws = re.match(r"^([ \t]+)", orig_raw)
    leading_ws = m_ws.group(1) if m_ws else ""
    orig_stripped = orig_raw.lstrip(" \t")
    orig_dash_prefix = ""
    if orig_stripped.startswith("- "):
        orig_dash_prefix = "- "
    elif orig_stripped.startswith("+ "):
        orig_dash_prefix = "+ "

    has_auto_bullet = _paragraph_has_auto_bullet(paragraph)
    lines = [ln.strip() for ln in new_text.split("\n") if ln.strip()]
    if not lines:
        return

    # Xử lý dòng đầu tiên
    first_line = lines[0]
    if has_auto_bullet:
        # Đoạn đã có sẵn bullet tự động của Word -> tuyệt đối bỏ dấu '-', '+', '•' ở đầu để không bị '-  -'!
        first_line = BULLET_STRIP_RE.sub("", first_line).strip()
    else:
        # Nếu mẫu gốc có sẵn '- ' hoặc '+ ' (như '- Phòng ', '+ Ngày...') mà AI quên gõ -> tự khôi phục!
        if orig_dash_prefix and not BULLET_STRIP_RE.match(first_line):
            first_line = orig_dash_prefix + first_line
        # Khôi phục khoảng trắng/tab thụt đầu dòng gốc (như '\t- Trưởng phòng...' hoặc '              Tây Ninh...')
        if leading_ws and not in_table and len(lines) == 1 and not first_line.startswith((" ", "\t")):
            first_line = leading_ws + first_line

    # Sửa lỗi 'T Tây Ninh' hoặc 'T Long An' nếu AI chép nhầm từ mẫu gốc
    first_line = re.sub(r"^([ \t]*)T\s+(Tây Ninh|Long An)\b", r"\1\2", first_line)

    if _paragraph_has_drawing(paragraph):
        text_runs = [r for r in paragraph.runs if r.text and not ("<w:drawing" in r._r.xml or "<w:pict" in r._r.xml)]
        clean = first_line.replace("**", "").replace("*", "")
        if text_runs:
            text_runs[0].text = clean
            for r in text_runs[1:]:
                r.text = ""
        return

    template_rpr = _get_template_rpr(paragraph)
    _clear_paragraph_runs(paragraph)
    _add_formatted_runs(paragraph, first_line, template_rpr)
    _fix_centered_paragraph_indent(paragraph, in_table=in_table)

    if len(lines) == 1:
        if not in_table and (len(first_line) >= 55 or has_auto_bullet):
            _polish_body_paragraph_spacing(paragraph, in_table=False)
        return

    if not in_table:
        _polish_body_paragraph_spacing(paragraph, in_table=False)
        anchor = paragraph
        for extra_line in lines[1:]:
            if orig_dash_prefix and not has_auto_bullet and not BULLET_STRIP_RE.match(extra_line):
                extra_line = orig_dash_prefix + extra_line
            anchor = _insert_sub_paragraph_after(
                anchor,
                extra_line,
                template_rpr,
                parent_had_auto_bullet=has_auto_bullet,
                parent_had_literal_prefix=bool(orig_dash_prefix),
            )
    else:
        for extra_line in lines[1:]:
            if paragraph.runs:
                paragraph.runs[-1].add_break()
            _add_formatted_runs(paragraph, extra_line, template_rpr)


def _sanitize_filled_value(raw_val: str) -> str:
    val = strip_stray_cjk(str(raw_val)).replace("\\n", "\n").strip()
    m_br = re.match(r"^\[([^\]]{2,60})\]\s*[:\.\…]*\s+(.+)$", val, flags=re.DOTALL)
    if m_br:
        label, rest = m_br.group(1).strip(), m_br.group(2).strip()
        if label.lower() in ("kinh phí", "phân công nhân sự thực hiện", "nội dung đề xuất", "thời gian thực hiện"):
            val = f"**{label}:** {rest}"
        else:
            val = rest[0].upper() + rest[1:] if rest else val
    # Ở cuối câu văn dài đã hoàn chỉnh thì bỏ dấu ': ...' hoặc dãy chấm thừa; ở giữa câu giữ gọn '................'
    val = re.sub(r":\s*(\.{3,}|…+)\s*$", ".", val)
    val = re.sub(r"(\.{5,}|…{2,})\s*$", "", val)
    val = re.sub(r"(\.{5,}|…{2,})", "................", val)
    return val.strip()


def _apply_global_metadata_sweep(doc: Document, metadata: Dict[str, str]) -> None:
    """
    Quét toàn bộ tài liệu để thay sạch mọi biến [Tên đơn vị], [Đơn vị], Lưu:... còn sót
    và chuẩn hóa các chỗ trống còn thiếu thành dấu chấm gọn đẹp (không còn ngoặc vuông [...] lộ ra ngoài).
    """
    don_vi = (metadata.get("don_vi") or "").strip()
    ky_hieu = (metadata.get("ky_hieu_don_vi") or "").strip()

    def _sweep_para(p, in_table: bool):
        txt = p.text
        if not txt:
            return
        if _is_spacebar_dual_header(txt):
            if don_vi:
                _update_spacebar_dual_header_in_place(p, don_vi)
            return
        if _paragraph_has_drawing(p):
            return

        new_txt = txt
        if don_vi:
            new_txt = re.sub(r"\[(?:Tên đơn vị|Đơn vị|Đơn vị:[^\]]*|tên đơn vị)\]", don_vi, new_txt, flags=re.IGNORECASE)
            new_txt = re.sub(r"^(\s*ĐƠN VỊ:\s*)(?:…|\.{2,})\s*$", rf"\1{don_vi}", new_txt)
        if ky_hieu:
            new_txt = re.sub(r"(-?\s*Lưu:\s*)(?:VT,\s*)?(?:…\.?\s*\.?|\.{2,}|\[[^\]]+\])\.?", rf"\1VT, {ky_hieu}.", new_txt)
            new_txt = re.sub(r"(/(?:TTr|BC|KH|TB|QĐ|CV|BB|DLA)-)(?:…|\.{2,})", rf"\1{ky_hieu}", new_txt)

        # Thay mọi ngoặc vuông hướng dẫn hoặc dấu ??? còn sót thành dấu chấm điền tay lịch sự
        new_txt = re.sub(r"\[[^\]]{2,60}\]", "................", new_txt)
        new_txt = re.sub(r"\?{2,}", "......", new_txt)
        # Sửa lỗi 'Ông (bà).' -> 'Ông (bà) ................' và 'Người nhận đơn:.' -> 'Người nhận đơn: ................'
        new_txt = re.sub(r"(Ông \(bà\))\s*\.(?=\s)", r"\1 ................", new_txt)
        new_txt = re.sub(r"(Người nhận đơn:)\s*\.", r"\1 ................", new_txt)

        if new_txt != txt:
            rpr = _get_template_rpr(p)
            _clear_paragraph_runs(p)
            _add_formatted_runs(p, new_txt, rpr)
        _fix_centered_paragraph_indent(p, in_table=in_table)

    for p in doc.paragraphs:
        _sweep_para(p, in_table=False)
    for tbl in doc.tables:
        seen = set()
        for row in tbl.rows:
            for cell in row.cells:
                if cell._tc in seen:
                    continue
                seen.add(cell._tc)
                for p in cell.paragraphs:
                    _sweep_para(p, in_table=True)


def _trim_trailing_whitespace_prevent_blank_page(doc: Document) -> None:
    """Xóa các đoạn trống thừa ở cuối tài liệu và dòng trống dư quá mức trong bảng chữ ký để không tràn sang trang 2 trắng."""
    body = doc.element.body
    p_tag = qn("w:p")
    # Xóa các đoạn rỗng nằm cuối cùng ngay trước sectPr
    children = [c for c in body.iterchildren() if c.tag != qn("w:sectPr")]
    while children and children[-1].tag == p_tag:
        last_p = Paragraph(children[-1], doc)
        if not last_p.text.strip() and not _paragraph_has_drawing(last_p):
            body.remove(children[-1])
            children.pop()
        else:
            break

    # Trong bảng chữ ký cuối cùng, giới hạn khoảng trống ký tên tối đa 3 dòng rỗng (tránh đẩy sang trang 2)
    if doc.tables:
        last_tbl = doc.tables[-1]
        seen = set()
        for row in last_tbl.rows:
            for cell in row.cells:
                if cell._tc in seen:
                    continue
                seen.add(cell._tc)
                # Xóa các đoạn rỗng nằm SAU dòng chữ cuối cùng của ô (vd sau tên PGS.TS. Lê Đình Tuấn)
                paras = list(cell.paragraphs)
                while len(paras) > 1 and not paras[-1].text.strip() and not _paragraph_has_drawing(paras[-1]):
                    cell._tc.remove(paras[-1]._p)
                    paras.pop()


def extract_editable_slots(docx_path: Path, max_slots: int = 140) -> List[Dict[str, Any]]:
    """
    Trích xuất từng đoạn văn & từng dòng con trong ô bảng:
      - P{p} : đoạn văn ngoài bảng
      - T{t}_R{r}_C{c}_P{p} : dòng thứ p bên trong ô bảng (t, r, c) -> khóa cứng các dòng tiêu đề cố định!
    """
    doc = Document(str(docx_path))
    slots: List[Dict[str, Any]] = []

    p_tag = qn("w:p")
    tbl_tag = qn("w:tbl")
    p_idx = 0
    t_idx = 0

    for child in doc.element.body.iterchildren():
        if child.tag == p_tag:
            if p_idx < len(doc.paragraphs):
                p = doc.paragraphs[p_idx]
                raw = p.text or ""
                txt = raw.strip()
                if txt and not _is_spacebar_dual_header(raw):
                    slots.append({
                        "id": f"P{p_idx}",
                        "text": txt,
                        "auto_bullet": _paragraph_has_auto_bullet(p),
                        "in_table": False,
                    })
            p_idx += 1
        elif child.tag == tbl_tag:
            if t_idx < len(doc.tables):
                tbl = doc.tables[t_idx]
                seen_tc = set()
                for r_idx, row in enumerate(tbl.rows):
                    for c_idx, cell in enumerate(row.cells):
                        tc = cell._tc
                        if tc in seen_tc:
                            continue
                        seen_tc.add(tc)
                        for cp_idx, cp in enumerate(cell.paragraphs):
                            txt = (cp.text or "").strip()
                            if txt:
                                slots.append({
                                    "id": f"T{t_idx}_R{r_idx}_C{c_idx}_P{cp_idx}",
                                    "text": txt,
                                    "auto_bullet": _paragraph_has_auto_bullet(cp),
                                    "in_table": True,
                                })
            t_idx += 1
        if len(slots) >= max_slots:
            break

    return slots


def get_fillable_slot_ids(slots: List[Dict[str, Any]]) -> List[str]:
    """
    Chỉ mở khóa đúng các dòng có chỗ trống/trường thông tin; KHÓA CỨNG Quốc hiệu, Tiêu ngữ, Tên Trường, Chữ ký cố định, Căn cứ pháp lý cố định.
    """
    locked_exact = {
        "bộ giáo dục và đào tạo",
        "trường đại học",
        "kinh tế công nghiệp long an",
        "trường đại học kinh tế công nghiệp long an",
        "cộng hòa xã hội chủ nghĩa việt nam",
        "độc lập - tự do - hạnh phúc",
        "độc lập – tự do – hạnh phúc",
        "tờ trình", "công văn", "quyết định", "thông báo", "đơn xin nghỉ phép",
        "biên bản họp", "kế hoạch", "trân trọng./.", "hiệu trưởng",
        "lãnh đạo đơn vị", "người viết đơn", "nơi nhận:", "- hiệu trưởng;",
        "- phòng tcth;", "- như trên;", "- lưu tcth.", "pgs.ts. lê đình tuấn",
        "phần giải quyết phòng tổ chức hành chính tổng hợp",
    }
    out = []
    for item in slots:
        sid = item["id"]
        txt = item["text"]
        low = txt.strip().lower()
        if low in locked_exact:
            continue
        # Khóa căn cứ pháp lý cố định đã có sẵn số quyết định & ngày tháng
        if low.startswith("căn cứ ") and not any(ch in txt for ch in ("...", "…", "[", "??")):
            continue
        # Khóa phần giải quyết dành cho phòng nhân sự ghi tay ở cuối đơn nghỉ phép
        if any(low.startswith(k) for k in ("ngày nhận đơn:", "phép năm:")):
            continue

        has_blank = (
            ("..." in txt)
            or ("…" in txt)
            or ("[" in txt)
            or ("??" in txt)
            or ("  /" in txt)
            or bool(re.search(r"ngày\s{2,}tháng", low))
            or bool(re.search(r"năm\s+202\s*$", low))
            or txt.rstrip().endswith(":")
            or low in ("- phòng", "- khoa", "phòng/khoa")
        )
        has_form_field = any(k in low for k in (
            "tôi tên", "đơn vị công tác", "chức vụ:", "lý do:", "số:", "đơn vị:", "phòng/khoa",
            "v/v", "về việc", "kính trình", "thời gian và tiến độ", "nội dung", "kinh phí",
            "phân công", "lưu:", "+ ngày", "+ lý do", "bàn giao công việc",
        ))
        if has_blank or has_form_field:
            out.append(sid)
    return out


def format_slots_for_prompt(docx_path: Path, slots: List[Dict[str, Any]]) -> str:
    lines = [f"TỆP WORD GỐC: `{docx_path.name}`", "CẤU TRÚC CÁC DÒNG TRONG MẪU GỐC (các dòng không gắn [CẦN ĐIỀN] đã được khóa cố định):"]
    fillable = set(get_fillable_slot_ids(slots))
    for item in slots:
        sid = item["id"]
        one_line = item["text"].replace("\n", " ")
        if len(one_line) > 350:
            one_line = one_line[:350] + "..."
        tags = []
        if sid in fillable:
            tags.append("[CẦN ĐIỀN]")
        if item.get("auto_bullet"):
            tags.append("[ĐÃ CÓ BULLET TỰ ĐỘNG - KHÔNG GÕ DẤU '-' Ở ĐẦU DÒNG 1]")
        tag_str = (" " + " ".join(tags)) if tags else ""
        lines.append(f"- `{sid}`{tag_str}: {one_line}")
    return "\n".join(lines)


def fill_docx_template(
    template_docx_path: Path,
    slot_updates: Dict[str, str],
    output_docx_path: Path,
    metadata: Optional[Dict[str, str]] = None,
) -> Path:
    doc = Document(str(template_docx_path))

    p_updates: List[Tuple[int, str]] = []
    tp_updates: List[Tuple[int, int, int, int, str]] = []
    tc_legacy_updates: List[Tuple[int, int, int, str]] = []

    for slot_id, raw_val in slot_updates.items():
        if raw_val is None:
            continue
        val = _sanitize_filled_value(str(raw_val))
        if not val:
            continue

        sid = slot_id.strip()
        m_p = re.fullmatch(r"P(\d+)", sid)
        if m_p:
            p_updates.append((int(m_p.group(1)), val))
            continue

        m_tp = re.fullmatch(r"T(\d+)_R(\d+)_C(\d+)_P(\d+)", sid)
        if m_tp:
            tp_updates.append((int(m_tp.group(1)), int(m_tp.group(2)), int(m_tp.group(3)), int(m_tp.group(4)), val))
            continue

        m_tc = re.fullmatch(r"T(\d+)_R(\d+)_C(\d+)", sid)
        if m_tc:
            tc_legacy_updates.append((int(m_tc.group(1)), int(m_tc.group(2)), int(m_tc.group(3)), val))

    # 1. Cập nhật từng dòng con cụ thể trong ô bảng (giữ nguyên tuyệt đối các dòng tiêu đề cố định khác trong cùng ô!)
    for t_idx, r_idx, c_idx, cp_idx, val in tp_updates:
        if 0 <= t_idx < len(doc.tables):
            tbl = doc.tables[t_idx]
            if 0 <= r_idx < len(tbl.rows) and 0 <= c_idx < len(tbl.rows[r_idx].cells):
                cell = tbl.rows[r_idx].cells[c_idx]
                if 0 <= cp_idx < len(cell.paragraphs):
                    # Trong ô bảng tiêu đề chỉ thay 1 dòng gọn, không chèn dòng phụ làm lệch ô
                    single_val = " ".join(ln.strip() for ln in val.split("\n") if ln.strip())
                    _replace_paragraph_smart(cell.paragraphs[cp_idx], single_val, in_table=True)

    # 2. Cập nhật các đoạn ngoài bảng theo thứ tự chỉ số GIẢM DẦN (tránh lệch chỉ số khi tách đoạn phụ!)
    p_updates.sort(key=lambda x: x[0], reverse=True)
    orig_paragraphs = list(doc.paragraphs)
    for p_idx, val in p_updates:
        if 0 <= p_idx < len(orig_paragraphs):
            _replace_paragraph_smart(orig_paragraphs[p_idx], val, in_table=False)

    # 3. Quét đồng bộ biến đơn vị, gỡ toàn bộ nền tô vàng hướng dẫn & cắt trang trắng dư
    _apply_global_metadata_sweep(doc, metadata or {})
    _strip_all_document_highlights(doc)
    _trim_trailing_whitespace_prevent_blank_page(doc)

    output_docx_path.parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(output_docx_path))
    return output_docx_path


def find_original_docx_from_parsed_md(md_path: Path, templates_root: Path) -> Optional[Path]:
    try:
        head = md_path.read_text(encoding="utf-8", errors="ignore")[:800]
        m_cat = re.search(r"\*\*Nhóm nghiệp vụ:\*\*\s*`([^`]+)`", head)
        m_fn = re.search(r"\*\*Tên tệp gốc:\*\*\s*`([^`]+)`", head)
        if m_fn:
            fname = m_fn.group(1).strip()
            if not fname.lower().endswith(".docx"):
                return None
            if m_cat and m_cat.group(1).strip() != "Chung":
                candidate = templates_root / Path(m_cat.group(1).strip()) / fname
                if candidate.exists():
                    return candidate
            for p in templates_root.rglob(fname):
                if p.is_file():
                    return p
    except Exception:
        pass
    return None
