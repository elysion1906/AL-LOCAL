"""
Trích xuất nội dung và cấu trúc biểu mẫu văn bản hành chính DLA
Hỗ trợ: .docx, .pdf, .xlsx, .txt, .md
Giữ nguyên thứ tự đoạn văn, bảng (quốc hiệu, tiêu ngữ, chữ ký, bảng số liệu), header & footer.
"""

from pathlib import Path
from typing import Dict, Any, List
import re

SUPPORTED_EXTENSIONS = {".docx", ".pdf", ".xlsx", ".txt", ".md"}


def _iter_docx_blocks(doc):
    """Duyệt các đoạn văn (paragraph) và bảng (table) đúng thứ tự trong tài liệu Word."""
    from docx.document import Document as _Document
    from docx.oxml.text.paragraph import CT_P
    from docx.oxml.table import CT_Tbl
    from docx.table import Table
    from docx.text.paragraph import Paragraph

    parent_elm = doc.element.body if isinstance(doc, _Document) else doc._element
    for child in parent_elm.iterchildren():
        if isinstance(child, CT_P):
            yield ("paragraph", Paragraph(child, doc))
        elif isinstance(child, CT_Tbl):
            yield ("table", Table(child, doc))


def _table_to_markdown(table) -> str:
    """Chuyển bảng Word sang Markdown gọn gàng, giữ đầy đủ nội dung các ô."""
    rows_data: List[List[str]] = []
    for row in table.rows:
        cells = []
        for cell in row.cells:
            cell_text = " <br> ".join(
                p.text.strip() for p in cell.paragraphs if p.text.strip()
            )
            cell_text = cell_text.replace("|", "\\|")
            cells.append(cell_text)
        if any(c for c in cells):
            rows_data.append(cells)

    if not rows_data:
        return ""

    max_cols = max(len(r) for r in rows_data)
    normalized = [r + [""] * (max_cols - len(r)) for r in rows_data]

    lines = [
        "| " + " | ".join(normalized[0]) + " |",
        "| " + " | ".join(["---"] * max_cols) + " |",
    ]
    for r in normalized[1:]:
        lines.append("| " + " | ".join(r) + " |")
    return "\n".join(lines)


def extract_docx(filepath: Path) -> str:
    from docx import Document

    doc = Document(str(filepath))
    parts: List[str] = []

    # Trích xuất Header (nếu có)
    headers = []
    for section in doc.sections:
        if section.header:
            h_text = "\n".join(
                p.text.strip() for p in section.header.paragraphs if p.text.strip()
            )
            if h_text and h_text not in headers:
                headers.append(h_text)
    if headers:
        parts.append("### [PHẦN ĐẦU TRANG / HEADER]\n" + "\n".join(headers))

    # Trích xuất nội dung chính theo đúng thứ tự
    body_lines: List[str] = []
    for kind, block in _iter_docx_blocks(doc):
        if kind == "paragraph":
            text = block.text.strip()
            if text:
                style_name = (block.style.name or "").lower() if block.style else ""
                if "heading 1" in style_name:
                    body_lines.append(f"## {text}")
                elif "heading 2" in style_name:
                    body_lines.append(f"### {text}")
                else:
                    body_lines.append(text)
        elif kind == "table":
            md_tbl = _table_to_markdown(block)
            if md_tbl:
                body_lines.append(md_tbl)

    if body_lines:
        parts.append("\n\n".join(body_lines))

    # Trích xuất Footer (nếu có)
    footers = []
    for section in doc.sections:
        if section.footer:
            f_text = "\n".join(
                p.text.strip() for p in section.footer.paragraphs if p.text.strip()
            )
            if f_text and f_text not in footers:
                footers.append(f_text)
    if footers:
        parts.append("### [PHẦN CHÂN TRANG / FOOTER]\n" + "\n".join(footers))

    return "\n\n".join(parts).strip()


def extract_pdf(filepath: Path) -> str:
    from pypdf import PdfReader

    reader = PdfReader(str(filepath))
    pages: List[str] = []
    for idx, page in enumerate(reader.pages, start=1):
        txt = (page.extract_text() or "").strip()
        if txt:
            pages.append(f"--- Trang {idx} ---\n{txt}")
    return "\n\n".join(pages).strip()


def extract_xlsx(filepath: Path) -> str:
    import openpyxl

    wb = openpyxl.load_workbook(str(filepath), data_only=True)
    sections: List[str] = []
    for sheet_name in wb.sheetnames:
        ws = wb[sheet_name]
        rows = []
        for row in ws.iter_rows(values_only=True):
            vals = ["" if v is None else str(v).strip() for v in row]
            if any(vals):
                rows.append(vals)
        if not rows:
            continue
        max_cols = max(len(r) for r in rows)
        norm = [r + [""] * (max_cols - len(r)) for r in rows]
        md = [
            f"### Sheet: {sheet_name}",
            "| " + " | ".join(c.replace("|", "\\|") for c in norm[0]) + " |",
            "| " + " | ".join(["---"] * max_cols) + " |",
        ]
        for r in norm[1:]:
            md.append("| " + " | ".join(c.replace("|", "\\|") for c in r) + " |")
        sections.append("\n".join(md))
    return "\n\n".join(sections).strip()


def extract_text(filepath: Path) -> str:
    for enc in ("utf-8-sig", "utf-8", "cp1258", "latin-1"):
        try:
            return filepath.read_text(encoding=enc).strip()
        except UnicodeDecodeError:
            continue
    return filepath.read_text(encoding="utf-8", errors="replace").strip()


def parse_document(filepath: Path, category: str = "") -> Dict[str, Any]:
    """Đọc tệp và trả về nội dung đã chuẩn hóa + siêu dữ liệu biểu mẫu."""
    ext = filepath.suffix.lower()
    if ext == ".docx":
        content = extract_docx(filepath)
    elif ext == ".pdf":
        content = extract_pdf(filepath)
    elif ext == ".xlsx":
        content = extract_xlsx(filepath)
    elif ext in {".txt", ".md"}:
        content = extract_text(filepath)
    else:
        raise ValueError(f"Định dạng chưa hỗ trợ: {ext}")

    # Nhận diện loại văn bản: ưu tiên tên tệp (filepath.stem) trước để không bị tên thư mục gộp (vd 'To trinh _ ke hoach') làm lệch nhãn
    stem_low = filepath.stem.lower()
    sample = (category + " " + filepath.stem + " " + content[:500]).lower()
    doc_type = "Biểu mẫu văn bản"
    type_rules = [
        ("danh_muc", "Danh mục biểu mẫu"),
        ("phiếu trình", "Phiếu trình"),
        ("phieu_trinh", "Phiếu trình"),
        ("_pt_", "Phiếu trình"),
        ("tờ trình", "Tờ trình"),
        ("to trinh", "Tờ trình"),
        ("_ttr_", "Tờ trình"),
        ("kế hoạch", "Kế hoạch"),
        ("ke hoach", "Kế hoạch"),
        ("_kh_", "Kế hoạch"),
        ("quyết định", "Quyết định"),
        ("quyet dinh", "Quyết định"),
        ("quyet đinh", "Quyết định"),
        ("_qd", "Quyết định"),
        ("_qđ", "Quyết định"),
        ("qđ-", "Quyết định"),
        ("công văn", "Công văn"),
        ("cong van", "Công văn"),
        ("_cv_", "Công văn"),
        ("thông báo", "Thông báo"),
        ("thong bao", "Thông báo"),
        ("_tb_", "Thông báo"),
        ("biên bản", "Biên bản"),
        ("bien ban", "Biên bản"),
        ("_bb_", "Biên bản"),
        ("thư mời", "Thư mời"),
        ("thu moi", "Thư mời"),
        ("_tm_", "Thư mời"),
        ("thư cảm ơn", "Thư cảm ơn"),
        ("thu cam on", "Thư cảm ơn"),
        ("tường trình", "Bản tường trình"),
        ("tuong trinh", "Bản tường trình"),
        ("giấy khen", "Giấy khen"),
        ("giay_khen", "Giấy khen"),
        ("giấy xác nhận", "Giấy xác nhận"),
        ("gxn", "Giấy xác nhận"),
        ("đơn ", "Đơn từ"),
        ("don_", "Đơn từ"),
        ("don ", "Đơn từ"),
        ("-don ", "Đơn từ"),
        ("cam ket", "Đơn từ"),
        ("thuyết minh", "Thuyết minh đề tài NCKH"),
        ("thuyet minh", "Thuyết minh đề tài NCKH"),
        ("báo cáo", "Báo cáo"),
        ("bao cao", "Báo cáo"),
        ("bc ", "Báo cáo"),
        ("_bc_", "Báo cáo"),
        ("quy định", "Quy định"),
        ("quy chế", "Quy chế"),
    ]
    matched_stem = False
    for kw, label in type_rules:
        if kw in stem_low:
            doc_type = label
            matched_stem = True
            break
    if not matched_stem:
        for kw, label in type_rules:
            if kw in sample:
                doc_type = label
                break

    # Tìm các trường điền khuyết (placeholder) phổ biến trong mẫu
    placeholders = sorted(
        set(
            re.findall(r"(\[[^\[\]]{2,60}\]|\{\{[^\{\}]{2,60}\}\}|<[^<>]{2,40}>)", content)
        )
    )

    return {
        "filename": filepath.name,
        "stem": filepath.stem,
        "category": category or "Chung",
        "extension": ext,
        "doc_type": doc_type,
        "char_count": len(content),
        "placeholders": placeholders[:25],
        "content": content,
    }


def format_template_markdown(parsed: Dict[str, Any]) -> str:
    """Định dạng biểu mẫu thành tài liệu Markdown chuẩn để AI đọc trọn vẹn từng chi tiết."""
    ph_str = ", ".join(parsed["placeholders"]) if parsed["placeholders"] else "(Điền theo các dấu chấm ... hoặc thông tin tương ứng trong mẫu)"
    return (
        f"# BIỂU MẪU CHUẨN DLA: {parsed['stem']}\n\n"
        f"- **Nhóm nghiệp vụ:** `{parsed.get('category', 'Chung')}`\n"
        f"- **Tên tệp gốc:** `{parsed['filename']}`\n"
        f"- **Loại văn bản:** {parsed['doc_type']}\n"
        f"- **Các trường cần điền:** {ph_str}\n\n"
        f"## NỘI DUNG & BỐ CỤC NGUYÊN MẪU\n\n"
        f"{parsed['content']}\n"
    )
