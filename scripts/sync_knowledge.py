r"""
Script huấn luyện / đồng bộ tự động Biểu mẫu, Quy định và Tài liệu báo cáo
từ thư mục `E:\Al Local\kho-du-lieu\` lên Cổng DLA AI (Open WebUI).

Cách chạy:
    Nhấp đúp `train-bieu-mau.bat`
    hoặc chạy: python scripts/sync_knowledge.py [--force]
"""

import argparse
import hashlib
import json
import os
import sys
from pathlib import Path
from typing import Dict, List
from dotenv import load_dotenv

BASE_DIR = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(BASE_DIR / "scripts"))

from document_parser import (
    SUPPORTED_EXTENSIONS,
    format_template_markdown,
    parse_document,
)
from setup_dla_ai import (
    KB_BAO_CAO,
    KB_BIEU_MAU,
    KB_QUY_DINH,
    setup_portal,
)

load_dotenv(BASE_DIR / ".env")

KHO_DIR = BASE_DIR / "kho-du-lieu"
PARSED_TEMPLATES_DIR = BASE_DIR / "data" / "templates_parsed"
SYNC_STATE_FILE = BASE_DIR / "data" / "sync_state.json"

FOLDER_MAPPING = [
    ("bieu_mau", KHO_DIR / "01-bieu-mau-van-ban", KB_BIEU_MAU, True),
    ("quy_dinh", KHO_DIR / "02-quy-dinh-quy-che", KB_QUY_DINH, False),
    ("bao_cao", KHO_DIR / "03-bao-cao-tai-lieu", KB_BAO_CAO, False),
]


def file_sha256(path: Path) -> str:
    h = hashlib.sha256()
    with open(path, "rb") as f:
        for chunk in iter(lambda: f.read(65536), b""):
            h.update(chunk)
    return h.hexdigest()


def load_state() -> Dict:
    if SYNC_STATE_FILE.exists():
        try:
            return json.loads(SYNC_STATE_FILE.read_text(encoding="utf-8"))
        except Exception:
            return {}
    return {}


def save_state(state: Dict) -> None:
    SYNC_STATE_FILE.parent.mkdir(parents=True, exist_ok=True)
    SYNC_STATE_FILE.write_text(json.dumps(state, ensure_ascii=False, indent=2), encoding="utf-8")


def scan_folder(folder: Path) -> List[Path]:
    if not folder.exists():
        folder.mkdir(parents=True, exist_ok=True)
        return []
    files = []
    for p in sorted(folder.rglob("*")):
        if not p.is_file():
            continue
        if p.name.startswith("~$") or p.name.startswith("."):
            continue
        if p.suffix.lower() in SUPPORTED_EXTENSIONS:
            files.append(p)
    return files


def build_template_catalog_and_markdown(template_files: List[Path], template_root: Path) -> tuple[str, Dict[str, Path]]:
    """
    Trích xuất cấu trúc chuẩn của mọi biểu mẫu trong 01-bieu-mau-van-ban -> Markdown.
    Trả về:
      - catalog_markdown: danh mục phân theo nhóm nghiệp vụ (và kèm nguyên văn nếu gọn <= 12.000 ký tự)
      - parsed_md_map: ánh xạ path -> đường dẫn file .md đã chuẩn hóa (không trùng tên)
    """
    PARSED_TEMPLATES_DIR.mkdir(parents=True, exist_ok=True)
    parsed_items = []
    parsed_md_map: Dict[str, Path] = {}

    for src in template_files:
        try:
            rel = src.relative_to(template_root)
            category = "/".join(rel.parts[:-1]) if len(rel.parts) > 1 else "Chung"
            info = parse_document(src, category=category)
            md_content = format_template_markdown(info)
            # Tạo tên file .md duy nhất theo đường dẫn tương đối để không bao giờ ghi đè nhau
            safe_rel = "__".join(rel.with_suffix(".md").parts)
            safe_rel = safe_rel.replace(":", "_").replace("*", "_").replace("?", "_")
            md_path = PARSED_TEMPLATES_DIR / safe_rel
            md_path.write_text(md_content, encoding="utf-8")
            parsed_items.append((info, md_content))
            parsed_md_map[str(src)] = md_path
        except Exception as e:
            print(f"[WARN] Không thể trích xuất biểu mẫu '{src.name}': {e}")

    if not parsed_items:
        return "", parsed_md_map

    # Gom danh mục theo nhóm thư mục cấp 1 cho gọn và dễ tra cứu
    grouped: Dict[str, List[Dict]] = {}
    for info, _ in parsed_items:
        top_group = info["category"].split("/")[0] if info["category"] else "Chung"
        grouped.setdefault(top_group, []).append(info)

    catalog_lines = [f"Tổng số biểu mẫu chuẩn hiện hành của Trường DLA: **{len(parsed_items)} biểu mẫu**."]
    for grp, items in sorted(grouped.items()):
        catalog_lines.append(f"\n#### Nhóm `{grp}` ({len(items)} mẫu)")
        for info in items:
            catalog_lines.append(f"- `{info['stem']}` ({info['doc_type']}) — `{info['category']}`")
    catalog_md = "\n".join(catalog_lines)

    # Nếu tổng dung lượng các biểu mẫu <= 12.000 ký tự, nhúng trực tiếp nguyên văn vào System Prompt
    total_chars = sum(len(md) for _, md in parsed_items)
    if total_chars <= 12000:
        catalog_md += "\n\n### NGUYÊN VĂN CÁC BIỂU MẪU ĐÃ NẠP\n"
        for _, md in parsed_items:
            catalog_md += "\n---\n" + md
    else:
        catalog_md += (
            "\n\n*(Khi soạn thảo, BẮT BUỘC đối chiếu toàn văn biểu mẫu tương ứng "
            "trong Kho tri thức `DLA - Biểu mẫu văn bản` được gắn kèm để giữ nguyên bố cục, "
            "quốc hiệu, tiêu ngữ, tiêu đề mục, bảng biểu và khối chữ ký gốc.)*"
        )

    return catalog_md, parsed_md_map


def sync_all(force: bool = False) -> None:
    print("==========================================================")
    print("  ĐỒNG BỘ & HUẤN LUYỆN DỮ LIỆU CHO CỔNG DLA AI")
    print("==========================================================")

    # 1. Tự động chuyển đổi file .doc cũ (nếu có) & cập nhật ảnh/PDF xem trước trên giao diện
    try:
        from build_template_previews import build_all_previews
        build_all_previews(force=force)
    except Exception as e:
        print(f"[WARN] Không thể cập nhật bộ xem trước biểu mẫu: {e}")

    # 1b. Đọc & phân tích danh sách biểu mẫu trước để cập nhật luôn vào System Prompt
    template_root = KHO_DIR / "01-bieu-mau-van-ban"
    template_files = scan_folder(template_root)
    # Dọn các tệp .md cũ trong templates_parsed của những biểu mẫu đã bị xóa
    catalog_md, parsed_md_map = build_template_catalog_and_markdown(template_files, template_root)
    valid_md_names = {p.name for p in parsed_md_map.values()}
    if PARSED_TEMPLATES_DIR.exists():
        for old_md in PARSED_TEMPLATES_DIR.glob("*.md"):
            if not old_md.name.startswith("_fallback_") and old_md.name not in valid_md_names:
                try:
                    old_md.unlink()
                except Exception:
                    pass
    print(f"[INFO] Phát hiện {len(template_files)} tệp biểu mẫu trong 01-bieu-mau-van-ban.")

    # 2. Đảm bảo Cổng DLA AI, phân quyền, kho tri thức và trợ lý đã sẵn sàng (và cập nhật danh mục mẫu)
    env = setup_portal(template_catalog_markdown=catalog_md)
    client = env["client"]
    kb_map = env["knowledge"]

    state = {} if force else load_state()
    total_uploaded = 0
    total_removed = 0
    total_skipped = 0

    for key, folder, kb_name, is_template_folder in FOLDER_MAPPING:
        kb_id = kb_map[key]["id"]
        files = scan_folder(folder)
        kb_state: Dict[str, Dict] = state.get(key, {})

        if force:
            print(f"[FORCE] Đặt lại kho tri thức '{kb_name}' để nạp mới hoàn toàn...")
            try:
                client.reset_knowledge(kb_id)
            except Exception as e:
                print(f"[WARN] Không thể reset KB '{kb_name}': {e}")
            kb_state = {}

        print(f"\n--- Kho: {kb_name} ({len(files)} tệp trong {folder.name}) ---")
        current_rel_paths = set()

        for src in files:
            rel = str(src.relative_to(folder))
            current_rel_paths.add(rel)
            sha = file_sha256(src)

            prev = kb_state.get(rel)
            if prev and prev.get("sha256") == sha:
                print(f"  [GIỮ NGUYÊN] {rel}")
                total_skipped += 1
                continue

            # Nếu file cũ bị sửa đổi, gỡ file cũ khỏi KB trước
            if prev and prev.get("file_id"):
                client.remove_file_from_knowledge(kb_id, prev["file_id"])

            # Với thư mục biểu mẫu, ưu tiên nạp bản Markdown đã chuẩn hóa bố cục (bảng/header/footer)
            upload_path = parsed_md_map.get(str(src), src) if is_template_folder else src

            try:
                print(f"  [ĐANG HUẤN LUYỆN] {rel} ...", end="", flush=True)
                uploaded = client.upload_file(upload_path, wait_processed=True)
                client.add_file_to_knowledge(kb_id, uploaded["id"])
                kb_state[rel] = {
                    "sha256": sha,
                    "file_id": uploaded["id"],
                    "uploaded_name": upload_path.name,
                }
                total_uploaded += 1
                print(" [XONG]")
            except Exception as e:
                print(f" [LỖI: {e}]")
                # Fallback: thử chuyển sang Markdown rồi tải lại nếu định dạng gốc gặp lỗi parser
                if upload_path == src:
                    try:
                        parsed = parse_document(src)
                        fallback_md = PARSED_TEMPLATES_DIR / f"_fallback_{src.stem}.md"
                        fallback_md.write_text(parsed["content"], encoding="utf-8")
                        uploaded = client.upload_file(fallback_md, wait_processed=True)
                        client.add_file_to_knowledge(kb_id, uploaded["id"])
                        kb_state[rel] = {
                            "sha256": sha,
                            "file_id": uploaded["id"],
                            "uploaded_name": fallback_md.name,
                        }
                        total_uploaded += 1
                        print(f"  [KHÔI PHỤC THÀNH CÔNG] {rel} (nạp qua trích xuất văn bản)")
                    except Exception as e2:
                        print(f"  [THẤT BẠI] {rel}: {e2}")

        # Xóa khỏi KB các file đã bị người dùng xóa khỏi thư mục cục bộ
        for old_rel in list(kb_state.keys()):
            if old_rel not in current_rel_paths:
                old_fid = kb_state[old_rel].get("file_id")
                if old_fid:
                    client.remove_file_from_knowledge(kb_id, old_fid)
                del kb_state[old_rel]
                total_removed += 1
                print(f"  [ĐÃ GỠ] {old_rel} (không còn trong thư mục)")

        state[key] = kb_state

    save_state(state)
    print("\n==========================================================")
    print(f"  HOÀN TẤT ĐỒNG BỘ DỮ LIỆU DLA AI")
    print(f"  - Đã nạp mới / cập nhật : {total_uploaded} tệp")
    print(f"  - Giữ nguyên (không đổi): {total_skipped} tệp")
    print(f"  - Đã gỡ bỏ              : {total_removed} tệp")
    print("==========================================================")
    if len(template_files) == 0:
        print(
            "\n[GỢI Ý] Thư mục `E:\\Al Local\\kho-du-lieu\\01-bieu-mau-van-ban` hiện đang trống.\n"
            "        Hãy copy các file biểu mẫu (.docx, .pdf, .txt...) vào đó rồi chạy lại `train-bieu-mau.bat`!"
        )


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description="Đồng bộ biểu mẫu và quy định lên DLA AI")
    parser.add_argument("--force", action="store_true", help="Nạp lại toàn bộ kho tri thức từ đầu")
    args = parser.parse_args()
    sync_all(force=args.force)
