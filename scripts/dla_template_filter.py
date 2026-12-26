"""
title: DLA Chọn Mẫu, Xem Trước & Xuất Word Chuẩn DLA (V4 - 100% Tiếng Việt)
author: DLA AI
version: 4.0.0
description: Quy trình 2 bước tương tác trên giao diện: (1) Hiển thị danh sách biểu mẫu DLA phù hợp kèm hình xem trước trực quan & trình xem toàn trang để người dùng chọn/xác nhận (hoặc đề xuất chuẩn Nghị định 30/2020/NĐ-CP nếu chưa có mẫu riêng); (2) Sau khi xác nhận mới tiến hành soạn thảo 100% tiếng Việt và xuất tệp Word (.docx) khóa định dạng XML V3.
"""

from datetime import datetime
from pathlib import Path
import importlib
import json
import re
import shutil
import sys
import unicodedata
from typing import Any, Dict, List, Optional
from pydantic import BaseModel, Field

SCRIPTS_DIR = r"E:\Al Local\scripts"
if SCRIPTS_DIR not in sys.path:
    sys.path.insert(0, SCRIPTS_DIR)


ABBREV_EXPANSIONS = {
    "ttr": "to trinh",
    "qd": "quyet dinh",
    "qdtl": "quyet dinh thanh lap",
    "cv": "cong van",
    "tb": "thong bao",
    "bb": "bien ban",
    "kh": "ke hoach",
    "tm": "thu moi",
    "pt": "phieu trinh",
    "bc": "bao cao",
    "ht": "hieu truong",
    "bld": "ban lanh dao",
    "bgh": "ban giam hieu",
    "gxn": "giay xac nhan",
    "dklv": "dang ky lich lam viec",
    "nckh": "nghien cuu khoa hoc",
    "dt": "de tai",
    "sv": "sinh vien",
    "gv": "giang vien",
    "gvnv": "giang vien nhan vien",
    "cbgv": "can bo giang vien",
    "ldxs": "lao dong xuat sac",
    "cstd": "chien si thi dua",
    "nvqs": "nghia vu quan su",
    "cntn": "chung nhan tot nghiep",
    "csss": "cham soc suc khoe",
    "ns": "nhan su",
    "hc": "hanh chinh",
    "kt": "khen thuong",
    "ctsv": "cong tac sinh vien",
    "bm": "bieu mau",
    "hd": "huong dan",
    "nt": "nghiem thu",
    "bv": "bao ve",
    "ths": "thac si",
    "kg": "khai giang",
    "tn": "tot nghiep",
}

STOPWORDS = {
    "soan", "thao", "giup", "toi", "cho", "mot", "cai", "cua", "truong", "dla",
    "theo", "dung", "mau", "bieu", "van", "ban", "ve", "viec", "trong", "nam",
    "thang", "ngay", "nhu", "sau", "hay", "lam", "can", "xin", "gui", "den",
    "voi", "cac", "nhung", "nay", "kia", "tu", "tai", "la", "va", "hoac",
    "bo", "de", "co", "duoc", "bi", "nguoi", "noi", "dung", "chi", "tiet",
    "nhap", "viet", "gi", "nao", "phong", "khoa", "trung", "tam", "don", "vi",
    "xuat", "file", "word", "docx", "ra", "moi", "banh", "anh", "chi", "em",
}

BROWSE_KEYWORDS = (
    "liet ke", "danh sach bieu mau", "danh sach mau", "co nhung bieu mau nao",
    "co nhung mau nao", "xem kho bieu mau", "kho bieu mau", "xem tat ca bieu mau",
    "xem tat ca mau", "cac bieu mau hien co", "tim bieu mau",
)

GREETING_EXACT = {
    "xin chao", "chao", "chao ban", "hello", "hi", "alo", "ban lam duoc gi",
    "huong dan", "huong dan su dung", "help",
}

CJK_RE = re.compile(r"[\u3400-\u4dbf\u4e00-\u9fff\uf900-\ufaff]+")
SLOT_CODE_RE = re.compile(r"\s*\((?:T\d+_R\d+_C\d+(?:_P\d+)?|P\d+)\)")

PENDING_FILE = Path(r"E:\Al Local\data\pending_template_sessions.json")
DIRECT_REPLY_FILE = Path(r"E:\Al Local\data\pending_direct_replies.json")
CATALOG_JSON = Path(r"E:\Al Local\venv\Lib\site-packages\open_webui\static\template_previews\catalog.json")


def _strip_accents(text: str) -> str:
    text = text.replace("đ", "d").replace("Đ", "D")
    nfd = unicodedata.normalize("NFD", text)
    return "".join(ch for ch in nfd if unicodedata.category(ch) != "Mn")


def _normalize(text: str) -> str:
    s = _strip_accents(text).lower()
    s = re.sub(r"[^a-z0-9]+", " ", s)
    return re.sub(r"\s+", " ", s).strip()


def _expand_tokens(text: str) -> List[str]:
    raw_tokens = _normalize(text).split()
    out = list(raw_tokens)
    for tok in raw_tokens:
        if tok in ABBREV_EXPANSIONS:
            out.extend(ABBREV_EXPANSIONS[tok].split())
    return out


def _clean_vietnamese(text: str) -> str:
    """Đảm bảo chuỗi đầu ra sạch 100% tiếng Việt, không lẫn ký tự Hán hay mã slot kỹ thuật."""
    s = CJK_RE.sub("", str(text or ""))
    s = SLOT_CODE_RE.sub("", s)
    return re.sub(r"[ \t]{2,}", " ", s).strip()


def _safe_filename(name: str) -> str:
    clean = _strip_accents(_clean_vietnamese(name))
    clean = re.sub(r"[^A-Za-z0-9_-]+", "_", clean).strip("_")
    return clean[:70] or "Van_ban_DLA"


def _extract_last_user_text(messages: list) -> str:
    for m in reversed(messages):
        if m.get("role") == "user":
            content = m.get("content", "")
            if isinstance(content, str):
                return content
            if isinstance(content, list):
                return " ".join(
                    p.get("text", "") for p in content if isinstance(p, dict) and p.get("type") == "text"
                )
    return ""


def _load_json_dict(path: Path) -> Dict[str, Any]:
    if path.exists():
        try:
            data = json.loads(path.read_text(encoding="utf-8"))
            if isinstance(data, dict):
                return data
        except Exception:
            pass
    return {}


def _save_json_dict(path: Path, data: Dict[str, Any]) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8")


def _session_key(__metadata__: Optional[dict], __user__: Optional[dict]) -> str:
    if isinstance(__metadata__, dict) and __metadata__.get("chat_id"):
        return f"chat_{__metadata__['chat_id']}"
    if isinstance(__user__, dict) and __user__.get("id"):
        return f"user_{__user__['id']}"
    return "default_session"


def _load_catalog() -> Dict[str, Any]:
    return _load_json_dict(CATALOG_JSON)


def _set_assistant_message_text(last_msg: dict, text: str) -> None:
    last_msg["content"] = text
    if isinstance(last_msg.get("output"), list):
        replaced = False
        new_output = []
        for item in last_msg["output"]:
            if isinstance(item, dict) and item.get("type") == "message":
                updated = dict(item)
                updated["content"] = [{"type": "output_text", "text": text}]
                new_output.append(updated)
                replaced = True
        if not replaced:
            new_output = [{
                "type": "message",
                "status": "completed",
                "role": "assistant",
                "content": [{"type": "output_text", "text": text}],
            }]
        last_msg["output"] = new_output


DOCTYPE_WORDS = {
    "to", "trinh", "cong", "van", "quyet", "dinh", "thong", "bao", "bien",
    "ban", "ke", "hoach", "thu", "moi", "phieu", "cao", "don", "giay", "hop", "dong",
}

GENERIC_AUDIENCE_WORDS = DOCTYPE_WORDS | {
    "can", "bo", "giang", "vien", "sinh", "nhan", "toan", "the", "nam", "hoc",
    "thang", "ngay", "thoi", "gian", "lam", "viec", "tro", "lai", "cap",
    "truong", "noi", "chung", "gui", "cbgv", "gvnv", "sv", "gv", "dla",
}


class Filter:
    class Valves(BaseModel):
        templates_dir: str = Field(
            default=r"E:\Al Local\data\templates_parsed",
            description="Thư mục biểu mẫu đã chuẩn hóa (.md)",
        )
        source_docx_dir: str = Field(
            default=r"E:\Al Local\kho-du-lieu\01-bieu-mau-van-ban",
            description="Thư mục chứa các tệp Word (.docx) gốc của Trường DLA",
        )
        static_exports_dir: str = Field(
            default=r"E:\Al Local\venv\Lib\site-packages\open_webui\static\exports",
            description="Thư mục tĩnh để tạo link tải trực tiếp trên giao diện DLA AI",
        )
        local_archive_dir: str = Field(
            default=r"E:\Al Local\van-ban-da-soan",
            description="Thư mục lưu bản sao văn bản Word đã xuất trên máy",
        )

    def __init__(self):
        self.valves = self.Valves()

    def _score_catalog_item(self, query_raw: str, query_norm: str, query_tokens: set[str], item: Dict[str, Any]) -> float:
        filename = item.get("filename", "")
        stem = Path(filename).stem
        rel_path = item.get("rel_path", "")
        short_norm = _normalize(stem)

        if "danh_muc_bieu_mau" in stem.lower() and "danh muc" not in query_norm:
            return 0.0

        score = 0.0
        if filename.lower() in query_raw.lower() or stem.lower() in query_raw.lower():
            score += 1200.0
        elif len(short_norm) >= 6 and short_norm in query_norm:
            score += 1000.0

        stem_tokens = [t for t in _expand_tokens(stem) if len(t) >= 2 and t not in STOPWORDS]
        full_tokens = set(t for t in _expand_tokens(rel_path.replace("/", " ")) if len(t) >= 2 and t not in STOPWORDS)
        meaningful_q = {t for t in query_tokens if len(t) >= 2 and t not in STOPWORDS}
        if not meaningful_q:
            return score

        matched_short = meaningful_q & set(stem_tokens)
        matched_full = meaningful_q & full_tokens
        subject_matched = {t for t in matched_short if t not in GENERIC_AUDIENCE_WORDS}

        score += len(matched_short - GENERIC_AUDIENCE_WORDS) * 20.0
        score += len(matched_short & GENERIC_AUDIENCE_WORDS) * 6.0
        score += len((matched_full - matched_short) - GENERIC_AUDIENCE_WORDS) * 8.0

        q_list = _expand_tokens(query_raw)
        q_bigrams = {f"{q_list[i]} {q_list[i+1]}" for i in range(len(q_list) - 1)}
        s_list = _expand_tokens(stem)
        s_bigrams = {f"{s_list[i]} {s_list[i+1]}" for i in range(len(s_list) - 1)}
        matched_bigrams = q_bigrams & s_bigrams
        # Bigram nội dung chuyên đề được thưởng cao hơn bigram chung
        for bg in matched_bigrams:
            bg_parts = set(bg.split())
            score += 36.0 if not bg_parts.issubset(GENERIC_AUDIENCE_WORDS) else 10.0

        # Kiểm tra độ khớp loại văn bản chính (khắt khe: hỏi Thông báo chỉ xét mẫu Thông báo, hỏi Tờ trình chỉ xét Tờ trình!)
        doc_types = (
            "to trinh", "cong van", "quyet dinh", "thong bao", "bien ban",
            "ke hoach", "thu moi", "phieu trinh", "bao cao", "don", "hop dong", "giay xac nhan",
        )
        q_str = " ".join(q_list)
        s_str = " ".join(s_list)
        q_types = {dt for dt in doc_types if re.search(rf"\b{re.escape(dt)}\b", q_str)}
        s_types = {dt for dt in doc_types if re.search(rf"\b{re.escape(dt)}\b", s_str)}
        if not s_types:
            rel_norm = _normalize(rel_path)
            s_types = {dt for dt in doc_types if re.search(rf"\b{re.escape(dt)}\b", rel_norm)}

        if q_types and score < 500.0:
            if not (q_types & s_types):
                return 0.0
            score += 22.0 if subject_matched else 10.0

        if stem_tokens:
            coverage = len(matched_short) / max(len(set(stem_tokens)), 1)
            score += coverage * 16.0

        # Nếu không trùng BẤT KỲ từ khóa nội dung chuyên đề nào (chỉ trùng loại văn bản/đối tượng chung) -> giới hạn điểm dưới ngưỡng khớp mạnh để đề xuất NĐ 30
        if score < 500.0 and not subject_matched:
            score = min(score, 36.0)

        return score

    def _rank_candidates(self, user_msg: str, limit: int = 4) -> List[Dict[str, Any]]:
        catalog = _load_catalog()
        items = catalog.get("items") or []
        if not items:
            return []

        query_norm = _normalize(user_msg)
        query_tokens = set(_expand_tokens(user_msg))

        scored = []
        for it in items:
            sc = self._score_catalog_item(user_msg, query_norm, query_tokens, it)
            if sc >= 24.0:
                entry = dict(it)
                entry["score"] = round(sc, 1)
                scored.append(entry)

        scored.sort(key=lambda x: x["score"], reverse=True)
        return scored[:limit]

    def _find_exact_catalog_item(self, text: str) -> Optional[Dict[str, Any]]:
        catalog = _load_catalog()
        items = catalog.get("items") or []
        low = text.lower()
        norm = _normalize(text)
        for it in items:
            fn = (it.get("filename") or "").lower()
            stem = Path(fn).stem
            if fn and fn in low:
                return it
            if len(stem) >= 6 and stem in low:
                return it
            sn = _normalize(stem)
            if len(sn) >= 8 and sn == norm:
                return it
        return None

    def _build_welcome_card(self) -> str:
        catalog = _load_catalog()
        total = catalog.get("total", 104)
        return (
            f"### 👋 Chào mừng bạn đến với Trợ lý Soạn thảo Văn bản — DLA AI\n\n"
            f"Hệ thống đã tích hợp **{total} biểu mẫu hành chính chuẩn của Trường Đại học Kinh tế Công nghiệp Long An** "
            f"và **Khung chuẩn Nghị định 30/2020/NĐ-CP**.\n\n"
            f"**Quy trình soạn thảo 2 bước chuẩn xác:**\n"
            f"1. **Bước 1 — Chọn & Xem trước mẫu:** Bạn nhập yêu cầu văn bản cần soạn. Hệ thống sẽ hiển thị danh sách biểu mẫu DLA phù hợp kèm **ảnh xem trước trực quan ngay trên giao diện** để bạn kiểm tra (nếu chưa có mẫu riêng, hệ thống sẽ đề xuất soạn theo chuẩn **Nghị định 30/2020/NĐ-CP**).\n"
            f"2. **Bước 2 — Xác nhận & Xuất file Word:** Sau khi bạn nhắn **`Xác nhận`** (hoặc chọn số thứ tự mẫu), hệ thống sẽ tiến hành soạn thảo hoàn toàn bằng tiếng Việt và xuất tệp **Microsoft Word (`.docx`)** đúng 100% bố cục gốc.\n\n"
            f"📂 **[Mở Kho {total} Biểu Mẫu Chuẩn DLA (Xem trước toàn bộ trên giao diện)](/static/template_previews/index.html)**"
        )

    def _build_browse_gallery_card(self) -> str:
        catalog = _load_catalog()
        items = catalog.get("items") or []
        by_group: Dict[str, int] = {}
        for it in items:
            g = it.get("group_vi", "Khác")
            by_group[g] = by_group.get(g, 0) + 1
        grp_lines = "\n".join(f"- **{g}:** {cnt} biểu mẫu" for g, cnt in by_group.items())
        return (
            f"### 📂 Kho Biểu Mẫu Chuẩn — Trường Đại học Kinh tế Công nghiệp Long An\n\n"
            f"Hiện có **{len(items)} biểu mẫu gốc** đã sẵn sàng xem trước trực quan và áp dụng soạn thảo:\n"
            f"{grp_lines}\n\n"
            f"👉 **[Bấm để mở Kho {len(items)} Biểu Mẫu DLA (Tìm kiếm & Xem trước từng trang trên giao diện)](/static/template_previews/index.html)**\n\n"
            f"**Cách sử dụng:**\n"
            f"- Bạn có thể mở kho trên, bấm vào bất kỳ biểu mẫu nào để xem trước trực tiếp rồi bấm nút **\"Chọn áp dụng mẫu này\"** để dán vào khung chat.\n"
            f"- Hoặc nhập trực tiếp yêu cầu (ví dụ: *\"Soạn Tờ trình xin chủ trương triển khai Cổng DLA AI tháng 01/2027\"*) để hệ thống tự gợi ý & mở xem trước mẫu phù hợp nhất."
        )

    def _build_step1_candidates_card(self, candidates: List[Dict[str, Any]], selected_idx: int = 0) -> str:
        selected_idx = max(0, min(selected_idx, len(candidates) - 1))
        chosen = candidates[selected_idx]
        total = _load_catalog().get("total", 104)

        rows = []
        for idx, c in enumerate(candidates, 1):
            mark = " ⭐ *(Đang xem trước)*" if (idx - 1) == selected_idx else ""
            sub = f" / {c['subgroup_vi']}" if c.get("subgroup_vi") else ""
            rows.append(
                f"{idx}. **{c['display_name']}**{mark}  \n"
                f"   Nhóm: *{c['group_vi']}{sub}* • Tệp gốc: `{c['filename']}` • "
                f"**[👁️ Xem toàn trang trên giao diện]({c['viewer_url']})**"
            )

        list_md = "\n".join(rows)
        other_hint = " • Nhắn **`Xem 2`** (hoặc **`Xem 3`**) để đổi ảnh xem trước mẫu khác" if len(candidates) > 1 else ""

        return (
            f"### 📋 Bước 1: Chọn & Xem trước biểu mẫu trước khi soạn thảo\n\n"
            f"Hệ thống tìm thấy các biểu mẫu gốc của Trường DLA phù hợp với yêu cầu của bạn:\n\n"
            f"{list_md}\n\n"
            f"---\n"
            f"**👁️ Xem trước trực tiếp Mẫu số {selected_idx + 1} (`{chosen['filename']}`):**  \n"
            f"*(Bấm **[Xem toàn trang kích thước lớn]({chosen['viewer_url']})** hoặc **[Mở Kho {total} Biểu mẫu DLA](/static/template_previews/index.html)**)*\n\n"
            f"![Xem trước biểu mẫu {chosen['display_name']}]({chosen['img_url']})\n\n"
            f"---\n"
            f"### ✅ Xác nhận áp dụng để tiến hành soạn thảo:\n"
            f"- Nhắn **`Xác nhận`** (hoặc **`{selected_idx + 1}`**) để soạn thảo & xuất file Word theo **Mẫu số {selected_idx + 1}**.\n"
            f"- Nhắn số khác (**`1`**, **`2`**, **`3`**...) để áp dụng mẫu tương ứng{other_hint}.\n"
            f"- Nhắn **`NĐ 30`** nếu bạn muốn soạn mới theo chuẩn **Nghị định 30/2020/NĐ-CP** của Trường thay vì dùng các mẫu trên."
        )

    def _build_step1_no_match_nd30_card(self, ref_candidates: List[Dict[str, Any]]) -> str:
        catalog = _load_catalog()
        nd30 = catalog.get("nd30") or {
            "viewer_url": "/static/template_previews/viewer.html?id=nd30_chuan_truong_dla",
            "img_url": "/static/template_previews/imgs/nd30_chuan_truong_dla.png",
        }
        total = catalog.get("total", 104)

        ref_md = ""
        if ref_candidates:
            ref_lines = []
            for idx, c in enumerate(ref_candidates, 1):
                ref_lines.append(
                    f"{idx}. **{c['display_name']}** (*{c['group_vi']}*) — "
                    f"**[👁️ Xem mẫu trên giao diện]({c['viewer_url']})**"
                )
            ref_md = (
                "\n**Một số mẫu có sẵn gần nhất trong kho để tham khảo (nếu bạn muốn chọn thay thế):**\n"
                + "\n".join(ref_lines)
                + "\n"
            )

        return (
            f"### ⚠️ Chưa có biểu mẫu riêng khớp trong kho DLA — Đề xuất soạn theo chuẩn Nghị định 30/2020/NĐ-CP\n\n"
            f"Hiện trong **{total} biểu mẫu chuẩn của Trường Đại học Kinh tế Công nghiệp Long An** chưa có sẵn mẫu riêng cho yêu cầu này.\n\n"
            f"**Phương án đề xuất:** Soạn thảo và xuất tệp Word (`.docx`) theo đúng **Phụ lục I — Nghị định 30/2020/NĐ-CP** kết hợp thể thức chuẩn của Trường DLA:\n"
            f"- Khổ A4, căn lề chuẩn văn thư (Trái 30mm, Phải 15mm, Trên 20mm, Dưới 20mm), đánh số trang tự động từ trang 2.\n"
            f"- Đầy đủ Quốc hiệu – Tiêu ngữ, `BỘ GIÁO DỤC VÀ ĐÀO TẠO / TRƯỜNG ĐẠI HỌC KINH TẾ CÔNG NGHIỆP LONG AN`, phông `Times New Roman` 13–14pt, bảng biểu Word chuẩn và khung Nơi nhận – Chữ ký.\n"
            f"{ref_md}\n"
            f"---\n"
            f"**👁️ Xem trước bố cục khung chuẩn Nghị định 30/2020/NĐ-CP của Trường DLA:**  \n"
            f"*(Bấm **[Xem toàn trang kích thước lớn]({nd30['viewer_url']})** hoặc **[Duyệt toàn bộ {total} Biểu mẫu DLA](/static/template_previews/index.html)**)*\n\n"
            f"![Xem trước khung chuẩn Nghị định 30 DLA]({nd30['img_url']})\n\n"
            f"---\n"
            f"### ✅ Bạn có xác nhận soạn thảo theo chuẩn Nghị định 30/2020/NĐ-CP không?\n"
            f"- Nhắn **`Xác nhận`** (hoặc **`Đồng ý`** / **`NĐ 30`**) để hệ thống tiến hành soạn thảo và xuất file Word ngay.\n"
            + (f"- Hoặc nhắn **`1`** / **`2`** nếu bạn muốn áp dụng mẫu tham khảo phía trên." if ref_candidates else "")
        )

    def _set_instant_card(self, body: dict, skey: str, card_text: str) -> dict:
        replies = _load_json_dict(DIRECT_REPLY_FILE)
        replies[skey] = card_text
        _save_json_dict(DIRECT_REPLY_FILE, replies)

        # Rút gọn lượt gọi model chỉ còn 1 dòng giữ chỗ cực nhanh (< 1 giây), outlet sẽ thay bằng thẻ tiếng Việt chuẩn xác 100%
        body["messages"] = [
            {"role": "system", "content": "Chỉ trả lời đúng duy nhất chuỗi: [DLA_UI_CARD]"},
            {"role": "user", "content": "OK"},
        ]
        body["think"] = False
        opts = dict(body.get("options") or {})
        opts["num_predict"] = 20
        opts["temperature"] = 0.0
        body["options"] = opts
        return body

    def _parse_user_confirmation(self, user_msg: str, pending: Dict[str, Any]) -> Optional[Dict[str, Any]]:
        """
        Phân tích xem người dùng đang:
        - Xem trước mẫu khác: {"action": "preview", "index": i} hoặc {"action": "preview_nd30"}
        - Xác nhận soạn theo mẫu DLA: {"action": "confirm_template", "item": ..., "extra_note": ...}
        - Xác nhận soạn theo NĐ 30: {"action": "confirm_nd30", "extra_note": ...}
        - Hay là 1 yêu cầu soạn thảo hoàn toàn mới (trả về None).
        """
        raw = user_msg.strip()
        norm = _normalize(raw)
        candidates = pending.get("candidates") or []

        # 1. Yêu cầu xem trước mẫu khác: "xem 2", "xem mau 2", "xem truoc 3"
        m_prev = re.fullmatch(r"(?:xem|xem truoc|xem mau|xem thu)\s*(?:mau\s*)?(?:so\s*)?(\d+)", norm)
        if m_prev and candidates:
            idx = int(m_prev.group(1)) - 1
            if 0 <= idx < len(candidates):
                return {"action": "preview", "index": idx}
            return {"action": "invalid_index", "max": len(candidates)}

        if re.fullmatch(r"(?:xem|xem truoc|xem mau)\s*(?:mau\s*)?(?:chuan\s*)?(?:nd\s*30|nghi dinh 30)", norm):
            return {"action": "preview_nd30"}

        # 2. Chỉ định tên tệp cụ thể từ Kho Biểu Mẫu (vd: "Áp dụng mẫu: HC_TTr_Xin_chu_truong_HT.docx")
        exact_item = self._find_exact_catalog_item(raw)
        if exact_item:
            return {"action": "confirm_template", "item": exact_item, "extra_note": ""}

        # 3. Xác nhận soạn theo Nghị định 30/2020/NĐ-CP
        if any(k in norm for k in ("nd 30", "nd30", "nghi dinh 30")):
            if len(norm) <= 80:
                return {"action": "confirm_nd30", "extra_note": ""}

        # 4. Chọn bằng số thứ tự (vd: "1", "2", "mẫu 1", "chọn 2", "xác nhận mẫu 1", "áp dụng 2, đơn vị Phòng CNTT")
        m_num = re.match(
            r"^(?:xac nhan|dong y|chon|ap dung|dung|lay|soan theo|ok|mau|so)?\s*(?:mau\s*)?(?:so\s*)?(\d+)(?:\b[,.:;\-\s]*(.*))?$",
            norm,
        )
        if m_num and candidates and len(norm) <= 160:
            idx = int(m_num.group(1)) - 1
            if 0 <= idx < len(candidates):
                extra = ""
                m_raw_split = re.split(r"[,;:\n]", raw, maxsplit=1)
                if len(m_raw_split) == 2 and len(m_raw_split[1].strip()) >= 4:
                    extra = m_raw_split[1].strip()
                return {"action": "confirm_template", "item": candidates[idx], "extra_note": extra}

        # 5. Xác nhận chung: "xác nhận", "đồng ý", "ok", "có", "tiến hành", "soạn đi", "xuất word", "áp dụng"
        confirm_prefixes = (
            "xac nhan", "dong y", "ok", "oke", "okay", "co", "duoc", "chot",
            "tien hanh", "tiep tuc", "bat dau", "soan di", "soan ngay", "xuat word", "xuat file", "ap dung",
        )
        is_confirm = (norm in confirm_prefixes) or any(norm.startswith(p + " ") for p in confirm_prefixes)
        if is_confirm and len(norm) <= 180:
            extra = ""
            m_raw_split = re.split(r"[,;:\n]", raw, maxsplit=1)
            if len(m_raw_split) == 2 and len(m_raw_split[1].strip()) >= 4:
                extra = m_raw_split[1].strip()
            if pending.get("has_strong_match") and candidates:
                sel_idx = int(pending.get("selected_index") or 0)
                sel_idx = max(0, min(sel_idx, len(candidates) - 1))
                return {"action": "confirm_template", "item": candidates[sel_idx], "extra_note": extra}
            else:
                return {"action": "confirm_nd30", "extra_note": extra}

        return None

    def _inject_template_drafting_prompt(self, body: dict, full_request: str, orig_docx: Path) -> dict:
        import docx_template_filler
        importlib.reload(docx_template_filler)

        slots = docx_template_filler.extract_editable_slots(orig_docx)
        slots_text = docx_template_filler.format_slots_for_prompt(orig_docx, slots)
        fillable_ids = docx_template_filler.get_fillable_slot_ids(slots)[:28]
        slots_skeleton = ",\n".join(f'    "{sid}": "..."' for sid in fillable_ids)
        rel_docx = str(orig_docx.relative_to(Path(self.valves.source_docx_dir)))

        injection = (
            "\n\n<che_do_xuat_word_chuan_mau_dla>\n"
            "NGƯỜI DÙNG ĐÃ XÁC NHẬN ÁP DỤNG BIỂU MẪU GỐC CỦA TRƯỜNG DLA (KIẾN TRÚC KHÓA XML V3).\n"
            "YÊU CẦU NGÔN NGỮ TUYỆT ĐỐI:\n"
            "- 100% TIẾNG VIỆT chuẩn hành chính Việt Nam. NGHIÊM CẤM trộn bất kỳ ký tự chữ Trung Quốc (chữ Hán) hay từ tiếng Anh thừa nào trong toàn bộ nội dung, tóm tắt hay mục lưu ý!\n"
            "- Trong danh sách `can_bo_sung`, chỉ ghi tên mục bằng tiếng Việt tự nhiên (ví dụ: `Số văn bản`, `Ngày ký`, `Số điện thoại liên hệ`), TUYỆT ĐỐI KHÔNG ghi mã kỹ thuật như `T0_R0_C0_P3` hay `P5`!\n\n"
            "CHUẨN CHẤT LƯỢNG NỘI DUNG & TRÌNH BÀY:\n"
            "1. Các dòng cố định (Quốc hiệu, Tên Trường, Tiêu đề lớn, Chữ ký) đã được hệ thống KHÓA CỨNG. Bạn CHỈ điền các mã có gắn `[CẦN ĐIỀN]`.\n"
            "2. Văn phong hành chính trang trọng, mạch lạc, thuyết phục, câu văn hoàn chỉnh (không để dở dang như `như sau: ...`). Dùng `**...**` để **in đậm** đầu mục quan trọng, dùng `\\n` khi cần tách ý con.\n"
            "3. Với các mã gắn `[ĐÃ CÓ BULLET TỰ ĐỘNG - KHÔNG GÕ DẤU '-' Ở ĐẦU DÒNG 1]`, dòng đầu tiên bắt đầu thẳng bằng chữ (KHÔNG gõ dấu `-` ở đầu dòng 1).\n"
            "4. Xuất ĐÚNG 1 khối mã JSON có nhãn `dla_docx_json`:\n"
            "```dla_docx_json\n"
            "{\n"
            f'  "mau_goc": "{rel_docx.replace(chr(92), "/")}",\n'
            '  "ten_file_xuat": "Ten_file_khong_dau_ngan_gon",\n'
            '  "don_vi": "Tên Phòng/Khoa đề xuất hoặc công tác (vd: Phòng Công nghệ Thông tin)",\n'
            '  "ky_hieu_don_vi": "Chữ viết tắt đơn vị (vd: PCNTT, PĐT, KCNTT)",\n'
            '  "tom_tat": "Mô tả ngắn 1 câu hoàn toàn bằng tiếng Việt về văn bản vừa xuất",\n'
            '  "slots": {\n'
            f'{slots_skeleton}\n'
            '  },\n'
            '  "can_bo_sung": ["Danh sách mục cần kiểm tra/điền tay thêm bằng tiếng Việt tự nhiên"]\n'
            "}\n"
            "```\n"
            "5. QUY TẮC ĐIỀN CHI TIẾT:\n"
            "   - Điền trực tiếp tên đơn vị thật vào mọi câu văn — TUYỆT ĐỐI KHÔNG viết `[Đơn vị]`, `[Tên đơn vị]`!\n"
            "   - KHÔNG TỰ BỊA số văn bản (`Số: 01/...`) hay ngày ký cụ thể nếu người dùng không nêu -> luôn để dấu chấm điền tay chuẩn văn thư: `Số: ....../TTr-PCNTT`, `Tây Ninh, ngày .... tháng .... năm 202...`, `Điện thoại liên hệ khi cần: ................`.\n"
            "   - Với dòng có 2 cột ngăn bằng Tab (`Tôi tên là: ... \\t Điện thoại...`), giữ đúng 1 ký tự `\\t` ở giữa.\n"
            "6. Ngoài khối ```dla_docx_json```, KHÔNG viết thêm văn bản nào khác.\n\n"
            + slots_text
            + "\n</che_do_xuat_word_chuan_mau_dla>\n"
        )

        messages = list(body.get("messages") or [])
        if messages and messages[0].get("role") == "system":
            messages[0] = dict(messages[0])
            messages[0]["content"] = (messages[0].get("content") or "") + injection
        else:
            messages.insert(0, {"role": "system", "content": injection})

        # Đảm bảo lượt cuối mang đầy đủ yêu cầu soạn thảo ban đầu của người dùng
        messages[-1] = {
            "role": "user",
            "content": f"Tôi xác nhận áp dụng biểu mẫu `{orig_docx.name}`. Hãy soạn thảo hoàn chỉnh bằng 100% tiếng Việt cho yêu cầu sau:\n{full_request}",
        }
        body["messages"] = messages
        body["think"] = True
        return body

    def _inject_nd30_drafting_prompt(self, body: dict, full_request: str) -> dict:
        injection = (
            "\n\n<che_do_xuat_word_chuan_nd30_dla>\n"
            "NGƯỜI DÙNG ĐÃ XÁC NHẬN SOẠN THẢO VÀ XUẤT TỆP WORD (.docx) THEO CHUẨN PHỤ LỤC I — NGHỊ ĐỊNH 30/2020/NĐ-CP "
            "KẾT HỢP THỂ THỨC TRƯỜNG ĐẠI HỌC KINH TẾ CÔNG NGHIỆP LONG AN (DLA).\n"
            "YÊU CẦU NGÔN NGỮ TUYỆT ĐỐI:\n"
            "- 100% TIẾNG VIỆT chuẩn hành chính Việt Nam. NGHIÊM CẤM trộn bất kỳ ký tự chữ Hán (tiếng Trung) hay tiếng Anh không cần thiết nào!\n"
            "- KHÔNG tự bịa số văn bản hay ngày ký nếu người dùng không cung cấp: luôn dùng `Số: ....../DLA-...` và `Tây Ninh, ngày .... tháng .... năm 202...`.\n"
            "- Soạn nội dung sâu sắc, đầy đủ các mục (I., II., 1., 2., gạch đầu dòng `-`, bảng biểu Markdown `| ... |` nếu phù hợp để hệ thống dựng thành bảng Word thật đẹp mắt).\n\n"
            "Xuất ĐÚNG 1 khối mã JSON có nhãn `dla_nd30_json` (KHÔNG viết thêm văn bản nào ngoài khối này):\n"
            "```dla_nd30_json\n"
            "{\n"
            '  "ten_file_xuat": "Ten_file_khong_dau_ngan_gon",\n'
            '  "tom_tat": "Tóm tắt 1 câu bằng tiếng Việt về văn bản vừa soạn",\n'
            '  "co_quan_chu_quan": "BỘ GIÁO DỤC VÀ ĐÀO TẠO",\n'
            '  "co_quan_ban_hanh": "TRƯỜNG ĐẠI HỌC\\nKINH TẾ CÔNG NGHIỆP LONG AN",\n'
            '  "so_ky_hieu": "Số: ....../TB-DLA (hoặc CV/QĐ/BC/KH phù hợp loại văn bản)",\n'
            '  "dia_danh_ngay_thang": "Tây Ninh, ngày .... tháng .... năm 202...",\n'
            '  "loai_van_ban": "TÊN LOẠI VĂN BẢN IN HOA (vd: THÔNG BÁO, BÁO CÁO, KẾ HOẠCH, QUYẾT ĐỊNH, CÔNG VĂN, BIÊN BẢN)",\n'
            '  "trich_yeu": "Trích yếu nội dung văn bản ngắn gọn, trang trọng",\n'
            '  "kinh_gui": ["Đối tượng nhận văn bản (nếu có, nếu là Quyết định để mảng rỗng [])"],\n'
            '  "can_cu": ["Căn cứ pháp lý/quy định liên quan nếu phù hợp (hoặc để mảng rỗng [])"],\n'
            '  "noi_dung": "Toàn văn nội dung chính trình bày theo I., II., 1., 2., gạch đầu dòng - và bảng Markdown nếu cần (dùng \\n để xuống dòng)",\n'
            '  "noi_nhan": ["- Như trên;", "- Ban Giám hiệu (để báo cáo);", "- Lưu: VT."],\n'
            '  "chuc_vu_ky": "HIỆU TRƯỞNG",\n'
            '  "nguoi_ky": "PGS.TS. Lê Đình Tuấn",\n'
            '  "can_bo_sung": ["Các thông tin thực tế cần kiểm tra/điền thêm bằng tiếng Việt"]\n'
            "}\n"
            "```\n"
            "</che_do_xuat_word_chuan_nd30_dla>\n"
        )

        messages = list(body.get("messages") or [])
        if messages and messages[0].get("role") == "system":
            messages[0] = dict(messages[0])
            messages[0]["content"] = (messages[0].get("content") or "") + injection
        else:
            messages.insert(0, {"role": "system", "content": injection})

        messages[-1] = {
            "role": "user",
            "content": f"Tôi xác nhận soạn thảo theo chuẩn Nghị định 30/2020/NĐ-CP của Trường DLA. Hãy soạn thảo hoàn chỉnh bằng 100% tiếng Việt cho yêu cầu sau:\n{full_request}",
        }
        body["messages"] = messages
        body["think"] = True
        return body

    async def inlet(
        self,
        body: dict,
        __user__: Optional[dict] = None,
        __metadata__: Optional[dict] = None,
    ) -> dict:
        messages = body.get("messages", [])
        if not messages:
            return body

        user_msg = _extract_last_user_text(messages).strip()
        if not user_msg:
            return body

        skey = _session_key(__metadata__, __user__)
        norm = _normalize(user_msg)

        # Xóa direct reply cũ còn sót (nếu có)
        replies = _load_json_dict(DIRECT_REPLY_FILE)
        if skey in replies:
            del replies[skey]
            _save_json_dict(DIRECT_REPLY_FILE, replies)

        # 0a. Lời chào hoặc hỏi hướng dẫn sử dụng
        if norm in GREETING_EXACT:
            return self._set_instant_card(body, skey, self._build_welcome_card())

        # 0b. Yêu cầu xem toàn bộ kho biểu mẫu
        if any(kw in norm for kw in BROWSE_KEYWORDS):
            return self._set_instant_card(body, skey, self._build_browse_gallery_card())

        sessions = _load_json_dict(PENDING_FILE)
        pending = sessions.get(skey)

        # 1. Nếu trước đó người dùng đã chọn sẵn mẫu từ Kho và đang chờ nhập nội dung cần soạn
        if pending and pending.get("mode") == "awaiting_content":
            chosen = pending.get("chosen_item")
            if chosen:
                orig_docx = Path(self.valves.source_docx_dir) / Path(chosen["rel_path"])
                if orig_docx.exists():
                    del sessions[skey]
                    _save_json_dict(PENDING_FILE, sessions)
                    return self._inject_template_drafting_prompt(body, user_msg, orig_docx)

        # 2. Nếu đang chờ xác nhận mẫu (Bước 1 -> Bước 2 hoặc đổi xem trước mẫu)
        if pending and pending.get("mode") == "awaiting_confirm":
            decision = self._parse_user_confirmation(user_msg, pending)
            if decision:
                action = decision["action"]
                if action == "preview":
                    idx = decision["index"]
                    pending["selected_index"] = idx
                    sessions[skey] = pending
                    _save_json_dict(PENDING_FILE, sessions)
                    card = self._build_step1_candidates_card(pending["candidates"], selected_idx=idx)
                    return self._set_instant_card(body, skey, card)

                if action == "invalid_index":
                    mx = decision["max"]
                    card = (
                        f"⚠️ Danh sách gợi ý hiện có **{mx} biểu mẫu** (từ `1` đến `{mx}`). "
                        f"Vui lòng nhắn số từ `1` đến `{mx}`, nhắn **`Xác nhận`** để soạn mẫu đang xem, "
                        f"hoặc **[📂 Mở Kho Biểu Mẫu DLA](/static/template_previews/index.html)** để chọn mẫu khác."
                    )
                    return self._set_instant_card(body, skey, card)

                if action == "preview_nd30":
                    card = self._build_step1_no_match_nd30_card(pending.get("candidates") or [])
                    return self._set_instant_card(body, skey, card)

                orig_req = pending.get("original_request") or user_msg
                extra = decision.get("extra_note") or ""
                full_req = f"{orig_req}\n(Bổ sung thêm: {extra})" if extra else orig_req

                del sessions[skey]
                _save_json_dict(PENDING_FILE, sessions)

                if action == "confirm_nd30":
                    return self._inject_nd30_drafting_prompt(body, full_req)

                if action == "confirm_template":
                    chosen = decision["item"]
                    orig_docx = Path(self.valves.source_docx_dir) / Path(chosen["rel_path"])
                    if orig_docx.exists():
                        return self._inject_template_drafting_prompt(body, full_req, orig_docx)

        # 3. Người dùng dán trực tiếp lệnh "Áp dụng mẫu: <tên_file>" từ trang Kho Biểu Mẫu (chưa có nội dung)
        exact_item = self._find_exact_catalog_item(user_msg)
        if exact_item and len(norm.replace(_normalize(exact_item["filename"]), "").strip()) < 22:
            sessions[skey] = {
                "mode": "awaiting_content",
                "chosen_item": exact_item,
            }
            _save_json_dict(PENDING_FILE, sessions)
            card = (
                f"### ✅ Đã chọn biểu mẫu: **{exact_item['display_name']}**\n\n"
                f"- **Nhóm:** {exact_item['group_vi']} • **Tệp gốc:** `{exact_item['filename']}` • "
                f"**[👁️ Xem toàn trang trên giao diện]({exact_item['viewer_url']})**\n\n"
                f"![Xem trước biểu mẫu {exact_item['display_name']}]({exact_item['img_url']})\n\n"
                f"👉 **Vui lòng nhập nội dung/thông tin cần soạn thảo** (ví dụ: tên đơn vị, lý do, thời gian, đối tượng nhận...) "
                f"để hệ thống tiến hành điền mẫu và xuất ngay tệp Word (`.docx`) chuẩn xác!"
            )
            return self._set_instant_card(body, skey, card)

        # 4. Yêu cầu soạn thảo mới -> BƯỚC 1: TÌM MẪU, HIỂN THỊ XEM TRƯỚC TRỰC QUAN & HỎI XÁC NHẬN
        candidates = self._rank_candidates(user_msg, limit=4)
        top_score = candidates[0]["score"] if candidates else 0.0
        has_strong_match = top_score >= 42.0

        if has_strong_match:
            # Giữ tối đa 4 mẫu liên quan gần nhất để người dùng so sánh & chọn trực tiếp
            filtered_cands = [c for c in candidates if c["score"] >= 28.0][:4]
            sessions[skey] = {
                "mode": "awaiting_confirm",
                "original_request": user_msg,
                "candidates": filtered_cands,
                "has_strong_match": True,
                "selected_index": 0,
            }
            _save_json_dict(PENDING_FILE, sessions)
            card = self._build_step1_candidates_card(filtered_cands, selected_idx=0)
            return self._set_instant_card(body, skey, card)
        else:
            ref_cands = candidates[:2]
            sessions[skey] = {
                "mode": "awaiting_confirm",
                "original_request": user_msg,
                "candidates": ref_cands,
                "has_strong_match": False,
                "selected_index": 0,
            }
            _save_json_dict(PENDING_FILE, sessions)
            card = self._build_step1_no_match_nd30_card(ref_cands)
            return self._set_instant_card(body, skey, card)

    def _parse_json_block(self, raw_json: str) -> Optional[Dict[str, Any]]:
        try:
            return json.loads(raw_json)
        except Exception:
            try:
                fixed = re.sub(r'(?<!\\)\r?\n', r'\\n', raw_json)
                return json.loads(fixed)
            except Exception:
                return None

    async def outlet(
        self,
        body: dict,
        __user__: Optional[dict] = None,
        __metadata__: Optional[dict] = None,
        __event_emitter__=None,
    ) -> dict:
        messages = body.get("messages", [])
        if not messages:
            return body

        last_msg = messages[-1]
        if last_msg.get("role") != "assistant":
            return body

        skey = _session_key(__metadata__, __user__)

        # 1. Nếu là lượt Bước 1 (chọn mẫu / xem trước / hỏi xác nhận NĐ 30) -> trả ngay thẻ tiếng Việt chuẩn 100%
        replies = _load_json_dict(DIRECT_REPLY_FILE)
        if skey in replies:
            direct_card = replies.pop(skey)
            _save_json_dict(DIRECT_REPLY_FILE, replies)
            _set_assistant_message_text(last_msg, direct_card)
            body["messages"] = messages
            return body

        content = last_msg.get("content") or ""
        if (not content or ("dla_docx_json" not in content and "dla_nd30_json" not in content)) and isinstance(last_msg.get("output"), list):
            parts = []
            for item in last_msg["output"]:
                if isinstance(item, dict) and item.get("type") == "message":
                    for sub in item.get("content") or []:
                        if isinstance(sub, dict) and sub.get("type") == "output_text":
                            parts.append(sub.get("text") or "")
            if parts:
                content = "\n".join(parts)

        if not isinstance(content, str):
            return body

        # 2. Chế độ xuất Word theo BIỂU MẪU GỐC DLA (dla_docx_json)
        m_tpl = re.search(r"```dla_docx_json\s*(\{.*?\})\s*```", content, flags=re.DOTALL)
        if m_tpl:
            data = self._parse_json_block(m_tpl.group(1).strip())
            if not data:
                _set_assistant_message_text(
                    last_msg,
                    "⚠️ Hệ thống chưa đọc được dữ liệu JSON để điền vào biểu mẫu Word. Vui lòng thử bấm tạo lại.",
                )
                return body

            source_root = Path(self.valves.source_docx_dir)
            mau_goc_rel = (data.get("mau_goc") or "").strip()
            template_docx = source_root / Path(mau_goc_rel) if mau_goc_rel else None
            if not template_docx or not template_docx.exists():
                _set_assistant_message_text(last_msg, f"⚠️ Không tìm thấy tệp biểu mẫu gốc `{mau_goc_rel}`.")
                return body

            slots = data.get("slots") or {}
            clean_slots = {k: _clean_vietnamese(v) for k, v in slots.items() if v is not None} if isinstance(slots, dict) else {}

            ts = datetime.now().strftime("%Y%m%d_%H%M%S")
            base_name = _safe_filename(data.get("ten_file_xuat") or template_docx.stem)
            out_filename = f"{base_name}_{ts}.docx"
            static_out = Path(self.valves.static_exports_dir) / out_filename
            archive_out = Path(self.valves.local_archive_dir) / out_filename

            try:
                import docx_template_filler
                importlib.reload(docx_template_filler)

                meta_info = {
                    "don_vi": _clean_vietnamese(data.get("don_vi") or ""),
                    "ky_hieu_don_vi": _clean_vietnamese(data.get("ky_hieu_don_vi") or ""),
                }
                docx_template_filler.fill_docx_template(template_docx, clean_slots, static_out, metadata=meta_info)
                archive_out.parent.mkdir(parents=True, exist_ok=True)
                shutil.copy2(static_out, archive_out)

                card = self._build_export_success_card(
                    template_label=f"`{template_docx.name}` (Biểu mẫu gốc DLA)",
                    tom_tat=_clean_vietnamese(data.get("tom_tat") or ""),
                    out_filename=out_filename,
                    archive_out=archive_out,
                    can_bo_sung=data.get("can_bo_sung") or [],
                    style_note="Giữ nguyên 100% phông chữ, căn lề, bảng quốc hiệu, tiêu ngữ, đường kẻ và khung chữ ký của tệp gốc — mở bằng Microsoft Word để xem và in ngay.",
                )
                _set_assistant_message_text(last_msg, card)
                body["messages"] = messages
                await self._emit_done(__event_emitter__, out_filename)
            except Exception as e:
                _set_assistant_message_text(last_msg, f"⚠️ Gặp lỗi khi điền biểu mẫu Word `{template_docx.name}`: {e}")
            return body

        # 3. Chế độ xuất Word theo CHUẨN NGHỊ ĐỊNH 30/2020/NĐ-CP CỦA TRƯỜNG DLA (dla_nd30_json)
        m_nd30 = re.search(r"```dla_nd30_json\s*(\{.*?\})\s*```", content, flags=re.DOTALL)
        if m_nd30:
            data = self._parse_json_block(m_nd30.group(1).strip())
            if not data:
                _set_assistant_message_text(
                    last_msg,
                    "⚠️ Hệ thống chưa đọc được dữ liệu JSON để dựng văn bản chuẩn Nghị định 30/2020/NĐ-CP. Vui lòng thử bấm tạo lại.",
                )
                return body

            # Lọc sạch 100% tiếng Việt cho mọi trường trước khi dựng Word
            def _clean_obj(obj):
                if isinstance(obj, str):
                    return _clean_vietnamese(obj)
                if isinstance(obj, list):
                    return [_clean_obj(x) for x in obj]
                if isinstance(obj, dict):
                    return {k: _clean_obj(v) for k, v in obj.items()}
                return obj

            clean_spec = _clean_obj(data)
            ts = datetime.now().strftime("%Y%m%d_%H%M%S")
            base_name = _safe_filename(clean_spec.get("ten_file_xuat") or clean_spec.get("loai_van_ban") or "Van_ban_ND30_DLA")
            out_filename = f"{base_name}_{ts}.docx"
            static_out = Path(self.valves.static_exports_dir) / out_filename
            archive_out = Path(self.valves.local_archive_dir) / out_filename

            try:
                import xuat_word
                importlib.reload(xuat_word)

                xuat_word.build_nd30_docx(clean_spec, static_out)
                archive_out.parent.mkdir(parents=True, exist_ok=True)
                shutil.copy2(static_out, archive_out)

                loai = clean_spec.get("loai_van_ban") or "Văn bản hành chính"
                card = self._build_export_success_card(
                    template_label=f"Chuẩn Nghị định 30/2020/NĐ-CP — Trường ĐH Kinh tế Công nghiệp Long An ({loai})",
                    tom_tat=clean_spec.get("tom_tat") or "",
                    out_filename=out_filename,
                    archive_out=archive_out,
                    can_bo_sung=clean_spec.get("can_bo_sung") or [],
                    style_note="Chuẩn Phụ lục I - Nghị định 30/2020/NĐ-CP (Khổ A4, lề 30–15–20–20mm, Quốc hiệu – Tiêu ngữ, Times New Roman 13–14pt, đánh số trang tự động từ trang 2).",
                )
                _set_assistant_message_text(last_msg, card)
                body["messages"] = messages
                await self._emit_done(__event_emitter__, out_filename)
            except Exception as e:
                _set_assistant_message_text(last_msg, f"⚠️ Gặp lỗi khi dựng tệp Word chuẩn Nghị định 30/2020/NĐ-CP: {e}")
            return body

        # 4. Lọc sạch ký tự lạ nếu có câu trả lời văn bản tự do
        if CJK_RE.search(content):
            _set_assistant_message_text(last_msg, _clean_vietnamese(content))
            body["messages"] = messages
        return body

    def _build_export_success_card(
        self,
        template_label: str,
        tom_tat: str,
        out_filename: str,
        archive_out: Path,
        can_bo_sung: list,
        style_note: str,
    ) -> str:
        bo_sung_md = ""
        if isinstance(can_bo_sung, list) and can_bo_sung:
            cleaned_items = []
            for item in can_bo_sung:
                c = _clean_vietnamese(str(item))
                if c:
                    cleaned_items.append(f"- {c}")
            if cleaned_items:
                bo_sung_md = "\n\n**Thông tin cần kiểm tra / điền thêm trước khi trình ký:**\n" + "\n".join(cleaned_items)

        summary_line = f"\n- **Nội dung:** {tom_tat}" if tom_tat else ""
        return (
            f"### ✅ Đã xuất tệp Word (.docx) hoàn chỉnh bằng tiếng Việt\n\n"
            f"- **Mẫu áp dụng:** {template_label}"
            f"{summary_line}\n"
            f"- **Tải về ngay:** **[⬇️ Bấm để tải file Word ({out_filename})](/static/exports/{out_filename})**\n"
            f"- **Đã lưu sẵn trên máy:** `{archive_out}`\n"
            f"- **Thể thức:** {style_note}"
            f"{bo_sung_md}"
        )

    async def _emit_done(self, __event_emitter__, out_filename: str) -> None:
        if __event_emitter__:
            try:
                await __event_emitter__({
                    "type": "status",
                    "data": {"description": f"Đã xuất tệp Word: {out_filename}", "done": True},
                })
            except Exception:
                pass
