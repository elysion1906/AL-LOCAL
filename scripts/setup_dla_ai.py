"""
Khởi tạo và cấu hình toàn bộ Cổng DLA AI + Bộ trợ lý Management AI:
1. Tài khoản Quản trị viên (Admin) mặc định
2. 3 Nhóm phân quyền người dùng (RBAC): Ban Giám hiệu, Cán bộ Quản lý, Giảng viên & Nhân viên
3. 3 Kho tri thức (Knowledge Bases): Biểu mẫu văn bản, Quy định & Quy chế, Tài liệu & Báo cáo
4. 5 Trợ lý Management AI vận hành trên Qwen3 14B và Gemma 3 4B
"""

import os
import sys
from pathlib import Path
from dotenv import load_dotenv

BASE_DIR = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(BASE_DIR / "scripts"))

from dla_client import DLAPortalClient
from prompts import (
    MANAGEMENT_AI_OVERVIEW_PROMPT,
    TRA_CUU_QUY_DINH_PROMPT,
    PHAN_TICH_BAO_CAO_PROMPT,
    TRO_LY_NHANH_PROMPT,
    build_soan_thao_prompt,
)

load_dotenv(BASE_DIR / ".env")

PORTAL_URL = os.getenv("DLA_PORTAL_URL", "http://127.0.0.1:8080")
ADMIN_EMAIL = os.getenv("DLA_ADMIN_EMAIL", "admin@dla.edu.vn")
ADMIN_PASSWORD = os.getenv("DLA_ADMIN_PASSWORD", "admin123")
ADMIN_NAME = os.getenv("DLA_ADMIN_NAME", "Quản trị viên DLA AI")

KB_BIEU_MAU = "DLA - Biểu mẫu văn bản"
KB_QUY_DINH = "DLA - Quy định & Quy chế"
KB_BAO_CAO = "DLA - Tài liệu & Báo cáo"


def _group_permissions(can_manage_workspace: bool, can_edit_kb: bool) -> dict:
    return {
        "workspace": {
            "models": can_manage_workspace,
            "knowledge": can_edit_kb,
            "prompts": can_manage_workspace,
            "tools": False,
        },
        "chat": {
            "controls": can_manage_workspace,
            "file_upload": True,
            "delete": True,
            "edit": True,
            "continue_response": True,
            "regenerate_response": True,
            "export": True,
            "share": can_manage_workspace,
        },
    }


def grant_groups(group_ids: list[str], permission: str = "read") -> list[dict]:
    return [
        {"principal_type": "group", "principal_id": gid, "permission": permission}
        for gid in group_ids
    ]


def setup_portal(template_catalog_markdown: str = "") -> dict:
    client = DLAPortalClient(PORTAL_URL)
    print(f"[1/4] Đang kết nối tới Cổng DLA AI tại {PORTAL_URL} ...")
    if not client.wait_for_server(timeout=180):
        raise RuntimeError(
            f"Không kết nối được tới {PORTAL_URL}. Hãy đảm bảo Cổng DLA AI đang chạy (start-dla-ai.bat)."
        )

    admin = client.ensure_admin_login(ADMIN_EMAIL, ADMIN_PASSWORD, ADMIN_NAME)
    print(f"[OK] Đã xác thực Quản trị viên: {admin.get('email')} (role={admin.get('role')})")

    # 2. Nhóm phân quyền người dùng (RBAC)
    print("[2/4] Đang thiết lập các nhóm phân quyền người dùng...")
    g_lanh_dao = client.upsert_group(
        name="Ban Giám hiệu & Lãnh đạo",
        description="Toàn quyền sử dụng bộ trợ lý Management AI, xem/cập nhật kho tri thức và tổng hợp báo cáo điều hành.",
        permissions=_group_permissions(can_manage_workspace=True, can_edit_kb=True),
    )
    g_quan_ly = client.upsert_group(
        name="Cán bộ Quản lý & Phòng Ban",
        description="Trưởng/Phó phòng, Khoa, Trung tâm: toàn quyền dùng Management AI, soạn thảo văn bản, phân tích tài liệu và đề xuất biểu mẫu.",
        permissions=_group_permissions(can_manage_workspace=True, can_edit_kb=True),
    )
    g_giang_vien = client.upsert_group(
        name="Giảng viên & Nhân viên",
        description="Quyền sử dụng chuẩn: tra cứu quy định, soạn thảo theo biểu mẫu đã duyệt và trợ lý nhanh (không chỉnh sửa kho dữ liệu gốc).",
        permissions=_group_permissions(can_manage_workspace=False, can_edit_kb=False),
    )
    print(
        f"[OK] Đã tạo/cập nhật 3 nhóm: "
        f"'{g_lanh_dao['name']}', '{g_quan_ly['name']}', '{g_giang_vien['name']}'"
    )

    all_groups = [g_lanh_dao["id"], g_quan_ly["id"], g_giang_vien["id"]]
    mgmt_groups = [g_lanh_dao["id"], g_quan_ly["id"]]

    # 3. Kho tri thức (Knowledge Bases)
    print("[3/4] Đang thiết lập 3 Kho tri thức DLA...")
    kb_bieu_mau = client.upsert_knowledge(
        name=KB_BIEU_MAU,
        description="Kho biểu mẫu văn bản hành chính chuẩn của Trường ĐH Kinh tế Công nghiệp Long An (đồng bộ từ kho-du-lieu/01-bieu-mau-van-ban).",
        access_grants=grant_groups(mgmt_groups, "write") + grant_groups(all_groups, "read"),
    )
    kb_quy_dinh = client.upsert_knowledge(
        name=KB_QUY_DINH,
        description="Kho văn bản quy định, quy chế đào tạo, quy chế chi tiêu nội bộ, văn thư (đồng bộ từ kho-du-lieu/02-quy-dinh-quy-che).",
        access_grants=grant_groups(mgmt_groups, "write") + grant_groups(all_groups, "read"),
    )
    kb_bao_cao = client.upsert_knowledge(
        name=KB_BAO_CAO,
        description="Kho tài liệu quản lý, báo cáo định kỳ và số liệu tổng hợp (đồng bộ từ kho-du-lieu/03-bao-cao-tai-lieu).",
        access_grants=grant_groups(mgmt_groups, "write") + grant_groups(mgmt_groups, "read"),
    )
    print("[OK] Đã khởi tạo 3 Kho tri thức DLA.")

    # 4. Cài đặt Filter nạp nguyên văn biểu mẫu DLA
    filter_path = BASE_DIR / "scripts" / "dla_template_filter.py"
    active_filter_ids: list[str] = []
    if filter_path.exists():
        fn = client.upsert_filter_function(
            func_id="dla_template_matcher",
            name="DLA Template Matcher",
            description="Tự động nhận diện và nạp nguyên văn biểu mẫu gốc của Trường DLA vào ngữ cảnh soạn thảo.",
            content=filter_path.read_text(encoding="utf-8"),
        )
        if fn.get("is_active"):
            active_filter_ids = ["dla_template_matcher"]
            print("[OK] Đã kích hoạt bộ lọc nạp nguyên văn biểu mẫu DLA (dla_template_matcher).")

    # 5. Các trợ lý Management AI (4 trợ lý chuyên biệt, không trùng lặp)
    print("[4/4] Đang thiết lập bộ 4 Trợ lý DLA AI (Qwen3 14B & Gemma 3 4B)...")

    client.upsert_model(
        model_id="dla-soan-thao",
        name="DLA Soạn thảo Văn bản (Xuất Word)",
        base_model_id="qwen3:14b",
        system_prompt=build_soan_thao_prompt(template_catalog_markdown),
        description="Soạn và XUẤT THẲNG TỆP WORD (.docx) đúng 100% nguyên mẫu gốc DLA (Công văn, Tờ trình, Quyết định, Thông báo, Đơn từ, Biên bản).",
        knowledge_collections=[],
        suggestion_prompts=[
            {"content": "Xem kho biểu mẫu chuẩn của Trường DLA"},
            {"content": "Soạn Tờ trình xin chủ trương Hiệu trưởng cho Phòng CNTT triển khai Cổng DLA AI trong tháng 01/2027"},
            {"content": "Soạn Đơn xin nghỉ phép dưới 3 ngày cho Nguyễn Văn An, Phòng Đào tạo, nghỉ ngày 28-29/12/2026 lý do việc gia đình"},
            {"content": "Soạn Thông báo lịch nghỉ Tết Nguyên đán 2027 cho toàn thể cán bộ, giảng viên và sinh viên Trường DLA"},
        ],
        access_grants=grant_groups(all_groups, "read"),
        temperature=0.25,
        filter_ids=active_filter_ids,
        num_ctx=16384,
        think=True,
    )

    client.upsert_model(
        model_id="dla-tra-cuu",
        name="DLA Tra cứu Quy định",
        base_model_id="qwen3:14b",
        system_prompt=TRA_CUU_QUY_DINH_PROMPT,
        description="Tra cứu chính xác quy định, quy chế, quy trình nội bộ của Trường DLA có trích dẫn rõ văn bản và điều khoản.",
        knowledge_collections=[kb_quy_dinh],
        suggestion_prompts=[
            {"content": "Trong kho quy định hiện có những văn bản nào?"},
            {"content": "Tra cứu quy trình và hồ sơ cần chuẩn bị theo quy định hiện hành của Trường"},
            {"content": "Tóm tắt các mốc thời gian và trách nhiệm của các đơn vị trong quy định này"},
        ],
        access_grants=grant_groups(all_groups, "read"),
        temperature=0.1,
        is_active=False,
        hidden=True,
    )

    client.upsert_model(
        model_id="dla-bao-cao",
        name="DLA Phân tích & Báo cáo",
        base_model_id="qwen3:14b",
        system_prompt=PHAN_TICH_BAO_CAO_PROMPT,
        description="Phân tích tài liệu đính kèm, đối chiếu số liệu và tổng hợp báo cáo quản trị cho Ban Giám hiệu.",
        knowledge_collections=[kb_bao_cao, kb_quy_dinh],
        suggestion_prompts=[
            {"content": "Phân tích tài liệu đính kèm và lập bản tóm tắt điều hành (Executive Summary) cho Lãnh đạo"},
            {"content": "Tổng hợp số liệu từ các báo cáo sau thành bảng so sánh và nhận xét xu hướng"},
            {"content": "Xây dựng bảng kế hoạch hành động (Đầu việc | Chủ trì | Phối hợp | Hạn hoàn thành | KPI)"},
        ],
        access_grants=grant_groups(mgmt_groups, "read"),
        temperature=0.2,
        is_active=False,
        hidden=True,
    )

    client.upsert_model(
        model_id="dla-tro-ly-nhanh",
        name="DLA Trợ lý Nhanh (Gemma 3)",
        base_model_id="gemma3:4b",
        system_prompt=TRO_LY_NHANH_PROMPT,
        description="Trợ lý tốc độ cao (Gemma 3 4B) dùng cho soạn email, tóm tắt nhanh, kiểm tra chính tả và dịch thuật.",
        knowledge_collections=[],
        suggestion_prompts=[
            {"content": "Viết email trang trọng mời họp gửi các Trưởng phòng/Khoa"},
            {"content": "Rà soát lỗi chính tả và chỉnh văn phong hành chính cho đoạn văn sau"},
            {"content": "Tóm tắt nhanh nội dung sau thành 5 gạch đầu dòng"},
        ],
        access_grants=grant_groups(all_groups, "read"),
        temperature=0.35,
        is_active=False,
        hidden=True,
    )

    print("[OK] Đã cấu hình xong 5 Trợ lý Management AI trên Cổng DLA AI!")

    # 5b. Ẩn toàn bộ các mô hình nền / mô hình nhúng Ollama khỏi danh sách chọn để tránh trùng lặp & rối giao diện
    for bm in ["qwen3:14b", "gemma3:4b"]:
        client.hide_base_model(
            bm,
            keep_active_for_inheritance=True,
            access_grants=grant_groups(all_groups, "read"),
        )
    for bm in ["bge-m3:latest", "qwen3-vl:8b", "qwen3:8b", "tro-ly-ai:latest"]:
        client.hide_base_model(bm, keep_active_for_inheritance=False)
    print("[OK] Đã ẩn 6 mô hình nền/trùng lặp khỏi danh sách chọn (vẫn giữ động cơ Qwen3 14B & Gemma 3 4B hoạt động).")

    # 6. Cấu hình cổng: bật đăng ký (chờ duyệt pending), đặt mô hình mặc định & ghim 5 trợ lý, tạo tài khoản mẫu 3 nhóm quyền
    try:
        h = client._headers()
        cfg_r = client.session.get(f"{client.base_url}/api/v1/auths/admin/config", headers=h, timeout=15)
        if cfg_r.status_code == 200:
            cfg = cfg_r.json()
            cfg["ENABLE_SIGNUP"] = True
            cfg["DEFAULT_USER_ROLE"] = "pending"
            cfg["PENDING_USER_OVERLAY_TITLE"] = "Tài khoản đang chờ Quản trị viên DLA AI phê duyệt"
            cfg["PENDING_USER_OVERLAY_CONTENT"] = (
                "Tài khoản của bạn đã được đăng ký thành công. "
                "Vui lòng liên hệ Quản trị viên Cổng DLA AI để kích hoạt và phân quyền theo đơn vị."
            )
            client.session.post(f"{client.base_url}/api/v1/auths/admin/config", headers=h, json=cfg, timeout=15)

        mcfg_r = client.session.get(f"{client.base_url}/api/v1/configs/models", headers=h, timeout=15)
        if mcfg_r.status_code == 200:
            mcfg = mcfg_r.json()
            mcfg["DEFAULT_MODELS"] = "dla-soan-thao"
            mcfg["DEFAULT_PINNED_MODELS"] = "dla-soan-thao"
            mcfg["MODEL_ORDER_LIST"] = ["dla-soan-thao"]
            client.session.post(f"{client.base_url}/api/v1/configs/models", headers=h, json=mcfg, timeout=15)

        # Tạo tài khoản mẫu cho 3 nhóm phân quyền (nếu chưa có) & gắn vào nhóm tương ứng
        users_r = client.session.get(f"{client.base_url}/api/v1/users/", headers=h, timeout=15)
        existing_users = {
            u["email"]: u["id"] for u in (users_r.json().get("users", []) if users_r.status_code == 200 else [])
        }
        demo_accounts = [
            ("lanhdao@dla.edu.vn", "Ban Giám hiệu (Mẫu)", "lanhdao123", "user", g_lanh_dao["id"]),
            ("quanly@dla.edu.vn", "Cán bộ Quản lý (Mẫu)", "quanly123", "user", g_quan_ly["id"]),
            ("giangvien@dla.edu.vn", "Giảng viên DLA (Mẫu)", "giangvien123", "user", g_giang_vien["id"]),
        ]
        for email, full_name, pwd, role, gid in demo_accounts:
            uid = existing_users.get(email)
            if not uid:
                ra = client.session.post(
                    f"{client.base_url}/api/v1/auths/add",
                    headers=h,
                    json={"name": full_name, "email": email, "password": pwd, "role": role},
                    timeout=15,
                )
                if ra.status_code == 200:
                    uid = ra.json().get("id")
            if uid and gid:
                client.session.post(
                    f"{client.base_url}/api/v1/groups/id/{gid}/users/add",
                    headers=h,
                    json={"user_ids": [uid]},
                    timeout=15,
                )

        # Gắn Admin vào nhóm Ban Giám hiệu và đặt ngôn ngữ Tiếng Việt
        admin_id = existing_users.get(ADMIN_EMAIL)
        if admin_id:
            client.session.post(
                f"{client.base_url}/api/v1/groups/id/{g_lanh_dao['id']}/users/add",
                headers=h,
                json={"user_ids": [admin_id]},
                timeout=15,
            )
        client.session.post(
            f"{client.base_url}/api/v1/users/user/settings/update",
            headers=h,
            json={"ui": {"locale": "vi-VN", "version": "0.14.3"}},
            timeout=15,
        )
        print("[OK] Đã cấu hình mô hình mặc định, bật đăng ký chờ duyệt, tiếng Việt và 3 tài khoản mẫu phân quyền.")
    except Exception as e:
        print(f"[WARN] Cấu hình bổ sung cổng gặp lưu ý nhỏ: {e}")

    return {
        "client": client,
        "groups": {
            "lanh_dao": g_lanh_dao,
            "quan_ly": g_quan_ly,
            "giang_vien": g_giang_vien,
        },
        "knowledge": {
            "bieu_mau": kb_bieu_mau,
            "quy_dinh": kb_quy_dinh,
            "bao_cao": kb_bao_cao,
        },
    }


if __name__ == "__main__":
    setup_portal()
