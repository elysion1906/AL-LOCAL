"""
REST API Client cho Cổng DLA AI (Open WebUI 0.14+).
Hỗ trợ đăng nhập quản trị, quản lý nhóm phân quyền, kho tri thức và trợ lý AI.
"""

from pathlib import Path
from typing import Any, Dict, List, Optional
import time
import requests


class DLAPortalClient:
    def __init__(self, base_url: str):
        self.base_url = base_url.rstrip("/")
        self.session = requests.Session()
        self.token: Optional[str] = None

    def _headers(self) -> Dict[str, str]:
        h = {"Accept": "application/json"}
        if self.token:
            h["Authorization"] = f"Bearer {self.token}"
        return h

    def wait_for_server(self, timeout: int = 180) -> bool:
        deadline = time.time() + timeout
        while time.time() < deadline:
            try:
                r = self.session.get(f"{self.base_url}/health", timeout=3)
                if r.status_code == 200:
                    return True
            except requests.RequestException:
                pass
            time.sleep(2)
        return False

    def ensure_admin_login(self, email: str, password: str, name: str) -> Dict[str, Any]:
        # Thử đăng nhập trước
        r = self.session.post(
            f"{self.base_url}/api/v1/auths/signin",
            json={"email": email, "password": password},
            timeout=15,
        )
        if r.status_code == 200:
            data = r.json()
            self.token = data["token"]
            return data

        # Nếu hệ thống mới tinh chưa có admin, đăng ký tài khoản đầu tiên (mặc định là admin)
        r2 = self.session.post(
            f"{self.base_url}/api/v1/auths/signup",
            json={"name": name, "email": email, "password": password},
            timeout=15,
        )
        if r2.status_code == 200:
            data = r2.json()
            self.token = data["token"]
            return data

        raise RuntimeError(
            f"Không thể đăng nhập hoặc khởi tạo tài khoản quản trị ({email}). "
            f"Signin: {r.status_code} {r.text} | Signup: {r2.status_code} {r2.text}"
        )

    # ---------- GROUPS (PHÂN QUYỀN) ----------
    def list_groups(self) -> List[Dict[str, Any]]:
        r = self.session.get(f"{self.base_url}/api/v1/groups/", headers=self._headers(), timeout=15)
        r.raise_for_status()
        data = r.json()
        if isinstance(data, dict) and "items" in data:
            return data["items"]
        return data

    def upsert_group(self, name: str, description: str, permissions: Dict[str, Any]) -> Dict[str, Any]:
        existing = {g["name"]: g for g in self.list_groups()}
        if name in existing:
            gid = existing[name]["id"]
            r = self.session.post(
                f"{self.base_url}/api/v1/groups/id/{gid}/update",
                headers=self._headers(),
                json={"name": name, "description": description, "permissions": permissions},
                timeout=15,
            )
            r.raise_for_status()
            return r.json()

        r = self.session.post(
            f"{self.base_url}/api/v1/groups/create",
            headers=self._headers(),
            json={"name": name, "description": description, "permissions": permissions},
            timeout=15,
        )
        r.raise_for_status()
        created = r.json()
        # Đảm bảo permissions được cập nhật đầy đủ
        gid = created["id"]
        r2 = self.session.post(
            f"{self.base_url}/api/v1/groups/id/{gid}/update",
            headers=self._headers(),
            json={"name": name, "description": description, "permissions": permissions},
            timeout=15,
        )
        if r2.status_code == 200:
            return r2.json()
        return created

    # ---------- KNOWLEDGE BASES (KHO TRI THỨC) ----------
    def list_knowledge(self) -> List[Dict[str, Any]]:
        r = self.session.get(f"{self.base_url}/api/v1/knowledge/", headers=self._headers(), timeout=15)
        r.raise_for_status()
        data = r.json()
        if isinstance(data, dict) and "items" in data:
            return data["items"]
        return data

    def upsert_knowledge(
        self,
        name: str,
        description: str,
        access_grants: Optional[List[Dict[str, str]]] = None,
    ) -> Dict[str, Any]:
        existing = {k["name"]: k for k in self.list_knowledge()}
        if name in existing:
            kb = existing[name]
            kb_id = kb["id"]
            r = self.session.post(
                f"{self.base_url}/api/v1/knowledge/{kb_id}/update",
                headers=self._headers(),
                json={"name": name, "description": description},
                timeout=60,
            )
            r.raise_for_status()
            if access_grants is not None:
                self.update_knowledge_access(kb_id, access_grants)
            return r.json()

        payload: Dict[str, Any] = {"name": name, "description": description}
        if access_grants is not None:
            payload["access_grants"] = access_grants
        r = self.session.post(
            f"{self.base_url}/api/v1/knowledge/create",
            headers=self._headers(),
            json=payload,
            timeout=60,
        )
        r.raise_for_status()
        created = r.json()
        if access_grants is not None:
            self.update_knowledge_access(created["id"], access_grants)
        return created

    def update_knowledge_access(self, kb_id: str, access_grants: List[Dict[str, str]]) -> None:
        r = self.session.post(
            f"{self.base_url}/api/v1/knowledge/{kb_id}/access/update",
            headers=self._headers(),
            json={"access_grants": access_grants},
            timeout=15,
        )
        if r.status_code not in (200, 201):
            print(f"[WARN] Không thể cập nhật access_grants cho KB {kb_id}: {r.status_code} {r.text}")

    def list_knowledge_files(self, kb_id: str) -> List[Dict[str, Any]]:
        r = self.session.get(
            f"{self.base_url}/api/v1/knowledge/{kb_id}/files",
            headers=self._headers(),
            timeout=15,
        )
        r.raise_for_status()
        data = r.json()
        if isinstance(data, dict) and "items" in data:
            return data["items"]
        return data

    def reset_knowledge(self, kb_id: str) -> None:
        r = self.session.post(
            f"{self.base_url}/api/v1/knowledge/{kb_id}/reset",
            headers=self._headers(),
            timeout=30,
        )
        r.raise_for_status()

    # ---------- FILES ----------
    def upload_file(self, filepath: Path, wait_processed: bool = True, timeout: int = 120) -> Dict[str, Any]:
        with open(filepath, "rb") as f:
            r = self.session.post(
                f"{self.base_url}/api/v1/files/",
                headers=self._headers(),
                files={"file": (filepath.name, f)},
                timeout=60,
            )
        r.raise_for_status()
        file_obj = r.json()
        file_id = file_obj["id"]

        if wait_processed:
            deadline = time.time() + timeout
            while time.time() < deadline:
                st = self.session.get(
                    f"{self.base_url}/api/v1/files/{file_id}/process/status",
                    headers=self._headers(),
                    timeout=15,
                )
                if st.status_code == 200:
                    body = st.json()
                    status_val = body.get("status")
                    if status_val == "completed":
                        break
                    if status_val == "failed":
                        raise RuntimeError(f"Xử lý tệp thất bại ({filepath.name}): {body.get('error')}")
                time.sleep(1.5)
        return file_obj

    def add_file_to_knowledge(self, kb_id: str, file_id: str) -> Dict[str, Any]:
        r = self.session.post(
            f"{self.base_url}/api/v1/knowledge/{kb_id}/file/add",
            headers=self._headers(),
            json={"file_id": file_id},
            timeout=120,
        )
        r.raise_for_status()
        return r.json()

    def remove_file_from_knowledge(self, kb_id: str, file_id: str) -> None:
        r = self.session.post(
            f"{self.base_url}/api/v1/knowledge/{kb_id}/file/remove",
            headers=self._headers(),
            json={"file_id": file_id},
            timeout=30,
        )
        if r.status_code not in (200, 404):
            print(f"[WARN] Xóa file {file_id} khỏi KB {kb_id} trả về {r.status_code}: {r.text}")

    # ---------- FUNCTIONS / FILTERS ----------
    def upsert_filter_function(self, func_id: str, name: str, description: str, content: str) -> Dict[str, Any]:
        payload = {
            "id": func_id,
            "name": name,
            "content": content,
            "meta": {"description": description},
        }
        r_check = self.session.get(
            f"{self.base_url}/api/v1/functions/id/{func_id}",
            headers=self._headers(),
            timeout=15,
        )
        if r_check.status_code == 200 and r_check.text and r_check.text != "null":
            r = self.session.post(
                f"{self.base_url}/api/v1/functions/id/{func_id}/update",
                headers=self._headers(),
                json=payload,
                timeout=20,
            )
            r.raise_for_status()
            fn = r.json()
        else:
            r = self.session.post(
                f"{self.base_url}/api/v1/functions/create",
                headers=self._headers(),
                json=payload,
                timeout=20,
            )
            r.raise_for_status()
            fn = r.json()

        # Đảm bảo filter đang được bật (is_active = True)
        if not fn.get("is_active", False):
            rt = self.session.post(
                f"{self.base_url}/api/v1/functions/id/{func_id}/toggle",
                headers=self._headers(),
                timeout=15,
            )
            if rt.status_code == 200:
                fn = rt.json()
        return fn

    # ---------- MODELS / ASSISTANTS (MANAGEMENT AI) ----------
    def list_custom_models(self) -> List[Dict[str, Any]]:
        r = self.session.get(
            f"{self.base_url}/api/v1/models/list",
            headers=self._headers(),
            timeout=15,
        )
        if r.status_code != 200:
            r = self.session.get(
                f"{self.base_url}/api/v1/models/",
                headers=self._headers(),
                timeout=15,
            )
        r.raise_for_status()
        data = r.json()
        if isinstance(data, dict) and "items" in data:
            return data["items"]
        if isinstance(data, dict) and "data" in data:
            return data["data"]
        return data

    def get_model(self, model_id: str) -> Optional[Dict[str, Any]]:
        r = self.session.get(
            f"{self.base_url}/api/v1/models/model",
            headers=self._headers(),
            params={"id": model_id},
            timeout=15,
        )
        if r.status_code == 200 and r.text and r.text != "null":
            return r.json()
        return None

    def hide_base_model(
        self,
        base_id: str,
        keep_active_for_inheritance: bool = False,
        display_name: str = "",
        access_grants: Optional[List[Dict[str, str]]] = None,
    ) -> None:
        """
        Ẩn mô hình nền/nhúng khỏi danh sách chọn:
        - keep_active_for_inheritance=True (qwen3:14b, gemma3:4b): giữ is_active=True + meta.hidden=True + access_grants đọc cho mọi nhóm để các tài khoản non-admin (lanhdao, quanly, giangvien) vẫn chạy được trợ lý DLA kế thừa mà không thấy mô hình nền trong menu chọn.
        - keep_active_for_inheritance=False (bge-m3, qwen3-vl:8b...): tắt hẳn is_active=False.
        """
        payload: Dict[str, Any] = {
            "id": base_id,
            "base_model_id": None,
            "name": display_name or base_id,
            "params": {},
            "meta": {"hidden": True},
            "is_active": keep_active_for_inheritance,
            "access_grants": access_grants or [],
        }
        existing = self.get_model(base_id)
        if existing:
            r = self.session.post(
                f"{self.base_url}/api/v1/models/model/update",
                headers=self._headers(),
                params={"id": base_id},
                json=payload,
                timeout=15,
            )
        else:
            r = self.session.post(
                f"{self.base_url}/api/v1/models/create",
                headers=self._headers(),
                json=payload,
                timeout=15,
            )
        if r.status_code not in (200, 201):
            print(f"[WARN] Không thể ẩn mô hình nền {base_id}: {r.status_code} {r.text}")
        if access_grants is not None:
            self.session.post(
                f"{self.base_url}/api/v1/models/model/access/update",
                headers=self._headers(),
                json={"id": base_id, "access_grants": access_grants},
                timeout=15,
            )

    def upsert_model(
        self,
        model_id: str,
        name: str,
        base_model_id: str,
        system_prompt: str,
        description: str,
        knowledge_collections: List[Dict[str, Any]],
        suggestion_prompts: List[Dict[str, str]],
        access_grants: Optional[List[Dict[str, str]]] = None,
        temperature: float = 0.25,
        filter_ids: Optional[List[str]] = None,
        num_ctx: int = 16384,
        think: Optional[bool] = None,
        is_active: bool = True,
        hidden: bool = False,
    ) -> Dict[str, Any]:
        params: Dict[str, Any] = {
            "system": system_prompt,
            "temperature": temperature,
            "num_ctx": num_ctx,
        }
        if think is not None:
            params["think"] = think
        if knowledge_collections:
            params["function_calling"] = "legacy"

        meta: Dict[str, Any] = {
            "profile_image_url": "/static/logo.png",
            "description": description,
            "hidden": hidden,
            "capabilities": {
                "vision": False,
                "file_upload": True,
                "file_context": True,
                "citations": True,
                "status_updates": True,
            },
            "suggestion_prompts": suggestion_prompts,
            "knowledge": [
                {
                    "type": "collection",
                    "id": kb["id"],
                    "name": kb["name"],
                    "description": kb.get("description", ""),
                }
                for kb in knowledge_collections
            ],
        }
        if filter_ids:
            meta["filterIds"] = filter_ids

        payload: Dict[str, Any] = {
            "id": model_id,
            "base_model_id": base_model_id,
            "name": name,
            "params": params,
            "meta": meta,
            "is_active": is_active,
        }
        if access_grants is not None:
            payload["access_grants"] = access_grants

        existing = self.get_model(model_id)
        if existing:
            r = self.session.post(
                f"{self.base_url}/api/v1/models/model/update",
                headers=self._headers(),
                params={"id": model_id},
                json=payload,
                timeout=20,
            )
            r.raise_for_status()
            res = r.json()
        else:
            r = self.session.post(
                f"{self.base_url}/api/v1/models/create",
                headers=self._headers(),
                json=payload,
                timeout=20,
            )
            r.raise_for_status()
            res = r.json()

        if access_grants is not None:
            ra = self.session.post(
                f"{self.base_url}/api/v1/models/model/access/update",
                headers=self._headers(),
                json={"id": model_id, "access_grants": access_grants},
                timeout=15,
            )
            if ra.status_code not in (200, 201):
                print(f"[WARN] Cập nhật access_grants cho model {model_id}: {ra.status_code} {ra.text}")
        return res
