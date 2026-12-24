import json
import logging
import os
import urllib.error
import urllib.parse
import urllib.request
from pathlib import Path

logger = logging.getLogger("yadisk_sync")

RESERVED_NAMES = {".env", ".git", ".venv", ".gitignore", ".ds_store"}


def _load_local_env() -> None:
    for base in (Path(__file__).resolve().parent, Path.cwd()):
        env_file = base / ".env"
        if env_file.exists():
            for line in env_file.read_text(encoding="utf-8-sig").splitlines():
                line = line.strip()
                if line and not line.startswith("#") and "=" in line:
                    k, v = line.split("=", 1)
                    os.environ.setdefault(k.strip(), v.strip().strip('"').strip("'"))
            break


def _is_reserved_name(path_str: str) -> bool:
    parts = [p.lower() for p in Path(path_str).parts]
    return any(p in RESERVED_NAMES or p.startswith(".env") for p in parts)


def _api_request(method: str, url: str, token: str, data: bytes | None = None, content_type: str | None = None) -> tuple[int, bytes]:
    headers = {"Authorization": f"OAuth {token}"}
    if content_type:
        headers["Content-Type"] = content_type
    req = urllib.request.Request(url, data=data, headers=headers, method=method)
    try:
        with urllib.request.urlopen(req, timeout=30) as resp:
            return resp.status, resp.read()
    except urllib.error.HTTPError as e:
        return e.code, e.read()


def _ensure_folder(remote_folder: str, token: str) -> None:
    parts = [p for p in remote_folder.strip("/").split("/") if p]
    current = ""
    for part in parts:
        current = f"{current}/{part}"
        q = urllib.parse.urlencode({"path": f"disk:{current}"})
        _api_request("PUT", f"https://cloud-api.yandex.net/v1/disk/resources?{q}", token)


def upload_file(local_path: str, remote_subpath: str) -> bool:
    _load_local_env()
    if _is_reserved_name(local_path) or _is_reserved_name(remote_subpath):
        logger.warning("Refusing to upload reserved file: %s", local_path)
        return False

    token = os.environ.get("YADISK_TOKEN", "").strip()
    if not token:
        logger.warning("YADISK_TOKEN not set, skipping upload of %s", local_path)
        return False

    src = Path(local_path)
    if not src.exists() or not src.is_file():
        logger.warning("File not found for upload: %s", local_path)
        return False

    root_folder = os.environ.get("YADISK_FOLDER", "/BogaMapsBackups").strip() or "/BogaMapsBackups"
    full_remote = f"/{root_folder.strip('/')}/{remote_subpath.lstrip('/')}"
    parent_folder = str(Path(full_remote).parent).replace("\\", "/")

    try:
        _ensure_folder(parent_folder, token)
        q = urllib.parse.urlencode({"path": f"disk:{full_remote}", "overwrite": "true"})
        status, body = _api_request("GET", f"https://cloud-api.yandex.net/v1/disk/resources/upload?{q}", token)
        if status != 200:
            logger.warning("Yandex Disk upload URL error (%s): %s", status, body.decode("utf-8", "ignore"))
            return False

        href = json.loads(body.decode("utf-8")).get("href")
        if not href:
            return False

        put_req = urllib.request.Request(href, data=src.read_bytes(), method="PUT")
        with urllib.request.urlopen(put_req, timeout=60) as put_resp:
            return put_resp.status in (200, 201, 202)
    except Exception as exc:
        logger.warning("Yandex Disk upload failed for %s: %s", local_path, exc)
        return False
