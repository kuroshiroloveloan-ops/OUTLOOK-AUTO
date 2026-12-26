from __future__ import annotations

import hashlib
import os
from pathlib import Path
import time

import httpx


def main() -> None:
    tok = os.environ["GITHUB_TOKEN"]
    owner_repo = os.environ.get("GITHUB_REPOSITORY", "kuroshiroloveloan-ops/OUTLOOK-AUTO")
    ver = os.environ["APP_VERSION"].strip().lstrip("vV")
    tag = os.environ.get("RELEASE_TAG") or f"v{ver}"
    commit_sha = os.environ.get("GITHUB_SHA") or "main"

    repo_root = Path(__file__).resolve().parents[1]
    exe_path = (repo_root / "electron" / "release" / "OutlookWorkAssistant-Setup.exe").resolve()
    if not exe_path.is_file():
        raise FileNotFoundError(f"Expected built Setup EXE not found at {exe_path}")

    size_bytes = exe_path.stat().st_size
    sha256 = hashlib.sha256(exe_path.read_bytes()).hexdigest().upper()

    headers = {
        "Authorization": f"Bearer {tok}",
        "Accept": "application/vnd.github+json",
        "X-GitHub-Api-Version": "2022-11-28",
        "User-Agent": "OutlookWorkAssistant-AutoReleaseCI",
    }

    notes = (
        f"## Trợ Lý Outlook AI — Bản Cài Đặt Tự Động Mới Nhất (`{tag}`)\n\n"
        "Bản cài đặt độc lập **1 file `.exe` duy nhất** (đã tích hợp sẵn **Node + Electron + Giao diện + Nhân xử lý Outlook / Python / SQLite / Đọc PDF-Excel-Word**).\n\n"
        "### Cách cài mới hoặc nâng cấp\n"
        "- **Người cài mới:** Tải **`OutlookWorkAssistant-Setup.exe`** bên dưới và nhấp đúp mở — chạy ngay không cần cài thư viện hay quyền Admin.\n"
        "- **Đồng nghiệp đã cài từ trước:** Bấm nút **`Cập nhật`** ngay trên thanh trên cùng của phần mềm để tự động tải bản mới, nâng cấp và khởi động lại (giữ nguyên 100% cấu hình & lịch sử mail).\n\n"
        "### Thông tin kiểm tra gói cài đặt\n"
        "- **Tên tệp cố định:** `OutlookWorkAssistant-Setup.exe`\n"
        f"- **Phiên bản bản dựng:** `{ver}`\n"
        f"- **Dung lượng:** `{size_bytes / (1024 * 1024):.2f} MB` (`{size_bytes:,}` bytes)\n"
        f"- **SHA-256:** `{sha256}`\n"
    )

    with httpx.Client(timeout=httpx.Timeout(600.0, connect=30.0), follow_redirects=True) as client:
        r_chk = client.get(f"https://api.github.com/repos/{owner_repo}/releases/tags/{tag}", headers=headers)
        if r_chk.status_code == 200:
            rel = r_chk.json()
            rel_id = rel["id"]
            r_upd = client.patch(
                f"https://api.github.com/repos/{owner_repo}/releases/{rel_id}",
                headers=headers,
                json={
                    "name": f"Trợ Lý Outlook AI {tag} — Bản Cài Đặt 1 File .EXE Mới Nhất",
                    "body": notes,
                    "draft": False,
                    "prerelease": False,
                    "make_latest": "true",
                },
            )
            r_upd.raise_for_status()
            rel = r_upd.json()
        else:
            r_create = client.post(
                f"https://api.github.com/repos/{owner_repo}/releases",
                headers=headers,
                json={
                    "tag_name": tag,
                    "target_commitish": commit_sha,
                    "name": f"Trợ Lý Outlook AI {tag} — Bản Cài Đặt 1 File .EXE Mới Nhất",
                    "body": notes,
                    "draft": False,
                    "prerelease": False,
                    "make_latest": "true",
                },
            )
            r_create.raise_for_status()
            rel = r_create.json()

        rel_id = rel["id"]
        for existing_asset in rel.get("assets", []):
            if existing_asset.get("name") == exe_path.name:
                aid = existing_asset["id"]
                client.delete(f"https://api.github.com/repos/{owner_repo}/releases/assets/{aid}", headers=headers)

        upload_url = f"https://uploads.github.com/repos/{owner_repo}/releases/{rel_id}/assets?name={exe_path.name}"
        up_headers = {
            **headers,
            "Content-Type": "application/vnd.microsoft.portable-executable",
            "Content-Length": str(size_bytes),
        }

        def _stream_file():
            with exe_path.open("rb") as fh:
                while True:
                    chunk = fh.read(1024 * 1024)
                    if not chunk:
                        break
                    yield chunk

        t0 = time.perf_counter()
        r_up = client.post(upload_url, headers=up_headers, content=_stream_file())
        r_up.raise_for_status()
        asset = r_up.json()
        dt = time.perf_counter() - t0
        print(f"Published Release: {rel['html_url']}")
        print(f"Uploaded Asset: {asset['name']} ({asset['size']} bytes) in {dt:.1f}s")
        print(f"Permanent Latest URL: https://github.com/{owner_repo}/releases/latest/download/{exe_path.name}")


if __name__ == "__main__":
    main()
