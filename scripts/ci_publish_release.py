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
    rel_dir = (repo_root / "electron" / "release").resolve()
    setup_exe = rel_dir / "OutlookWorkAssistant-Setup.exe"
    portable_exe = rel_dir / "OutlookWorkAssistant-Portable.exe"
    for p in (setup_exe, portable_exe):
        if not p.is_file():
            raise FileNotFoundError(f"Expected built EXE not found at {p}")

    setup_size = setup_exe.stat().st_size
    setup_sha = hashlib.sha256(setup_exe.read_bytes()).hexdigest().upper()
    port_size = portable_exe.stat().st_size
    port_sha = hashlib.sha256(portable_exe.read_bytes()).hexdigest().upper()

    headers = {
        "Authorization": f"Bearer {tok}",
        "Accept": "application/vnd.github+json",
        "X-GitHub-Api-Version": "2022-11-28",
        "User-Agent": "OutlookWorkAssistant-AutoReleaseCI",
    }

    notes = (
        f"Phiên bản mới: **{tag}**\n\n"
        f"- `OutlookWorkAssistant-Setup.exe` ({setup_size / (1024 * 1024):.1f} MB) — SHA-256: `{setup_sha}`\n"
        f"- `OutlookWorkAssistant-Portable.exe` ({port_size / (1024 * 1024):.1f} MB) — SHA-256-PORTABLE: `{port_sha}`\n"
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
                    "name": f"Trợ Lý Outlook AI {tag} (Single-File Setup & Portable .EXE)",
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
                    "name": f"Trợ Lý Outlook AI {tag} (Single-File Setup & Portable .EXE)",
                    "body": notes,
                    "draft": False,
                    "prerelease": False,
                    "make_latest": "true",
                },
            )
            r_create.raise_for_status()
            rel = r_create.json()

        rel_id = rel["id"]
        target_names = {setup_exe.name, portable_exe.name}
        for existing_asset in rel.get("assets", []):
            if existing_asset.get("name") in target_names:
                aid = existing_asset["id"]
                client.delete(f"https://api.github.com/repos/{owner_repo}/releases/assets/{aid}", headers=headers)

        for exe_file in (setup_exe, portable_exe):
            fsize = exe_file.stat().st_size
            upload_url = f"https://uploads.github.com/repos/{owner_repo}/releases/{rel_id}/assets?name={exe_file.name}"
            up_headers = {
                **headers,
                "Content-Type": "application/vnd.microsoft.portable-executable",
                "Content-Length": str(fsize),
            }

            def _stream_file(p: Path = exe_file):
                with p.open("rb") as fh:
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
            print(f"Uploaded Asset: {asset['name']} ({asset['size']} bytes) in {dt:.1f}s")

        print(f"Published Release: {rel['html_url']}")


if __name__ == "__main__":
    main()
