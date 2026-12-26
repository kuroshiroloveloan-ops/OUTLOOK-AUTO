from __future__ import annotations

import json
from pathlib import Path
import re
import sys


def stamp_project_version(repo_root: Path, new_version: str) -> None:
    clean_ver = str(new_version).strip().lstrip("vV")
    if not re.match(r"^\d+\.\d+\.\d+([.\-][0-9A-Za-z._-]+)?$", clean_ver):
        raise ValueError(f"Invalid semantic version: {new_version!r}")

    ver_py = repo_root / "src" / "outlook_assistant" / "version.py"
    ver_txt = ver_py.read_text(encoding="utf-8")
    ver_txt = re.sub(r'APP_VERSION\s*=\s*"[^"]+"', f'APP_VERSION = "{clean_ver}"', ver_txt, count=1)
    ver_py.write_text(ver_txt, encoding="utf-8")

    pyproj = repo_root / "pyproject.toml"
    pyproj_txt = pyproj.read_text(encoding="utf-8")
    pyproj_txt = re.sub(r'(?m)^version\s*=\s*"[^"]+"', f'version = "{clean_ver}"', pyproj_txt, count=1)
    pyproj.write_text(pyproj_txt, encoding="utf-8")

    pkg_json_path = repo_root / "electron" / "package.json"
    pkg = json.loads(pkg_json_path.read_text(encoding="utf-8"))
    pkg["version"] = clean_ver
    pkg_json_path.write_text(json.dumps(pkg, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")


if __name__ == "__main__":
    if len(sys.argv) < 2:
        raise SystemExit("Usage: python scripts/stamp_version.py <version>")
    root = Path(__file__).resolve().parents[1]
    stamp_project_version(root, sys.argv[1])
    print(f"Stamped project version -> {sys.argv[1]}")
