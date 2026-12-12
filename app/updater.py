from __future__ import annotations

import json
import shutil
import subprocess
import sys
import tempfile
import time
import unicodedata
import urllib.error
import urllib.request
import zipfile
from pathlib import Path
from typing import Any

DEFAULT_REPO = "Hakil-Kim/SegokExpenseApp"
DEFAULT_BRANCH = "main"

# 업데이트 시 교체 허용할 프로그램 파일 패턴 (사용자 데이터 app/data, uploads, 영수증, output, *.xlsx 는 절대 건드리지 않음)
ALLOWED_EXACT_FILES = {
    "requirements.txt",
    "version.json",
    "README_WINDOWS.md",
    "start_windows.bat",
    "install_windows.bat",
    "build_setup_exe.bat",
}
ALLOWED_PREFIXES = (
    "app/static/",
    "installer/",
)
ALLOWED_APP_ROOT_EXTS = {".py", ".ps1"}


def _parse_version(ver: str) -> tuple[int, ...]:
    nums: list[int] = []
    for part in (ver or "0.0.0").strip().lstrip("vV").split("."):
        digits = "".join(ch for ch in part if ch.isdigit())
        nums.append(int(digits) if digits else 0)
    while len(nums) < 3:
        nums.append(0)
    return tuple(nums)


def read_local_version_info(project_root: Path) -> dict[str, Any]:
    ver_file = project_root / "version.json"
    info = {
        "version": "1.0.0",
        "repo": DEFAULT_REPO,
        "branch": DEFAULT_BRANCH,
        "notes": "",
    }
    if ver_file.exists():
        try:
            loaded = json.loads(ver_file.read_text(encoding="utf-8-sig"))
            if isinstance(loaded, dict):
                info.update({k: v for k, v in loaded.items() if v is not None})
        except Exception:
            pass
    return info


def _is_updatable_relpath(rel_posix: str) -> bool:
    if not rel_posix or rel_posix.endswith("/"):
        return False
    norm = unicodedata.normalize("NFC", rel_posix)
    # 사용자 데이터 및 배포용 설치 파일(.exe) 절대 보호/제외
    if norm.startswith((
        "app/data/",
        "app/uploads/",
        "output/",
        "영수증/",
        "logs/",
        ".venv/",
        "dist/",
        "설치프로그램(build완료)/",
    )):
        return False
    if norm.lower().endswith((".xlsx", ".exe")):
        return False

    if norm in ALLOWED_EXACT_FILES:
        return True
    if any(norm.startswith(prefix) for prefix in ALLOWED_PREFIXES):
        return True
    p = Path(norm)
    if len(p.parts) == 2 and p.parts[0] == "app" and p.suffix.lower() in ALLOWED_APP_ROOT_EXTS:
        return True
    return False


def _fetch_remote_version_json(repo: str, branch: str) -> dict[str, Any]:
    """1순위: GitHub API(실시간, CDN 캐시 없음) / 2순위: raw.githubusercontent.com 폴백."""
    api_url = f"https://api.github.com/repos/{repo}/contents/version.json?ref={branch}"
    api_req = urllib.request.Request(
        api_url,
        headers={
            "User-Agent": "SegokExpenseApp-Updater",
            "Accept": "application/vnd.github.raw+json",
            "Cache-Control": "no-cache",
        },
    )
    try:
        with urllib.request.urlopen(api_req, timeout=15) as resp:
            return json.loads(resp.read().decode("utf-8-sig"))
    except urllib.error.HTTPError as e:
        if e.code == 404:
            raise RuntimeError(
                f"GitHub 저장소({repo})에서 version.json을 찾을 수 없습니다. "
                "최신 코드가 GitHub에 업로드되어 있는지 확인해 주세요."
            )
        # 403(rate limit) 등 기타 HTTP 오류 시 raw URL로 폴백
    except Exception:
        pass

    raw_url = f"https://raw.githubusercontent.com/{repo}/{branch}/version.json?t={int(time.time())}"
    raw_req = urllib.request.Request(
        raw_url,
        headers={"User-Agent": "SegokExpenseApp-Updater", "Cache-Control": "no-cache"},
    )
    try:
        with urllib.request.urlopen(raw_req, timeout=15) as resp:
            return json.loads(resp.read().decode("utf-8-sig"))
    except urllib.error.HTTPError as e:
        if e.code == 404:
            raise RuntimeError(
                f"GitHub 저장소({repo})에서 version.json을 찾을 수 없습니다. "
                "최신 코드가 GitHub에 업로드되어 있는지 확인해 주세요."
            )
        raise RuntimeError(f"GitHub 업데이트 확인 실패 (HTTP {e.code})")
    except Exception as e:
        raise RuntimeError(f"인터넷 연결 또는 GitHub 접속에 실패했습니다: {e}")


def check_for_updates(project_root: Path) -> dict[str, Any]:
    """GitHub 저장소의 최신 version.json을 조회해 업데이트 가능 여부를 반환한다."""
    local = read_local_version_info(project_root)
    repo = str(local.get("repo") or DEFAULT_REPO).strip()
    branch = str(local.get("branch") or DEFAULT_BRANCH).strip()
    current_ver = str(local.get("version") or "1.0.0").strip()

    remote_data = _fetch_remote_version_json(repo, branch)

    latest_ver = str(remote_data.get("version") or current_ver).strip()
    notes = str(remote_data.get("notes") or "").strip()
    has_update = _parse_version(latest_ver) > _parse_version(current_ver)

    return {
        "ok": True,
        "repo": repo,
        "branch": branch,
        "current_version": current_ver,
        "latest_version": latest_ver,
        "has_update": has_update,
        "notes": notes,
    }


def apply_update(project_root: Path) -> dict[str, Any]:
    """GitHub 최신 브랜치 압축본을 내려받아 사용자 데이터는 보존하고 프로그램 코드만 안전하게 업데이트한다."""
    status = check_for_updates(project_root)
    repo = status["repo"]
    branch = status["branch"]

    zip_url = f"https://github.com/{repo}/archive/refs/heads/{branch}.zip"
    req = urllib.request.Request(zip_url, headers={"User-Agent": "SegokExpenseApp-Updater"})

    old_req_path = project_root / "requirements.txt"
    old_req_text = old_req_path.read_text(encoding="utf-8", errors="ignore") if old_req_path.exists() else ""

    updated_files: list[str] = []

    with tempfile.TemporaryDirectory(prefix="segok_update_") as tmpdir:
        tmp_path = Path(tmpdir)
        zip_path = tmp_path / "update.zip"

        try:
            with urllib.request.urlopen(req, timeout=60) as resp:
                zip_path.write_bytes(resp.read())
        except Exception as e:
            raise RuntimeError(f"업데이트 파일 다운로드 실패: {e}")

        extract_dir = tmp_path / "extracted"
        with zipfile.ZipFile(zip_path, "r") as zf:
            zf.extractall(extract_dir)

        roots = [p for p in extract_dir.iterdir() if p.is_dir()]
        if not roots:
            raise RuntimeError("업데이트 압축 파일 구조가 올바르지 않습니다.")
        src_root = roots[0]

        for src_file in src_root.rglob("*"):
            if not src_file.is_file():
                continue
            rel_posix = src_file.relative_to(src_root).as_posix()
            if not _is_updatable_relpath(rel_posix):
                continue

            dst_file = project_root / Path(rel_posix)
            dst_file.parent.mkdir(parents=True, exist_ok=True)
            shutil.copy2(src_file, dst_file)
            updated_files.append(rel_posix)

        # 설치본 루트의 run_app.bat 도 최신 installer/run_app.bat 기준으로 동기화
        installed_run_bat = project_root / "run_app.bat"
        src_run_bat = src_root / "installer" / "run_app.bat"
        if installed_run_bat.exists() and src_run_bat.exists():
            shutil.copy2(src_run_bat, installed_run_bat)
            updated_files.append("run_app.bat")

    # requirements.txt가 변경되었으면 자동 pip install
    pip_updated = False
    new_req_text = old_req_path.read_text(encoding="utf-8", errors="ignore") if old_req_path.exists() else ""
    if new_req_text.strip() != old_req_text.strip() and old_req_path.exists():
        proc = subprocess.run(
            [sys.executable, "-m", "pip", "install", "--disable-pip-version-check", "-r", str(old_req_path)],
            capture_output=True,
            text=True,
            timeout=180,
        )
        if proc.returncode != 0:
            err = (proc.stderr or proc.stdout or "").strip()
            raise RuntimeError(f"파일은 업데이트되었으나 패키지 설치에 실패했습니다: {err[:250]}")
        pip_updated = True

    return {
        "ok": True,
        "previous_version": status["current_version"],
        "new_version": status["latest_version"],
        "updated_count": len(updated_files),
        "pip_updated": pip_updated,
        "notes": status["notes"],
    }
