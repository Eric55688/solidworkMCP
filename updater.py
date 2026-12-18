"""
SOLIDWORKS MCP 更新程式
======================
只用 Python 標準函式庫，所以就算套件壞掉也能執行。

  python updater.py            檢查並更新到 GitHub 上的最新版
  python updater.py --check    只檢查有沒有新版本
  python updater.py --force    就算版本相同也重新下載
  python updater.py --deps     更新後一律重跑 pip install -r requirements.txt

更新方式：
  - 資料夾是用 git clone 下載的（有 .git）→ git pull --ff-only
  - 否則 → 從 GitHub 下載 main 分支的 zip，覆蓋程式檔
    （.venv、.git 和你改過的 .vscode/mcp.json 不會被動到）
"""

from __future__ import annotations

import argparse
import hashlib
import io
import re
import shutil
import subprocess
import sys
import tempfile
import urllib.request
import zipfile
from pathlib import Path

REPO = "Eric55688/solidworkMCP"
BRANCH = "main"
HERE = Path(__file__).resolve().parent
RAW_URL = f"https://raw.githubusercontent.com/{REPO}/{BRANCH}/"
ZIP_URL = f"https://github.com/{REPO}/archive/refs/heads/{BRANCH}.zip"
REPO_URL = f"https://github.com/{REPO}"

SKIP_DIRS = {".venv", ".git", "__pycache__"}  # 永遠不覆蓋、不刪除
KEEP_IF_EXISTS = {".vscode/mcp.json"}  # 使用者可能自己改過，已存在就保留
_VERSION_RE = re.compile(r'^VERSION\s*=\s*["\']([^"\']+)["\']', re.M)


def _parse(v: str) -> tuple[int, ...]:
    return tuple(int(x) for x in re.findall(r"\d+", v)) or (0,)


def _fetch(url: str, timeout: float = 15) -> bytes:
    req = urllib.request.Request(url, headers={"User-Agent": "solidworks-mcp-updater"})
    with urllib.request.urlopen(req, timeout=timeout) as r:  # noqa: S310  固定的 GitHub 網址
        return r.read()


def local_version() -> str:
    m = _VERSION_RE.search((HERE / "server.py").read_text(encoding="utf-8"))
    return m.group(1) if m else "0"


def remote_version(timeout: float = 15) -> str:
    text = _fetch(RAW_URL + "server.py", timeout).decode("utf-8", "replace")
    m = _VERSION_RE.search(text)
    return m.group(1) if m else "0"


def check(timeout: float = 15) -> tuple[str, str, bool]:
    """回傳 (本機版本, 最新版本, 是否有新版)。"""
    loc, rem = local_version(), remote_version(timeout)
    return loc, rem, _parse(rem) > _parse(loc)


def _hash(path: Path) -> str:
    return hashlib.sha256(path.read_bytes()).hexdigest() if path.exists() else ""


def _git_update() -> str:
    out = subprocess.run(
        ["git", "-C", str(HERE), "pull", "--ff-only"],
        capture_output=True, text=True, timeout=120,
    )
    if out.returncode != 0:
        raise RuntimeError(
            "git pull 失敗（可能你改過程式檔）。\n" + out.stdout + out.stderr
            + "\n可以先執行 git stash 再更新，或刪掉 .git 改用 zip 更新。"
        )
    return "git pull：" + (out.stdout.strip() or "完成")


def _zip_update() -> str:
    data = _fetch(ZIP_URL, timeout=60)
    changed = []
    with zipfile.ZipFile(io.BytesIO(data)) as zf, tempfile.TemporaryDirectory() as tmp:
        zf.extractall(tmp)
        roots = [p for p in Path(tmp).iterdir() if p.is_dir()]
        if len(roots) != 1:
            raise RuntimeError("下載的 zip 格式不對")
        root = roots[0]
        for src in root.rglob("*"):
            rel = src.relative_to(root)
            if src.is_dir() or rel.parts[0] in SKIP_DIRS:
                continue
            dst = HERE / rel
            if rel.as_posix() in KEEP_IF_EXISTS and dst.exists():
                continue
            if dst.exists() and dst.read_bytes() == src.read_bytes():
                continue
            dst.parent.mkdir(parents=True, exist_ok=True)
            shutil.copy2(src, dst)
            changed.append(rel.as_posix())
    return "已更新檔案：" + (", ".join(changed) if changed else "(沒有變動)")


def _python() -> str:
    venv = HERE / ".venv" / "Scripts" / "python.exe"
    return str(venv) if venv.exists() else sys.executable


def install_requirements() -> str:
    out = subprocess.run(
        [_python(), "-m", "pip", "install", "-r", str(HERE / "requirements.txt")],
        capture_output=True, text=True, timeout=600,
    )
    if out.returncode != 0:
        raise RuntimeError(
            "pip install 失敗（伺服器執行中時套件檔案可能被鎖住）。"
            "請關掉 VS Code 後雙擊 update.bat 再試一次。\n" + out.stdout[-1500:] + out.stderr[-1500:]
        )
    return "套件已更新"


def update(force: bool = False, deps: str = "auto") -> str:
    """deps: "auto" = requirements.txt 有變才裝；"always"；"never"。"""
    loc, rem, newer = check()
    if not newer and not force:
        return f"已經是最新版 {loc}，不用更新。"
    req = HERE / "requirements.txt"
    before = _hash(req)
    use_git = (HERE / ".git").exists() and shutil.which("git") is not None
    lines = [f"更新 {loc} → {rem}", _git_update() if use_git else _zip_update()]
    if deps == "always" or (deps == "auto" and _hash(req) != before):
        lines.append(install_requirements())
    lines.append(f"目前版本：{local_version()}。請重新啟動 MCP 伺服器（VS Code 重新載入視窗，或在 Claude Code 輸入 /mcp 重新連線）才會生效。")
    return "\n".join(lines)


def main() -> int:
    ap = argparse.ArgumentParser(description="更新 SOLIDWORKS MCP 伺服器")
    ap.add_argument("--check", action="store_true", help="只檢查版本")
    ap.add_argument("--force", action="store_true", help="版本相同也重新下載")
    ap.add_argument("--deps", action="store_true", help="一律重新安裝 requirements.txt")
    args = ap.parse_args()
    try:
        if args.check:
            loc, rem, newer = check()
            print(f"本機 {loc}，最新 {rem}：" + ("有新版本，執行 update.bat 更新" if newer else "已是最新"))
        else:
            print(update(force=args.force, deps="always" if args.deps else "auto"))
    except Exception as e:  # noqa: BLE001
        print(f"更新失敗：{e}\n也可以到 {REPO_URL} 手動下載。")
        return 1
    return 0


if __name__ == "__main__":
    sys.exit(main())
