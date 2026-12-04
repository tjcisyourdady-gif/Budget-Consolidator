# -*- coding: utf-8 -*-
"""
预算合并工具 - GitHub 国内直连自动更新模块（仅依赖 Python 标准库）
功能：
1. 自动检测 GitHub 仓库 latest.json（国内多通道加速 + 官方直连自动降级）；
2. 版本号语义对比、可信下载地址校验与 SHA-256 完整性校验；
3. 支持流式进度下载、自动生成 Windows 批处理替换脚本并热重启新版本 EXE，
   全程完整保留用户 profiles/ 单位配置与历史路径状态。
"""

from __future__ import annotations

import hashlib
import json
import os
import re
import shutil
import subprocess
import sys
import threading
import time
import urllib.parse
import urllib.request
import zipfile
from typing import Any, Callable, Dict, List, Optional, Tuple


APP_ID = "budget-consolidator"
APP_VERSION = "2.2.0"
DISPLAY_VERSION = "V2.2.0"
EXE_NAME = "预算合并工具V2.exe"

GITHUB_OWNER = "tjcisyourdady-gif"
GITHUB_REPO = "Budget-Consolidator"
GITHUB_BRANCH = "main"
MANIFEST_PATH = "latest.json"

CHINA_MIRRORS = (
    "https://ghfast.top/",
    "https://gh-proxy.com/",
)

USER_AGENT = f"BudgetConsolidator/{APP_VERSION} (Windows)"


def get_app_base_dir() -> str:
    if getattr(sys, "frozen", False):
        return os.path.dirname(os.path.abspath(sys.executable))
    return os.path.dirname(os.path.abspath(__file__))


def version_tuple(ver: str) -> Tuple[int, ...]:
    m = re.fullmatch(r"[vV]?(\d+(?:\.\d+){0,3})", str(ver or "").strip())
    if not m:
        return (0, 0, 0, 0)
    parts = tuple(int(x) for x in m.group(1).split("."))
    return parts + (0,) * (4 - len(parts))


def is_newer_version(remote_ver: str, local_ver: str = APP_VERSION) -> bool:
    return version_tuple(remote_ver) > version_tuple(local_ver)


def sha256_file(path: str) -> str:
    h = hashlib.sha256()
    with open(path, "rb") as f:
        while True:
            chunk = f.read(1024 * 1024)
            if not chunk:
                break
            h.update(chunk)
    return h.hexdigest().lower()


def is_trusted_release_url(url: str) -> bool:
    try:
        p = urllib.parse.urlsplit(url)
        if p.scheme != "https" or p.netloc.lower() != "github.com":
            return False
        expected_prefix = f"/{GITHUB_OWNER}/{GITHUB_REPO}/releases/download/".lower()
        return p.path.lower().startswith(expected_prefix)
    except Exception:
        return False


def _manifest_candidate_urls() -> List[Tuple[str, str]]:
    raw_url = f"https://raw.githubusercontent.com/{GITHUB_OWNER}/{GITHUB_REPO}/{GITHUB_BRANCH}/{MANIFEST_PATH}"
    jsdelivr_url = f"https://cdn.jsdelivr.net/gh/{GITHUB_OWNER}/{GITHUB_REPO}@{GITHUB_BRANCH}/{MANIFEST_PATH}"
    urls: List[Tuple[str, str]] = []
    for idx, mirror in enumerate(CHINA_MIRRORS, 1):
        urls.append((f"国内加速通道{idx}", f"{mirror}{raw_url}"))
    urls.append(("jsDelivr CDN", jsdelivr_url))
    urls.append(("GitHub 官方源", raw_url))
    return urls


def _asset_candidate_urls(official_url: str) -> List[Tuple[str, str]]:
    urls: List[Tuple[str, str]] = []
    for idx, mirror in enumerate(CHINA_MIRRORS, 1):
        urls.append((f"国内加速通道{idx}", f"{mirror}{official_url}"))
    urls.append(("GitHub 官方下载", official_url))
    return urls


def _http_get_bytes(url: str, timeout: float = 8.0) -> bytes:
    req = urllib.request.Request(url, headers={"User-Agent": USER_AGENT, "Cache-Control": "no-cache"})
    with urllib.request.urlopen(req, timeout=timeout) as resp:
        return resp.read()


def check_for_updates(timeout: float = 7.0) -> Dict[str, Any]:
    """
    检查 GitHub 仓库最新 latest.json。
    返回:
    {
      "ok": bool,
      "current_version": "2.2.0",
      "latest_version": "...",
      "has_update": bool,
      "notes": "...",
      "download_url": "...",
      "sha256": "...",
      "size_bytes": int,
      "released_at": "...",
      "channel": "...",
      "is_frozen": bool,
      "repo_url": "...",
      "error": "...",
    }
    """
    repo_url = f"https://github.com/{GITHUB_OWNER}/{GITHUB_REPO}"
    last_err = ""
    manifest: Optional[Dict[str, Any]] = None
    used_channel = ""

    for ch_name, url in _manifest_candidate_urls():
        try:
            raw = _http_get_bytes(url, timeout=timeout)
            data = json.loads(raw.decode("utf-8-sig"))
            if isinstance(data, dict) and data.get("app_id") == APP_ID and data.get("version"):
                manifest = data
                used_channel = ch_name
                break
        except Exception as e:
            last_err = f"{ch_name}: {e}"
            continue

    if manifest is None:
        return {
            "ok": False,
            "current_version": APP_VERSION,
            "latest_version": APP_VERSION,
            "has_update": False,
            "is_frozen": bool(getattr(sys, "frozen", False)),
            "repo_url": repo_url,
            "error": f"暂无法连接更新服务器（{last_err or '网络超时'}）",
        }

    remote_ver = str(manifest.get("version", "")).strip()
    dl_url = str(manifest.get("url", "")).strip()
    sha = str(manifest.get("sha256", "")).strip().lower()
    has_upd = is_newer_version(remote_ver, APP_VERSION) and is_trusted_release_url(dl_url)

    return {
        "ok": True,
        "current_version": APP_VERSION,
        "latest_version": remote_ver,
        "has_update": has_upd,
        "notes": str(manifest.get("notes", "")),
        "download_url": dl_url,
        "sha256": sha,
        "size_bytes": int(manifest.get("size_bytes") or 0),
        "released_at": str(manifest.get("released_at", "")),
        "channel": used_channel,
        "is_frozen": bool(getattr(sys, "frozen", False)),
        "repo_url": repo_url,
        "error": "",
    }


def _download_with_progress(
    url: str,
    dest_path: str,
    expected_size: int = 0,
    progress_cb: Optional[Callable[[int, int, str], None]] = None,
    channel_label: str = "",
    timeout: float = 25.0,
) -> None:
    req = urllib.request.Request(url, headers={"User-Agent": USER_AGENT})
    with urllib.request.urlopen(req, timeout=timeout) as resp:
        total = int(resp.headers.get("Content-Length") or expected_size or 0)
        done = 0
        with open(dest_path, "wb") as out_f:
            while True:
                buf = resp.read(128 * 1024)
                if not buf:
                    break
                out_f.write(buf)
                done += len(buf)
                if progress_cb:
                    if total > 0:
                        pct = min(95, max(5, int(done * 90 / total) + 5))
                        mb_done = done / (1024 * 1024)
                        mb_tot = total / (1024 * 1024)
                        progress_cb(pct, 100, f"正在通过{channel_label}下载更新包（{mb_done:.1f} / {mb_tot:.1f} MB）...")
                    else:
                        progress_cb(50, 100, f"正在通过{channel_label}下载更新包（已下载 {done // 1024} KB）...")


def _extract_safe_update_zip(zip_path: str, stage_dir: str) -> Tuple[Optional[str], Optional[str]]:
    """安全解压更新包，返回 (staged_exe_path, staged_readme_path)。禁止路径穿越，不碰用户 profiles/。"""
    os.makedirs(stage_dir, exist_ok=True)
    staged_exe: Optional[str] = None
    staged_readme: Optional[str] = None

    with zipfile.ZipFile(zip_path, "r") as zf:
        for info in zf.infolist():
            if info.is_dir():
                continue
            fname = os.path.basename(info.filename.replace("\\", "/"))
            if not fname:
                continue
            if fname.lower().endswith(".exe"):
                target = os.path.join(stage_dir, EXE_NAME)
                with zf.open(info, "r") as src, open(target, "wb") as dst:
                    shutil.copyfileobj(src, dst)
                staged_exe = target
            elif fname == "使用说明.txt":
                target = os.path.join(stage_dir, "使用说明.txt")
                with zf.open(info, "r") as src, open(target, "wb") as dst:
                    shutil.copyfileobj(src, dst)
                staged_readme = target

    return staged_exe, staged_readme


def _write_windows_apply_script(
    bat_path: str,
    current_pid: int,
    target_exe: str,
    staged_exe: str,
    staged_readme: Optional[str],
    base_dir: str,
    tmp_dir: str,
) -> None:
    readme_line = ""
    if staged_readme and os.path.isfile(staged_readme):
        target_readme = os.path.join(base_dir, "使用说明.txt")
        readme_line = f'copy /Y "{staged_readme}" "{target_readme}" >nul 2>&1\r\n'

    script = (
        "@echo off\r\n"
        "chcp 65001 >nul\r\n"
        "setlocal\r\n"
        f"set PID={current_pid}\r\n"
        "set RETRY=0\r\n"
        ":WAIT_EXIT\r\n"
        'tasklist /FI "PID eq %PID%" 2>nul | find /I "%PID%" >nul\r\n'
        "if errorlevel 1 goto DO_REPLACE\r\n"
        "set /a RETRY+=1\r\n"
        "if %RETRY% GEQ 40 goto DO_REPLACE\r\n"
        "ping 127.0.0.1 -n 2 >nul\r\n"
        "goto WAIT_EXIT\r\n"
        ":DO_REPLACE\r\n"
        "ping 127.0.0.1 -n 2 >nul\r\n"
        f'if exist "{target_exe}.bak" del /F /Q "{target_exe}.bak" >nul 2>&1\r\n'
        "set MOVED=0\r\n"
        "for /L %%i in (1,1,12) do (\r\n"
        f'  move /Y "{target_exe}" "{target_exe}.bak" >nul 2>&1\r\n'
        '  if not errorlevel 1 (\r\n'
        '    set MOVED=1\r\n'
        '    goto COPY_NEW\r\n'
        '  )\r\n'
        '  ping 127.0.0.1 -n 2 >nul\r\n'
        ")\r\n"
        ":COPY_NEW\r\n"
        f'copy /Y "{staged_exe}" "{target_exe}" >nul 2>&1\r\n'
        "if errorlevel 1 (\r\n"
        f'  if exist "{target_exe}.bak" move /Y "{target_exe}.bak" "{target_exe}" >nul 2>&1\r\n'
        "  goto FINISH\r\n"
        ")\r\n"
        f"{readme_line}"
        f'if exist "{target_exe}.bak" del /F /Q "{target_exe}.bak" >nul 2>&1\r\n'
        f'start "" "{target_exe}"\r\n'
        ":FINISH\r\n"
        f'rmdir /S /Q "{tmp_dir}" >nul 2>&1\r\n'
        "endlocal\r\n"
    )
    with open(bat_path, "w", encoding="utf-8") as f:
        f.write(script)


def download_and_install_update(
    progress_cb: Optional[Callable[[int, int, str], None]] = None,
    on_before_restart: Optional[Callable[[], None]] = None,
) -> Dict[str, Any]:
    """
    一键下载最新更新包 -> SHA-256 校验 -> 解压 -> 启动后台替换重启脚本。
    """
    if progress_cb:
        progress_cb(2, 100, "正在获取最新版本信息...")

    info = check_for_updates(timeout=8.0)
    if not info.get("ok"):
        raise RuntimeError(info.get("error") or "检查更新失败")
    if not info.get("has_update"):
        return {"ok": True, "restarting": False, "message": f"当前已是最新版本 V{APP_VERSION}"}

    official_url = info["download_url"]
    expected_sha = info["sha256"]
    expected_size = info.get("size_bytes", 0)
    if not is_trusted_release_url(official_url):
        raise RuntimeError("更新包下载地址不在受信任的 GitHub 仓库范围内，已取消更新")

    base_dir = get_app_base_dir()
    tmp_dir = os.path.join(base_dir, "_update_tmp")
    shutil.rmtree(tmp_dir, ignore_errors=True)
    os.makedirs(tmp_dir, exist_ok=True)
    zip_path = os.path.join(tmp_dir, "update_pkg.zip")

    downloaded = False
    last_err = ""
    for ch_name, dl_url in _asset_candidate_urls(official_url):
        try:
            if progress_cb:
                progress_cb(5, 100, f"正在连接{ch_name}下载 V{info['latest_version']}...")
            _download_with_progress(
                dl_url, zip_path, expected_size=expected_size,
                progress_cb=progress_cb, channel_label=ch_name,
            )
            if expected_sha:
                if progress_cb:
                    progress_cb(96, 100, "正在校验更新包 SHA-256 完整性...")
                actual_sha = sha256_file(zip_path)
                if actual_sha != expected_sha:
                    raise RuntimeError(f"SHA-256 校验不一致（期望 {expected_sha[:12]}，实际 {actual_sha[:12]}）")
            downloaded = True
            break
        except Exception as e:
            last_err = f"{ch_name}: {e}"
            if os.path.isfile(zip_path):
                try:
                    os.remove(zip_path)
                except OSError:
                    pass

    if not downloaded:
        shutil.rmtree(tmp_dir, ignore_errors=True)
        raise RuntimeError(f"所有下载通道均失败（{last_err}）")

    if progress_cb:
        progress_cb(98, 100, "校验通过，正在解压准备替换程序...")

    stage_dir = os.path.join(tmp_dir, "stage")
    staged_exe, staged_readme = _extract_safe_update_zip(zip_path, stage_dir)
    if not staged_exe or not os.path.isfile(staged_exe):
        shutil.rmtree(tmp_dir, ignore_errors=True)
        raise RuntimeError("更新包中未找到可执行程序，已取消安装")

    if not getattr(sys, "frozen", False):
        shutil.rmtree(tmp_dir, ignore_errors=True)
        return {
            "ok": True,
            "restarting": False,
            "message": f"更新包 V{info['latest_version']} 下载并校验通过！（当前为源码运行模式，请在打包后的 EXE 中自动替换重启）",
        }

    if os.name != "nt":
        raise RuntimeError("自动替换安装目前仅支持 Windows 系统")

    target_exe = os.path.abspath(sys.executable)
    bat_path = os.path.join(tmp_dir, "apply_update.bat")
    _write_windows_apply_script(
        bat_path=bat_path,
        current_pid=os.getpid(),
        target_exe=target_exe,
        staged_exe=staged_exe,
        staged_readme=staged_readme,
        base_dir=base_dir,
        tmp_dir=tmp_dir,
    )

    # 清除 PyInstaller 临时环境变量，防止重启的新 EXE 继承旧 _MEI 路径
    clean_env = dict(os.environ)
    for k in list(clean_env.keys()):
        if k == "_MEIPASS2" or k.startswith("_PYI_"):
            clean_env.pop(k, None)
    clean_env["PYINSTALLER_RESET_ENVIRONMENT"] = "1"

    subprocess.Popen(
        ["cmd.exe", "/c", bat_path],
        cwd=base_dir,
        env=clean_env,
        creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0) | getattr(subprocess, "DETACHED_PROCESS", 0),
        close_fds=True,
    )

    if progress_cb:
        progress_cb(100, 100, f"V{info['latest_version']} 安装已启动，程序即将自动重启...")

    def _delayed_exit():
        time.sleep(0.8)
        if on_before_restart:
            try:
                on_before_restart()
            except Exception:
                pass
        os._exit(0)

    threading.Thread(target=_delayed_exit, daemon=True).start()
    return {
        "ok": True,
        "restarting": True,
        "latest_version": info["latest_version"],
        "message": f"已下载并校验 V{info['latest_version']}，程序正在自动替换并重启，请稍候 3 秒刷新页面！",
    }
