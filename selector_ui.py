# -*- coding: utf-8 -*-
"""
预算合并工具 - 专业桌面软件风格交互界面
特性：
1. 无 emoji、专业商务字体与桌面软件表格排版。
2. 基础信息表头独立强制识别与表格展示，彻底避免表头维度漏识别。
3. 所有选择项（工作表、表头字段、维度筛选、行列指标、汇总/详细 Sheet）统一采用数据表格打勾形式。
4. 汇总与详细分为独立 Sheet 清单，每张 Sheet 可单独勾选导出，且配备独立「转置」按钮，点击后直接在预览表格实时转置并继续打勾选择。
5. 全部交互采用纯索引/标准事件绑定，杜绝字符串引号导致的按钮失效问题。
"""

from __future__ import annotations

import datetime
import json
import os
import shutil
import subprocess
import sys
import threading
import urllib.parse
import webbrowser
from dataclasses import asdict
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from typing import Any, Dict

from consolidator import (
    build_detail_preview_data,
    execute_consolidation,
    export_error_report,
    safe_filename,
    validate_folder_against_profile,
)
from header_detector import (
    analyze_workbook,
    redetect_table_manual,
    schema_to_dict,
)
from manguo_engine import (
    analyze_manguo_workbook,
    build_manguo_detail_preview,
    execute_manguo_consolidation,
    validate_manguo_folder,
)
from updater import (
    APP_VERSION,
    DISPLAY_VERSION,
    check_for_updates,
    download_and_install_update,
)

if getattr(sys, "frozen", False):
    BASE_DIR = os.path.dirname(os.path.abspath(sys.executable))
else:
    BASE_DIR = os.path.dirname(os.path.abspath(__file__))
PROFILES_DIR = os.path.join(BASE_DIR, "profiles")
TEMPLATES_DIR = os.path.join(PROFILES_DIR, "templates")
LAST_STATE_FILE = os.path.join(PROFILES_DIR, "_last_state.json")
os.makedirs(TEMPLATES_DIR, exist_ok=True)

_PROGRESS_LOCK = threading.Lock()
_PROGRESS_STATE: Dict[str, Any] = {"active": False, "current": 0, "total": 1, "message": ""}


def _set_progress(active: bool, current: int, total: int, message: str) -> None:
    with _PROGRESS_LOCK:
        _PROGRESS_STATE["active"] = active
        _PROGRESS_STATE["current"] = current
        _PROGRESS_STATE["total"] = max(1, total)
        _PROGRESS_STATE["message"] = message


def _get_progress() -> Dict[str, Any]:
    with _PROGRESS_LOCK:
        return dict(_PROGRESS_STATE)


def load_last_state() -> Dict[str, str]:
    if not os.path.isfile(LAST_STATE_FILE):
        return {}
    try:
        with open(LAST_STATE_FILE, "r", encoding="utf-8") as f:
            raw = json.load(f)
        out: Dict[str, str] = {}
        if raw.get("data_folder") and os.path.isdir(raw["data_folder"]):
            out["data_folder"] = raw["data_folder"]
        if raw.get("baseline_file") and os.path.isfile(raw["baseline_file"]):
            out["baseline_file"] = raw["baseline_file"]
        if raw.get("output_dir") and os.path.isdir(os.path.dirname(raw["output_dir"]) or raw["output_dir"]):
            out["output_dir"] = raw["output_dir"]
        if raw.get("template_mode") in ("incubation", "manguo"):
            out["template_mode"] = raw["template_mode"]
        return out
    except Exception:
        return {}


def save_last_state(**kwargs: str) -> None:
    try:
        cur = load_last_state()
        for k, v in kwargs.items():
            if v:
                cur[k] = v
        with open(LAST_STATE_FILE, "w", encoding="utf-8") as f:
            json.dump(cur, f, ensure_ascii=False, indent=2)
    except Exception:
        pass


def find_first_excel_in_folder(folder_path: str) -> str:
    if not folder_path or not os.path.isdir(folder_path):
        return ""
    skip_prefixes = ("【汇总】", "【汇总+详细】", "【汇总+明细】", "【详细】", "【明细】", "【总明细】", "【异常清单】")
    for root, dirs, files in os.walk(folder_path):
        dirs[:] = [d for d in sorted(dirs) if d not in ("汇总输出", "output", "__pycache__")]
        for fn in sorted(files):
            if not fn.lower().endswith(".xlsx") or fn.startswith("~$") or fn.startswith(skip_prefixes):
                continue
            return os.path.join(root, fn)
    return ""


def pick_file_dialog() -> str:
    try:
        import tkinter as tk
        from tkinter import filedialog
        root = tk.Tk()
        root.withdraw()
        root.attributes("-topmost", True)
        path = filedialog.askopenfilename(
            title="选择基准底稿 Excel 文件",
            filetypes=[("Excel 文件", "*.xlsx"), ("所有文件", "*.*")],
        )
        root.destroy()
        return path or ""
    except Exception:
        return ""


def pick_folder_dialog(title: str = "选择文件夹") -> str:
    try:
        import tkinter as tk
        from tkinter import filedialog
        root = tk.Tk()
        root.withdraw()
        root.attributes("-topmost", True)
        path = filedialog.askdirectory(title=title)
        root.destroy()
        return path or ""
    except Exception:
        return ""


def open_in_explorer(path: str) -> None:
    if os.path.exists(path):
        if sys.platform.startswith("win"):
            os.startfile(path)
        else:
            subprocess.Popen(["open" if sys.platform == "darwin" else "xdg-open", path])


HTML_PAGE = r"""<!DOCTYPE html>
<html lang="zh-CN">
<head>
<meta charset="UTF-8" />
<meta name="viewport" content="width=device-width, initial-scale=1.0" />
<title>预算合并工具</title>
<link rel="icon" type="image/svg+xml" href="data:image/svg+xml,%3Csvg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 64 64'%3E%3Crect width='64' height='64' rx='10' fill='%231E3A8A'/%3E%3Crect x='10' y='12' width='44' height='40' rx='4' fill='%23FFFFFF'/%3E%3Crect x='10' y='12' width='44' height='11' rx='4' fill='%232563EB'/%3E%3Cpath d='M25 23v29M40 23v29M10 33h44M10 43h44' stroke='%23CBD5E1' stroke-width='2'/%3E%3Crect x='26' y='34' width='13' height='8' fill='%23DBEAFE'/%3E%3Crect x='41' y='44' width='12' height='7' fill='%2316A34A'/%3E%3C/svg%3E" />
<style>
  :root {
    --bg: #eef1f5;
    --surface: #ffffff;
    --surface-sub: #f6f8fa;
    --border: #cfd7e3;
    --border-light: #e2e8f0;
    --header-bg: #1e293b;
    --primary: #1d4ed8;
    --primary-hover: #1e40af;
    --primary-soft: #e8f0fe;
    --success: #15803d;
    --success-soft: #ecfdf5;
    --danger: #b91c1c;
    --danger-soft: #fef2f2;
    --warn-soft: #fef9c3;
    --text: #111827;
    --muted: #4b5563;
    --mono: "Consolas", "Courier New", monospace;
    --font: "Microsoft YaHei UI", "Microsoft YaHei", "Segoe UI", sans-serif;
  }
  * { box-sizing: border-box; }
  body {
    margin: 0;
    font-family: var(--font);
    background: var(--bg);
    color: var(--text);
    font-size: 13px;
    line-height: 1.45;
  }

  /* 顶部软件工具栏 */
  .appbar {
    height: 46px;
    background: var(--header-bg);
    color: #f8fafc;
    padding: 0 18px;
    display: flex;
    align-items: center;
    justify-content: space-between;
    position: sticky;
    top: 0;
    z-index: 60;
    border-bottom: 1px solid #0f172a;
  }
  .app-title {
    font-size: 14.5px;
    font-weight: 600;
    letter-spacing: 0.4px;
    display: flex;
    align-items: center;
    gap: 10px;
  }
  .app-title .ver {
    font-size: 11px;
    font-weight: 400;
    color: #94a3b8;
    border: 1px solid #475569;
    padding: 1px 6px;
    border-radius: 2px;
  }
  .nav-tabs { display: flex; height: 100%; }
  .nav-tab {
    background: transparent;
    border: none;
    border-bottom: 2px solid transparent;
    color: #cbd5e1;
    padding: 0 18px;
    height: 100%;
    cursor: pointer;
    font-family: var(--font);
    font-size: 13px;
    font-weight: 500;
    transition: background 0.12s, color 0.12s;
  }
  .nav-tab:hover { background: rgba(255,255,255,0.06); color: #fff; }
  .nav-tab.active {
    color: #ffffff;
    border-bottom-color: #60a5fa;
    background: rgba(255,255,255,0.09);
    font-weight: 600;
  }
  .nav-tab.done::after {
    content: " [已就绪]";
    font-size: 11px;
    color: #86efac;
  }

  /* 整体左右布局（左侧单位配置边栏 + 右侧主工作区） */
  .app-shell {
    display: flex;
    align-items: flex-start;
    gap: 14px;
    padding: 14px 16px 36px;
    max-width: 1680px;
    margin: 0 auto;
  }
  .left-rail {
    width: 210px;
    flex-shrink: 0;
    position: sticky;
    top: 60px;
  }
  .main-pane {
    flex: 1;
    min-width: 0;
  }
  .profile-item {
    padding: 7px 10px;
    border-bottom: 1px solid #e2e8f0;
    cursor: pointer;
    font-size: 12.5px;
    display: flex;
    align-items: center;
    justify-content: space-between;
    gap: 6px;
  }
  .profile-item:last-child { border-bottom: none; }
  .profile-item:hover { background: #f1f5f9; }
  .profile-item.active { background: var(--primary-soft); color: var(--primary); font-weight: 600; }
  .page { display: none; }
  .page.active { display: block; }
  @media (max-width: 980px) {
    .app-shell { flex-direction: column; }
    .left-rail { width: 100%; position: static; }
  }

  /* 面板卡片：桌面软件平直风格 */
  .box {
    background: var(--surface);
    border: 1px solid var(--border);
    border-radius: 3px;
    margin-bottom: 12px;
  }
  .box-head {
    background: var(--surface-sub);
    border-bottom: 1px solid var(--border);
    padding: 8px 14px;
    display: flex;
    align-items: center;
    justify-content: space-between;
    gap: 10px;
    flex-wrap: wrap;
  }
  .box-title { font-size: 13.5px; font-weight: 600; color: var(--text); }
  .box-body { padding: 12px 14px; }
  .hint { font-size: 12px; color: var(--muted); }

  /* 表单与按钮 */
  .bar { display: flex; align-items: center; gap: 8px; flex-wrap: wrap; }
  .form-row { display: flex; align-items: center; gap: 8px; margin-bottom: 9px; }
  .form-row:last-child { margin-bottom: 0; }
  .form-row .lbl { width: 92px; font-weight: 600; color: #334155; flex-shrink: 0; }

  input[type=text], input[type=number], select {
    height: 30px;
    padding: 4px 9px;
    border: 1px solid #b6c2d2;
    border-radius: 3px;
    font-family: var(--font);
    font-size: 12.5px;
    color: var(--text);
    background: #fff;
    outline: none;
  }
  input[type=text]:focus, select:focus { border-color: var(--primary); }

  .btn {
    height: 30px;
    padding: 0 13px;
    border: 1px solid #b6c2d2;
    border-radius: 3px;
    background: #f8fafc;
    color: var(--text);
    font-family: var(--font);
    font-size: 12.5px;
    font-weight: 500;
    cursor: pointer;
    display: inline-flex;
    align-items: center;
    justify-content: center;
    gap: 4px;
    white-space: nowrap;
  }
  .btn:hover { background: #eef2f6; border-color: #94a3b8; }
  .btn:disabled { opacity: 0.45; cursor: not-allowed; }
  .btn-primary { background: var(--primary); color: #fff; border-color: var(--primary); }
  .btn-primary:hover { background: var(--primary-hover); border-color: var(--primary-hover); }
  .btn-success { background: var(--success); color: #fff; border-color: var(--success); }
  .btn-success:hover { background: #166534; }
  .btn-danger { background: var(--danger); color: #fff; border-color: var(--danger); }
  .btn-danger:hover { background: #991b1b; }
  .btn-active { background: #1e3a8a; color: #fff; border-color: #1e3a8a; }
  .btn-xs { height: 24px; padding: 0 8px; font-size: 12px; }

  /* 指标摘要条 */
  .kpi-strip {
    display: grid;
    grid-template-columns: repeat(3, 1fr);
    border: 1px solid var(--border);
    background: #fff;
    border-radius: 3px;
    margin-bottom: 12px;
  }
  .kpi-cell {
    padding: 10px 16px;
    border-right: 1px solid var(--border);
    display: flex;
    align-items: baseline;
    justify-content: space-between;
  }
  .kpi-cell:last-child { border-right: none; }
  .kpi-val { font-family: var(--mono); font-size: 20px; font-weight: 700; font-variant-numeric: tabular-nums; }
  .kpi-ok .kpi-val { color: var(--success); }
  .kpi-err .kpi-val { color: var(--danger); }

  /* 标准数据表格 */
  .tbl-wrap {
    overflow: auto;
    border: 1px solid var(--border);
    background: #fff;
  }
  table.grid {
    width: 100%;
    border-collapse: collapse;
    font-size: 12.5px;
    font-variant-numeric: tabular-nums;
  }
  table.grid th, table.grid td {
    border: 1px solid #d8e0ea;
    padding: 5px 8px;
    text-align: left;
    vertical-align: middle;
  }
  table.grid th {
    background: #f1f5f9;
    color: #1e293b;
    font-weight: 600;
    position: sticky;
    top: 0;
    z-index: 3;
    white-space: nowrap;
  }
  table.grid tbody tr:hover td { background: #f8fafc; }
  table.grid tbody tr.row-active td { background: var(--primary-soft) !important; }
  table.grid td.mono, table.grid th.mono { font-family: var(--mono); font-size: 12px; }
  table.grid td.num { text-align: right; font-family: var(--mono); }
  table.grid td.center, table.grid th.center { text-align: center; }

  /* 二维矩阵打勾表格（仿 Excel 冻结行列 + 交叉高亮） */
  .matrix-wrap {
    overflow: auto;
    max-height: 400px;
    border: 1px solid var(--border);
    background: #fff;
  }
  table.matrix {
    border-collapse: separate;
    border-spacing: 0;
    font-size: 12px;
    white-space: nowrap;
    font-variant-numeric: tabular-nums;
  }
  table.matrix th, table.matrix td {
    border-right: 1px solid #d8e0ea;
    border-bottom: 1px solid #d8e0ea;
    padding: 4px 8px;
  }
  table.matrix thead th {
    position: sticky;
    top: 0;
    z-index: 5;
    background: #e9eff7;
    color: #1e293b;
    font-weight: 600;
    text-align: center;
  }
  table.matrix thead tr.hdr-lvl th {
    height: 27px;
    background: #e9eff7;
    color: #1e293b;
    font-weight: 600;
    padding: 3px 8px;
  }
  table.matrix thead tr.hdr-col-let th {
    height: 26px;
    background: #f3f6fb;
    color: #475569;
    font-weight: 600;
    font-family: var(--mono);
    font-size: 11.5px;
    padding: 2px 6px;
  }
  .excel-tab.tab-detail.active {
    color: #1d4ed8;
    box-shadow: inset 0 -2.5px 0 #1d4ed8;
  }
  .excel-tab .kind-dot {
    font-size: 10.5px;
    padding: 0 4px;
    border-radius: 2px;
    font-weight: 600;
  }
  .excel-tab .kind-sum { background: #dcfce7; color: #166534; }
  .excel-tab .kind-det { background: #dbeafe; color: #1e40af; }
  table.matrix .sticky-col-0 { position: sticky; left: 0; width: 38px; min-width: 38px; max-width: 38px; z-index: 3; background: #f8fafc; }
  table.matrix .sticky-col-1 { position: sticky; left: 38px; width: 86px; min-width: 86px; max-width: 86px; z-index: 3; background: #f8fafc; }
  table.matrix .sticky-col-2 { position: sticky; left: 124px; width: 220px; min-width: 220px; max-width: 220px; z-index: 3; background: #f8fafc; overflow: hidden; text-overflow: ellipsis; box-shadow: 2px 0 4px rgba(15,23,42,0.06); }
  table.matrix thead th.sticky-col-0,
  table.matrix thead th.sticky-col-1,
  table.matrix thead th.sticky-col-2 { z-index: 8; background: #dfe7f2; }

  /* 仿 Excel 工作簿底部 Sheet 页签栏（固定视口高度，切页不跳动） */
  .excel-book {
    background: var(--surface);
    border: 1px solid var(--border);
    border-radius: 3px;
    margin-bottom: 12px;
    overflow: hidden;
    display: flex;
    flex-direction: column;
    height: 560px;
  }
  .excel-toolbar {
    background: var(--surface-sub);
    border-bottom: 1px solid var(--border);
    padding: 7px 12px;
    display: flex;
    align-items: center;
    justify-content: space-between;
    gap: 10px;
    flex-wrap: wrap;
    flex-shrink: 0;
  }
  #pvContentArea {
    flex: 1;
    min-height: 0;
    overflow: auto;
    display: flex;
    flex-direction: column;
  }
  #pvContentArea > .matrix-wrap {
    flex: 1;
    min-height: 0;
    max-height: none;
  }
  .excel-tabbar {
    flex-shrink: 0;
  }
  .seg-group {
    display: inline-flex;
    border: 1px solid #b6c2d2;
    border-radius: 3px;
    overflow: hidden;
    background: #fff;
  }
  .seg-btn {
    border: none;
    border-right: 1px solid #b6c2d2;
    background: #f8fafc;
    color: #334155;
    padding: 4px 12px;
    height: 28px;
    font-family: var(--font);
    font-size: 12.5px;
    font-weight: 500;
    cursor: pointer;
  }
  .seg-btn:last-child { border-right: none; }
  .seg-btn:hover { background: #eef2f6; }
  .seg-btn.active { background: #107c41; color: #fff; font-weight: 600; }

  .excel-tabbar {
    background: #e6e8ec;
    border-top: 1px solid #c8cdd5;
    display: flex;
    align-items: stretch;
    height: 34px;
    user-select: none;
  }
  .excel-nav-btns {
    display: flex;
    align-items: center;
    border-right: 1px solid #c8cdd5;
    padding: 0 4px;
    gap: 2px;
    flex-shrink: 0;
  }
  .excel-nav-btn {
    width: 22px;
    height: 24px;
    border: none;
    background: transparent;
    color: #475569;
    cursor: pointer;
    font-size: 13px;
    border-radius: 2px;
    display: inline-flex;
    align-items: center;
    justify-content: center;
  }
  .excel-nav-btn:hover { background: #d5d9e0; color: #0f172a; }
  .excel-tabs-scroll {
    display: flex;
    align-items: stretch;
    overflow-x: auto;
    scrollbar-width: none;
    flex: 1;
  }
  .excel-tabs-scroll::-webkit-scrollbar { display: none; }
  .excel-tab {
    display: inline-flex;
    align-items: center;
    gap: 6px;
    padding: 0 14px;
    font-size: 12.5px;
    color: #334155;
    background: transparent;
    border-right: 1px solid #cfd4dc;
    cursor: pointer;
    white-space: nowrap;
    position: relative;
    transition: background 0.1s;
  }
  .excel-tab:hover { background: #dce0e6; }
  .excel-tab.active {
    background: #ffffff;
    color: #107c41;
    font-weight: 600;
    margin-top: -1px;
    border-top: 1px solid #ffffff;
    box-shadow: inset 0 -2.5px 0 #107c41;
  }
  .excel-tab.off { color: #94a3b8; }
  .excel-tab.off .tab-name { text-decoration: line-through; }
  .excel-tab .tr-mark {
    font-size: 10.5px;
    padding: 0 4px;
    background: #fef3c7;
    color: #92400e;
    border: 1px solid #fde68a;
    border-radius: 2px;
    font-weight: 600;
  }
  .kind-dot.kind-dg { background: #fef3c7; color: #92400e; border: 1px solid #f59e0b; }
  .dg-banner {
    background: #fef3c7;
    color: #92400e;
    border: 1px solid #f59e0b;
    border-radius: 3px;
    padding: 7px 11px;
    margin-bottom: 8px;
    font-size: 12.5px;
    font-weight: 600;
  }
  .excel-tabbar-right {
    display: flex;
    align-items: center;
    gap: 6px;
    padding: 0 10px;
    border-left: 1px solid #c8cdd5;
    background: #edeff2;
    flex-shrink: 0;
  }

  table.matrix td.cell-on { background: #eff6ff; color: #1e40af; text-align: center; }
  table.matrix td.cell-off { background: #fafafa; color: #cbd5e1; text-align: center; }
  table.matrix td.cell-rate { background: #fefce8; color: #854d0e; text-align: center; font-size: 11px; }
  table.matrix td.cell-spark { background: #ecfdf5; color: #166534; text-align: center; font-size: 11px; }
  table.matrix td.cell-total { background: #fef3c7; color: #92400e; font-weight: 600; text-align: right; font-family: var(--mono); }
  table.matrix tr.row-total td { background: #fef3c7; color: #92400e; font-weight: 600; }
  table.matrix th.col-off { background: #f3f4f6 !important; color: #9ca3af !important; }
  table.matrix tr.row-off td.sticky-col-1,
  table.matrix tr.row-off td.sticky-col-2 { color: #9ca3af; }

  /* 布局栅格 */
  .two-col { display: grid; grid-template-columns: 1fr 1fr; gap: 12px; }
  .split-35 { display: grid; grid-template-columns: 1.5fr 1fr; gap: 12px; }
  @media (max-width: 980px) { .two-col, .split-35, .kpi-strip { grid-template-columns: 1fr; } }

  /* 状态标签 */
  .badge {
    display: inline-block;
    padding: 1px 6px;
    border-radius: 2px;
    font-size: 11px;
    font-weight: 600;
    border: 1px solid transparent;
  }
  .b-blue { background: #eff6ff; color: #1d4ed8; border-color: #bfdbfe; }
  .b-green { background: #ecfdf5; color: #15803d; border-color: #bbf7d0; }
  .b-red { background: #fef2f2; color: #b91c1c; border-color: #fecaca; }
  .b-amber { background: #fffbeb; color: #92400e; border-color: #fde68a; }
  .b-gray { background: #f3f4f6; color: #4b5563; border-color: #d1d5db; }

  .err-box { border: 1px solid #ef4444; }
  .err-box .box-head { background: #fef2f2; border-bottom-color: #fecaca; }
  .warn-box { border: 1px solid #f59e0b; }
  .warn-box .box-head { background: #fffbeb; border-bottom-color: #fde68a; }
  .ok-box { border: 1px solid #22c55e; }
  .ok-box .box-head { background: #ecfdf5; border-bottom-color: #bbf7d0; }
  table.grid tbody tr.row-dup td { background: #fffbeb; }
  table.grid tbody tr.row-excluded td { color: #9ca3af; background: #f9fafb; text-decoration: line-through; }

  /* 实时进度条 */
  .progress-banner {
    display: none;
    background: #ffffff;
    border: 1px solid #93c5fd;
    border-radius: 3px;
    padding: 10px 14px;
    margin-bottom: 12px;
  }
  .progress-head {
    display: flex;
    justify-content: space-between;
    align-items: center;
    margin-bottom: 6px;
    font-size: 12.5px;
    color: #1e3a8a;
    font-weight: 600;
  }
  .progress-track {
    width: 100%;
    height: 8px;
    background: #e2e8f0;
    border-radius: 4px;
    overflow: hidden;
  }
  .progress-fill {
    height: 100%;
    width: 0%;
    background: #2563eb;
    transition: width 0.2s ease;
  }
  .profile-act-btn {
    border: none;
    background: transparent;
    color: var(--muted);
    font-size: 11px;
    padding: 1px 4px;
    cursor: pointer;
    border-radius: 2px;
  }
  .profile-act-btn:hover { background: #e2e8f0; color: var(--text); }
  .profile-act-btn.del:hover { background: #fee2e2; color: var(--danger); }

  .toast {
    position: fixed;
    bottom: 16px;
    right: 18px;
    background: #1e293b;
    color: #fff;
    padding: 9px 16px;
    border-radius: 3px;
    font-size: 12.5px;
    display: none;
    z-index: 999;
    border: 1px solid #334155;
  }
  .empty { text-align: center; padding: 36px 20px; color: var(--muted); }
  details summary { cursor: pointer; color: var(--primary); font-size: 12px; font-weight: 600; }
  input[type=checkbox] { cursor: pointer; vertical-align: middle; }
</style>
</head>
<body>

<div class="appbar">
  <div class="app-title">
    <span>预算合并工具</span>
  </div>
  <div class="nav-tabs">
    <button class="nav-tab active" id="nav1" onclick="goStep(1)">1. 导入核对</button>
    <button class="nav-tab" id="nav2" onclick="goStep(2)">2. 汇总范围</button>
    <button class="nav-tab" id="nav3" onclick="goStep(3)">3. 选项与输出</button>
  </div>
  <div style="display:flex; align-items:center; gap:8px;">
    <span class="mono" id="appVerBadge" style="font-size:12px; color:#cbd5e1;">V2.2.0</span>
    <button class="btn btn-xs" style="background:rgba(255,255,255,0.12); color:#fff; border-color:rgba(255,255,255,0.28);" onclick="checkUpdates(false)">检查更新</button>
  </div>
</div>

<div class="app-shell">
  <!-- 左侧单位配置边栏 -->
  <aside class="left-rail">
    <div class="box">
      <div class="box-head">
        <span class="box-title">单位配置</span>
      </div>
      <div class="box-body" style="display:flex; flex-direction:column; gap:8px;">
        <select id="savedProfileSelect" onchange="loadSavedProfile(this.value)" style="width:100%;">
          <option value="">常用单位配置...</option>
        </select>
        <button class="btn btn-primary" style="width:100%;" onclick="saveUnitProfile()">保存配置</button>
        <div style="border-top:1px solid var(--border-light); padding-top:8px;">
          <div class="hint" style="margin-bottom:4px;">已保存配置</div>
          <div id="profileListBox" style="border:1px solid var(--border-light); border-radius:2px; max-height:320px; overflow:auto;">
            <div class="hint" style="padding:10px; text-align:center;">暂无配置</div>
          </div>
        </div>
      </div>
    </div>

    <div class="box">
      <div class="box-head">
        <span class="box-title">版本与更新</span>
        <span class="mono hint" id="sideVerLabel">V2.2.0</span>
      </div>
      <div class="box-body" style="display:flex; flex-direction:column; gap:6px;">
        <div class="hint" id="sideUpdateStatus">启动自动检测 GitHub 新版本</div>
        <button class="btn btn-xs" style="width:100%;" onclick="checkUpdates(false)">检查新版本</button>
      </div>
    </div>
  </aside>

  <main class="main-pane">
    <div id="updateBanner" class="box ok-box" style="display:none; margin-bottom:10px;">
      <div class="box-head">
        <span class="box-title" style="color:#166534;" id="updateBannerTitle">发现新版本</span>
        <div class="bar">
          <button class="btn btn-success btn-xs" id="btnInstallUpdate" onclick="installUpdateNow()">立即下载并更新</button>
          <button class="btn btn-xs" onclick="document.getElementById('updateBanner').style.display='none'">本次忽略</button>
        </div>
      </div>
      <div class="box-body" style="padding:8px 12px;" id="updateBannerBody"></div>
    </div>

    <div id="progressBanner" class="progress-banner">
      <div class="progress-head">
        <span id="progressText">正在处理...</span>
        <span id="progressPct" class="mono">0%</span>
      </div>
      <div class="progress-track"><div id="progressFill" class="progress-fill"></div></div>
    </div>

  <!-- ==================== 第 1 步：导入与核对 ==================== -->
  <section class="page active" id="step1">
    <div class="box">
      <div class="box-head">
        <span class="box-title">底稿导入</span>
      </div>
      <div class="box-body">
        <div class="form-row" style="padding-bottom:8px; margin-bottom:10px; border-bottom:1px solid var(--border-light);">
          <span class="lbl">模板类型</span>
          <label style="cursor:pointer; display:inline-flex; align-items:center; gap:5px; font-weight:600; color:#1e3a8a;">
            <input type="radio" name="templateMode" value="incubation" checked onchange="onTemplateModeChange(this.value)" />
            <span>孵化板块模板</span>
          </label>
          <span class="hint">（按科目序号对齐）</span>
          <label style="margin-left:22px; cursor:pointer; display:inline-flex; align-items:center; gap:5px; font-weight:600; color:#15803d;">
            <input type="radio" name="templateMode" value="manguo" onchange="onTemplateModeChange(this.value)" />
            <span>满国板块模板</span>
          </label>
          <span class="hint">（先通用防篡改格式验证，再按行列精准匹配 + 台账合并）</span>
        </div>
        <div class="form-row">
          <span class="lbl">底稿文件夹</span>
          <button class="btn" onclick="pickDataFolder()">浏览</button>
          <input type="text" id="dataFolderPath" placeholder="选择底稿文件夹路径" style="flex:1;" />
        </div>
        <div class="form-row">
          <span class="lbl">基准底稿</span>
          <button class="btn" onclick="pickBaselineFile()">选择</button>
          <input type="text" id="baselinePath" placeholder="选择基准模板文件" style="flex:1;" />
        </div>
        <div class="form-row" style="margin-top:10px; padding-top:10px; border-top:1px solid var(--border-light);">
          <span class="lbl"></span>
          <button class="btn btn-primary" onclick="startIdentifyAndCheck()">确定并核对</button>
        </div>
      </div>
    </div>

    <div id="step1Results" style="display:none;">
      <div class="kpi-strip">
        <div class="kpi-cell"><span class="hint">已扫描</span><span class="kpi-val" id="statTotal">0</span></div>
        <div class="kpi-cell kpi-ok"><span class="hint">通过</span><span class="kpi-val" id="statValid">0</span></div>
        <div class="kpi-cell kpi-err"><span class="hint">异常</span><span class="kpi-val" id="statErr">0</span></div>
      </div>

      <!-- 重复项目预警 -->
      <div id="warnDupBox" class="box warn-box" style="display:none;">
        <div class="box-head">
          <span class="box-title" style="color:#92400e;">重复项目预警（避免重复汇总）</span>
          <span class="hint" id="warnDupHint"></span>
        </div>
        <div class="box-body" style="padding:8px 12px;" id="warnDupBody"></div>
      </div>

      <!-- 公式未缓存告警 -->
      <div id="warnFormulaBox" class="box warn-box" style="display:none;">
        <div class="box-head">
          <span class="box-title" style="color:#92400e;">公式缓存为空提醒</span>
          <span class="hint">建议先在 Excel 中打开以下底稿并点击保存，以免公式格被读为空值</span>
        </div>
        <div class="box-body" style="padding:8px 12px;" id="warnFormulaBody"></div>
      </div>

      <!-- 公式防篡改告警（满国模板专属：检测小计/合计/利润公式被改成死数或公式报错） -->
      <div id="warnTamperBox" class="box warn-box" style="display:none;">
        <div class="box-head">
          <span class="box-title" style="color:#b91c1c;">公式防篡改提醒（疑似手工改死数或公式异常）</span>
          <span class="hint">以下底稿的汇总/小计公式与基准不一致，请复核后再决定是否纳入</span>
        </div>
        <div class="box-body" style="padding:8px 12px;" id="warnTamperBody"></div>
      </div>

      <!-- 明细行不统一及降级罗列说明（满国模板专属：识别表头后明确告知哪些表将仅罗列或自动降级为罗列表） -->
      <div id="rowNoticeBox" class="box warn-box" style="display:none;">
        <div class="box-head">
          <span class="box-title" style="color:#92400e;" id="rowNoticeTitle">明细行不统一及降级罗列说明</span>
          <span class="hint">以下工作表行数不固定或各单位明细行不一致，汇总时将自动降级生成「罗列表」，并在对应 Sheet 首行注明原因</span>
        </div>
        <div class="box-body" style="padding:0;">
          <div class="tbl-wrap" style="max-height:220px; border:none;">
            <table class="grid">
              <thead><tr><th style="width:190px;">工作表</th><th style="width:128px;">汇总方式</th><th style="width:280px;">Sheet 首行说明</th><th>检测详情</th></tr></thead>
              <tbody id="rowNoticeTbody"></tbody>
            </table>
          </div>
        </div>
      </div>

      <!-- 异常底稿表格 -->
      <div id="errorBox" class="box err-box" style="display:none;">
        <div class="box-head">
          <span class="box-title" style="color:var(--danger);">异常文件</span>
          <button class="btn btn-danger btn-xs" onclick="exportErrorExcel()">导出清单</button>
        </div>
        <div class="box-body" style="padding:0;">
          <div class="tbl-wrap" style="max-height:240px; border:none;">
            <table class="grid">
              <thead><tr><th class="center" style="width:46px;">序号</th><th style="width:110px;">类型</th><th style="width:240px;">文件名</th><th>原因</th></tr></thead>
              <tbody id="errorTbody"></tbody>
            </table>
          </div>
        </div>
      </div>

      <!-- 双栏：参与合并的Sheet + 表头信息 -->
      <div class="two-col">
        <div class="box">
          <div class="box-head">
            <span class="box-title">参与合并的Sheet</span>
            <button class="btn btn-xs" onclick="recheckFolder()">重新核对</button>
          </div>
          <div class="box-body" style="padding:0;">
            <div class="tbl-wrap" style="max-height:260px; border:none;">
              <table class="grid">
                <thead><tr><th class="center" style="width:38px;">选</th><th>Sheet名称</th><th style="width:170px;">合并依据（可手选）</th><th style="width:76px;">类型</th><th style="width:62px;">状态</th></tr></thead>
                <tbody id="sheetCheckTbody"></tbody>
              </table>
            </div>
          </div>
        </div>

        <div class="box">
          <div class="box-head">
            <span class="box-title">表头信息</span>
            <span class="hint" id="kvSheetLabel"></span>
          </div>
          <div class="box-body" style="padding:0;">
            <div class="tbl-wrap" style="max-height:260px; border:none;">
              <table class="grid">
                <thead><tr><th style="width:140px;">字段名</th><th class="center" style="width:66px;">位置</th><th>识别值</th></tr></thead>
                <tbody id="kvPreviewTbody"></tbody>
              </table>
            </div>
          </div>
        </div>
      </div>

      <!-- 通过文件清单 -->
      <div class="box">
        <div class="box-head">
          <span class="box-title">通过文件</span>
          <button class="btn btn-primary" id="btnNextStep2" onclick="goStep(2)">下一步</button>
        </div>
        <div class="box-body" style="padding:0;">
          <div class="tbl-wrap" style="max-height:240px; border:none;">
            <table class="grid">
              <thead id="validThead"></thead>
              <tbody id="validTbody"></tbody>
            </table>
          </div>
        </div>
      </div>
    </div>
  </section>

  <!-- ==================== 第 2 步：汇总范围 ==================== -->
  <section class="page" id="step2">
    <div id="step2Empty" class="box empty">
      请先完成第 1 步核对。<br/><br/>
      <button class="btn btn-primary" onclick="goStep(1)">返回第 1 步</button>
    </div>

    <div id="step2Body" style="display:none;">
      <div class="box">
        <div class="box-head">
          <div class="bar">
            <span class="box-title">选择汇总范围</span>
            <span class="hint">先在左侧选择「汇总维度」，再在右侧勾选「汇总详细」</span>
          </div>
          <button class="btn btn-xs" onclick="clearAllFilters()">重置全部筛选</button>
        </div>
        <div class="box-body">
          <div class="split-35">
            <div class="box" style="margin-bottom:0;">
              <div class="box-head">
                <span class="box-title">汇总维度</span>
              </div>
              <div class="box-body" style="padding:0;">
                <div class="tbl-wrap" style="max-height:340px; border:none;">
                  <table class="grid">
                    <thead><tr><th>维度名称</th><th class="center" style="width:68px;">选项数</th><th style="width:96px;">当前状态</th></tr></thead>
                    <tbody id="dimListTbody"></tbody>
                  </table>
                </div>
              </div>
            </div>

            <div class="box" style="margin-bottom:0;">
              <div class="box-head">
                <span class="box-title" id="dimValBoxTitle">汇总详细</span>
                <div class="bar">
                  <button class="btn btn-xs" onclick="selectAllCurDim(true)">全选</button>
                  <button class="btn btn-xs" onclick="selectAllCurDim(false)">清空</button>
                </div>
              </div>
              <div class="box-body" style="padding:0;">
                <div class="tbl-wrap" style="max-height:340px; border:none;">
                  <table class="grid">
                    <thead><tr><th class="center" style="width:46px;">选</th><th>明细选项</th><th class="num" style="width:76px;">份数</th></tr></thead>
                    <tbody id="dimValTbody"></tbody>
                  </table>
                </div>
              </div>
            </div>
          </div>

          <div style="margin-top:10px; padding:8px 12px; background:var(--primary-soft); border:1px solid #bfdbfe; border-radius:3px; display:flex; align-items:center; justify-content:space-between; gap:10px; flex-wrap:wrap;">
            <span id="activeFilterSummary" style="font-weight:600; color:#1e3a8a;">将对全部底稿进行汇总</span>
            <span class="badge b-blue" id="scopeHitBadge">0 份</span>
          </div>
        </div>
      </div>

      <div class="box">
        <div class="box-head">
          <span class="box-title">筛选出的底稿清单</span>
          <button class="btn btn-primary" onclick="goStep(3)">下一步</button>
        </div>
        <div class="box-body" style="padding:0;">
          <div class="tbl-wrap" style="max-height:240px; border:none;">
            <table class="grid">
              <thead id="scopeThead"></thead>
              <tbody id="scopeTbody"></tbody>
            </table>
          </div>
        </div>
      </div>
    </div>
  </section>

  <!-- ==================== 第 3 步：选项与输出 ==================== -->
  <section class="page" id="step3">
    <div id="step3Empty" class="box empty">
      请先完成第 1 步核对。<br/><br/>
      <button class="btn btn-primary" onclick="goStep(1)">返回第 1 步</button>
    </div>

    <div id="step3Body" style="display:none;">
      <div class="excel-book">
        <div class="excel-toolbar">
          <div class="bar">
            <span class="badge b-green" id="pvKindBadge">汇总</span>
            <span class="box-title" id="pvSheetTitle">数据预览</span>
            <span class="hint" id="pvSheetStats"></span>
          </div>
          <div class="bar" id="pvTopActions"></div>
        </div>

        <div class="box-body" id="pvContentArea" style="padding:10px 12px;">
          <div class="empty">点击下方任意 Sheet 页签查看并勾选数据</div>
        </div>

        <div class="excel-tabbar">
          <div class="excel-nav-btns">
            <button class="excel-nav-btn" title="向左滚动" onclick="scrollSheetTabs(-260)">&#8249;</button>
            <button class="excel-nav-btn" title="向右滚动" onclick="scrollSheetTabs(260)">&#8250;</button>
          </div>
          <div class="excel-tabs-scroll" id="excelTabsContainer"></div>
          <div class="excel-tabbar-right">
            <button class="btn btn-xs" onclick="batchEnableAllTabs(true)">全选</button>
            <button class="btn btn-xs" onclick="batchEnableAllTabs(false)">全取消</button>
          </div>
        </div>
      </div>

      <div class="box">
        <div class="box-head">
          <span class="box-title">导出</span>
        </div>
        <div class="box-body">
          <div class="form-row">
            <span class="lbl">输出方式</span>
            <label style="cursor:pointer;"><input type="radio" name="wbMode" value="combined" checked onchange="syncExportOptionStates()" /> 合并为 1 个文件</label>
            <label style="margin-left:18px; cursor:pointer;"><input type="radio" name="wbMode" value="separate" onchange="syncExportOptionStates()" /> 分 2 个文件导出</label>
          </div>
          <div class="form-row">
            <span class="lbl">导出选项</span>
            <label style="cursor:pointer;"><input type="checkbox" id="optIncludeAudit" checked /> 附带「合并说明」留痕页</label>
            <label style="margin-left:16px; cursor:pointer;"><input type="checkbox" id="optSkipEmptyDetail" onchange="setSkipEmptyDetail(this.checked)" /> 明细表跳过全空/全0行</label>
            <label style="margin-left:16px; cursor:pointer;" id="lblLinkSumifs" title="仅在「合并为 1 个文件」时生效：汇总表数值用 SUMIFS 公式联动相邻详细表"><input type="checkbox" id="optLinkSumifs" /> 汇总表使用 SUMIFS 公式联动明细表</label>
          </div>
          <div class="form-row">
            <span class="lbl">按维度拆分</span>
            <select id="splitByDimSelect" style="min-width:240px;">
              <option value="">不拆分</option>
            </select>
          </div>
          <div class="form-row">
            <span class="lbl">输出名称</span>
            <input type="text" id="scopeNameInput" placeholder="如：A单位-2027预算" style="width:260px;" />
            <span class="lbl" style="width:70px; margin-left:10px;">保存目录</span>
            <input type="text" id="outputDirInput" style="flex:1;" />
            <button class="btn btn-xs" onclick="pickOutputFolder()">浏览</button>
          </div>
          <div class="form-row" style="margin-top:12px; padding-top:10px; border-top:1px solid var(--border-light);">
            <span class="lbl"></span>
            <button class="btn btn-success" style="height:34px; padding:0 24px; font-weight:600;" onclick="runExport()">导出 Excel</button>
            <span class="hint" id="exportSummaryHint"></span>
          </div>

          <div id="resultBox" class="box ok-box" style="display:none; margin-top:12px; margin-bottom:0;">
            <div class="box-head">
              <span class="box-title" style="color:var(--success);">导出完成</span>
              <button class="btn btn-success btn-xs" onclick="openOutputFolder()">打开目录</button>
            </div>
            <div class="box-body" style="padding:0;">
              <table class="grid">
                <thead><tr><th class="center" style="width:46px;">序号</th><th style="width:140px;">类型</th><th>文件名</th><th class="center" style="width:76px;">底稿数</th><th class="center" style="width:76px;">Sheet数</th></tr></thead>
                <tbody id="resultTbody"></tbody>
              </table>
            </div>
          </div>
        </div>
      </div>
    </div>
  </section>

  </main>
</div>

<div class="toast" id="toast"></div>

<script>
// ==================== 全局状态 ====================
let currentSchema = null;
let validationRes = null;
let selectedDimIdx = 0;         // 第 2 步左表当前选中的维度索引
let activeFilters = {};         // {dimName: Set(values)}

// 第 3 步状态：每个 汇总Sheet 和 详细Sheet 独立管理 enabled / transposed
let summarySheetList = [];      // [{key, label, sheetIdx, enabled, transposed, isKv}]
let detailSheetList = [];       // [{key, label, sheetIdx, enabled, transposed, kind: 'project_list'|'sheet'|'wide'}]
let activePreview = null;       // {group: 'summary'|'detail', idx: number}
let detailViewMode = "preview"; // 'preview' (实时带项目预览) | 'matrix' (源表二维矩阵勾选)
let detailSelectedDims = new Set(); // 明细附带表头字段
let primaryIdField = "";        // 明细主标识字段（项目名称）
let excludedPairs = new Set();  // 保留兼容
let excludedFilePaths = new Set(); // 第 1 步通过文件中用户手动取消勾选排除的文件（如重复底稿）
let skipEmptyDetailRows = false;   // 明细表是否跳过全空/全0行
let searchRowKeyword = "";
let lastOutputDir = "";
let savedProfilesCache = [];
let activeProfileFile = "";

function getTemplateMode() {
  return document.querySelector('input[name="templateMode"]:checked')?.value || "incubation";
}

function setTemplateMode(mode) {
  const m = (mode === "manguo") ? "manguo" : "incubation";
  const rad = document.querySelector(`input[name="templateMode"][value="${m}"]`);
  if (rad) rad.checked = true;
}

function onTemplateModeChange(val) {
  currentSchema = null;
  validationRes = null;
  detailPreviewCache = {};
  document.getElementById("step1Results").style.display = "none";
  toast(val === "manguo"
    ? "已切换为「满国板块模板」（先防篡改格式验证，再按行列精准匹配）"
    : "已切换为「孵化板块模板」（按科目序号对齐）", 3000);
}

async function withProgress(initialMsg, asyncFn) {
  const banner = document.getElementById("progressBanner");
  const txtEl = document.getElementById("progressText");
  const pctEl = document.getElementById("progressPct");
  const fillEl = document.getElementById("progressFill");
  txtEl.textContent = initialMsg;
  pctEl.textContent = "0%";
  fillEl.style.width = "4%";
  banner.style.display = "block";

  let stopped = false;
  const poll = async () => {
    while (!stopped) {
      try {
        const res = await fetch("/api/progress");
        if (res.ok) {
          const st = await res.json();
          if (st.active) {
            const pct = Math.min(99, Math.max(2, Math.round((st.current / Math.max(1, st.total)) * 100)));
            txtEl.textContent = st.message || initialMsg;
            pctEl.textContent = pct + "%";
            fillEl.style.width = pct + "%";
          }
        }
      } catch (e) {}
      await new Promise(r => setTimeout(r, 220));
    }
  };
  const pollPromise = poll();
  try {
    const out = await asyncFn();
    pctEl.textContent = "100%";
    fillEl.style.width = "100%";
    return out;
  } finally {
    stopped = true;
    await pollPromise;
    setTimeout(() => { banner.style.display = "none"; }, 350);
  }
}

function syncExportOptionStates() {
  const wbMode = document.querySelector('input[name="wbMode"]:checked')?.value || "combined";
  const chk = document.getElementById("optLinkSumifs");
  const lbl = document.getElementById("lblLinkSumifs");
  if (!chk) return;
  if (wbMode !== "combined") {
    chk.checked = false;
    chk.disabled = true;
    if (lbl) lbl.style.color = "#9ca3af";
  } else {
    chk.disabled = false;
    if (lbl) lbl.style.color = "";
  }
}

function setSkipEmptyDetail(checked) {
  skipEmptyDetailRows = !!checked;
  const expChk = document.getElementById("optSkipEmptyDetail");
  if (expChk && expChk.checked !== skipEmptyDetailRows) expChk.checked = skipEmptyDetailRows;
  if (activePreview && activePreview.group === "detail") renderActivePreview();
}

function toast(msg, ms = 2600) {
  const el = document.getElementById("toast");
  el.textContent = msg;
  el.style.display = "block";
  clearTimeout(window._t);
  window._t = setTimeout(() => { el.style.display = "none"; }, ms);
}

function esc(s) {
  return String(s ?? "").replace(/&/g,"&amp;").replace(/</g,"&lt;").replace(/>/g,"&gt;").replace(/"/g,"&quot;");
}

async function api(url, body = null) {
  const opts = body ? {
    method: "POST",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify(body),
  } : { method: "GET" };
  const res = await fetch(url, opts);
  const data = await res.json();
  if (!res.ok || data.error) throw new Error(data.error || "操作失败");
  return data;
}

function goStep(n) {
  [1, 2, 3].forEach(i => {
    document.getElementById("step" + i).classList.toggle("active", i === n);
    document.getElementById("nav" + i).classList.toggle("active", i === n);
  });
  if (n === 2) renderStep2();
  if (n === 3) renderStep3();
}

function markDone(n) { document.getElementById("nav" + n).classList.add("done"); }

// ==================== 常用单位配置 ====================
async function refreshProfiles() {
  try {
    const data = await api("/api/profiles");
    savedProfilesCache = data.profiles || [];
    const sel = document.getElementById("savedProfileSelect");
    sel.innerHTML = '<option value="">常用单位配置...</option>';
    savedProfilesCache.forEach(p => {
      const opt = document.createElement("option");
      opt.value = p.file_name;
      opt.textContent = p.profile_name;
      sel.appendChild(opt);
    });
    if (activeProfileFile) sel.value = activeProfileFile;

    const listBox = document.getElementById("profileListBox");
    if (!savedProfilesCache.length) {
      listBox.innerHTML = '<div class="hint" style="padding:10px; text-align:center;">暂无配置</div>';
    } else {
      listBox.innerHTML = savedProfilesCache.map((p, i) => `
        <div class="profile-item ${p.file_name === activeProfileFile ? 'active' : ''}" onclick="loadSavedProfileByIdx(${i})" title="点击载入此单位配置">
          <span style="overflow:hidden; text-overflow:ellipsis; white-space:nowrap; flex:1;">${esc(p.profile_name)}</span>
          <span style="display:inline-flex; align-items:center; gap:2px; flex-shrink:0;">
            <button class="profile-act-btn" title="重命名" onclick="event.stopPropagation(); renameProfileByIdx(${i});">改名</button>
            <button class="profile-act-btn del" title="删除" onclick="event.stopPropagation(); deleteProfileByIdx(${i});">删</button>
          </span>
        </div>`).join("");
    }
  } catch (e) {}
}

function loadSavedProfileByIdx(idx) {
  const p = savedProfilesCache[idx];
  if (p) loadSavedProfile(p.file_name);
}

async function renameProfileByIdx(idx) {
  const p = savedProfilesCache[idx];
  if (!p) return;
  const newName = window.prompt("请输入新的配置名称：", p.profile_name);
  if (!newName || !newName.trim() || newName.trim() === p.profile_name) return;
  try {
    const res = await api("/api/rename_profile", { old_file_name: p.file_name, new_name: newName.trim() });
    if (activeProfileFile === p.file_name) {
      activeProfileFile = res.file_name || "";
      document.getElementById("scopeNameInput").value = newName.trim();
    }
    await refreshProfiles();
    toast(`已重命名为：${newName.trim()}`);
  } catch (e) { toast("重命名失败：" + e.message, 4000); }
}

async function deleteProfileByIdx(idx) {
  const p = savedProfilesCache[idx];
  if (!p) return;
  if (!window.confirm(`确定删除已保存的单位配置「${p.profile_name}」吗？`)) return;
  try {
    await api("/api/delete_profile", { file_name: p.file_name });
    if (activeProfileFile === p.file_name) activeProfileFile = "";
    await refreshProfiles();
    toast(`已删除配置：${p.profile_name}`);
  } catch (e) { toast("删除失败：" + e.message, 4000); }
}

async function loadSavedProfile(fileName) {
  if (!fileName) return;
  try {
    const prof = await api("/api/load_profile?name=" + encodeURIComponent(fileName));
    activeProfileFile = fileName;
    if (prof.template_mode) setTemplateMode(prof.template_mode);
    const sample = prof.stored_template_path || prof.source_sample_file;
    document.getElementById("baselinePath").value = sample;
    document.getElementById("scopeNameInput").value = prof.profile_name;
    await analyzeBaselineOnly(sample, prof);
    await refreshProfiles();
    toast(`已载入单位配置：${prof.profile_name}`);
    goStep(1);
  } catch (e) { toast("载入失败：" + e.message, 4000); }
}

// ==================== 第 1 步：导入与核对 ====================
async function pickDataFolder() {
  const res = await api("/api/pick_folder?title=" + encodeURIComponent("选择底稿文件夹"));
  if (!res.path) return;
  document.getElementById("dataFolderPath").value = res.path;
  // 自动带出文件夹内首份 Excel 作为默认基准底稿（允许手动更换）
  try {
    const first = await api("/api/first_excel?folder=" + encodeURIComponent(res.path));
    if (first.path) {
      document.getElementById("baselinePath").value = first.path;
      toast("已自动选用文件夹首份底稿作为基准，可手动更换", 3200);
    }
  } catch (e) {}
}

async function pickBaselineFile() {
  const res = await api("/api/pick_file");
  if (res.path) document.getElementById("baselinePath").value = res.path;
}

function getKvSheet() {
  if (!currentSchema) return null;
  return currentSchema.sheets.find(s => s.sheet_type === "kv_form") || null;
}

function initSchemaDefaults(schema, savedProf = null) {
  const savedMap = savedProf ? new Map(savedProf.sheets.map(s => [s.sheet_name, s])) : null;
  schema.sheets.forEach(s => {
    if (savedMap) s.enabled = savedMap.has(s.sheet_name);
    else s.enabled = (s.sheet_state === "visible" && s.sheet_type !== "toc" && s.sheet_type !== "empty" && s.sheet_type !== "reference");

    const ps = savedMap ? savedMap.get(s.sheet_name) : null;
    s.merge_basis = (ps && ps.merge_basis) ? ps.merge_basis : "auto";
    (s.kv_fields || []).forEach(f => {
      f.standard_name = f.label;
      f.selected = !f.is_custom_blank;
    });

    const ptMap = ps ? new Map((ps.tables || []).map(t => [t.table_id, t])) : null;
    (s.tables || []).forEach(t => {
      const pt = ptMap ? ptMap.get(t.table_id) : null;
      t.enabled = true;
      const has27 = t.columns.some(c => c.role === "metric" && (
        c.full_path.includes("2027年预算合计") || c.full_path.includes("27年预算 > 金额") ||
        c.full_path.includes("2027年预算 > 年度合计") || c.full_path === "2027年"
      ));
      const savedCols = pt ? new Set(pt.selected_columns.map(c => c.full_path)) : null;
      const savedRows = pt ? new Set(pt.selected_rows.map(r => r.row_key)) : null;

      t.columns.forEach(c => {
        c.standard_name = c.full_path;
        if (c.role !== "metric") { c.selected = false; return; }
        if (savedCols) c.selected = savedCols.has(c.full_path);
        else if (has27) {
          c.selected = (
            c.full_path.includes("预算合计") || c.full_path.includes("27年预算 > 金额") ||
            c.full_path.includes("年度合计") || c.full_path === "2027年" || c.full_path === "2026年" ||
            c.full_path.includes("全量预估")
          );
        } else {
          c.selected = true;
        }
      });
      t.rows.forEach(r => {
        r.standard_name = r.full_path;
        if (savedRows) r.selected = savedRows.has(r.row_key);
        else {
          const isL3 = r.code && r.code.split("-").length >= 3;
          r.selected = !r.is_placeholder && !r.is_section_only && !isL3;
        }
      });
    });
  });
}

function rebuildOutputSheetLists() {
  const prevSum = new Map(summarySheetList.map(x => [x.key, x]));
  const prevDet = new Map(detailSheetList.map(x => [x.key, x]));

  summarySheetList = [];
  detailSheetList = [];

  // 1. 汇总 Sheet 列表（基础信息表默认不勾选输出，仍正常提取维度表头）
  currentSchema.sheets.forEach((s, idx) => {
    if (!s.enabled) return;
    const old = prevSum.get(s.sheet_name);
    summarySheetList.push({
      key: s.sheet_name,
      label: s.sheet_name,
      sheetIdx: idx,
      enabled: old ? old.enabled : (s.sheet_type !== "kv_form"),
      transposed: old ? old.transposed : false,
      isKv: s.sheet_type === "kv_form",
    });
  });

  // 2. 详细 Sheet 列表：项目清单（默认不勾选）+ 各明细表 + 全指标总表
  const oldPL = prevDet.get("__PROJECT_LIST__");
  detailSheetList.push({
    key: "__PROJECT_LIST__",
    label: "详细-项目清单",
    sheetIdx: -1,
    enabled: oldPL ? oldPL.enabled : false,
    transposed: oldPL ? oldPL.transposed : false,
    kind: "project_list",
  });

  currentSchema.sheets.forEach((s, idx) => {
    if (!s.enabled || s.sheet_type === "kv_form" || !(s.tables || []).length) return;
    const old = prevDet.get(s.sheet_name);
    const shortName = s.sheet_name.replace(/【.*?】/g, "").trim();
    detailSheetList.push({
      key: s.sheet_name,
      label: `详细-${shortName}`,
      sheetIdx: idx,
      enabled: old ? old.enabled : true,
      transposed: old ? old.transposed : false,
      kind: "sheet",
    });
  });

  const oldWide = prevDet.get("__WIDE_ALL__");
  detailSheetList.push({
    key: "__WIDE_ALL__",
    label: "详细-全指标总表",
    sheetIdx: -1,
    enabled: oldWide ? oldWide.enabled : false,
    transposed: oldWide ? oldWide.transposed : false,
    kind: "wide",
  });

  if (!activePreview) {
    const firstMatrix = summarySheetList.findIndex(x => !x.isKv);
    if (firstMatrix >= 0) activePreview = { group: "summary", idx: firstMatrix };
    else if (detailSheetList.length > 0) activePreview = { group: "detail", idx: 0 };
  }
}

async function analyzeBaselineOnly(fp, savedProf = null) {
  const mode = (savedProf && savedProf.template_mode) ? savedProf.template_mode : getTemplateMode();
  const sc = await api("/api/analyze", { file_path: fp, template_mode: mode });
  initSchemaDefaults(sc, savedProf);
  currentSchema = sc;

  const kvSheet = getKvSheet();
  detailSelectedDims = new Set();
  primaryIdField = "";
  if (kvSheet) {
    const validLabels = kvSheet.kv_fields.filter(f => !f.is_custom_blank).map(f => f.label);
    primaryIdField = validLabels.find(l => l.includes("项目/门店简称") || l.includes("项目/门店名称")) || validLabels[0] || "";
    const pref = validLabels.filter(l => l.includes("项目/门店简称") || l.includes("项目/门店名称") || l === "所属单位" || l === "所属大区");
    (pref.length ? pref : validLabels.slice(0, 2)).forEach(l => detailSelectedDims.add(l));
  }
  excludedPairs = new Set();
  rebuildOutputSheetLists();

  // 若载入了已保存配置，完整还原 Sheet 勾选/转置、附带表头及导出选项
  const uiPref = savedProf && savedProf.ui_preferences;
  if (uiPref) {
    if (uiPref.summary_sheet_opts) {
      summarySheetList.forEach(x => {
        const s = uiPref.summary_sheet_opts[x.key];
        if (s) { x.enabled = !!s.enabled; x.transposed = !!s.transposed; }
      });
    }
    if (uiPref.detail_sheet_opts) {
      detailSheetList.forEach(x => {
        const d = uiPref.detail_sheet_opts[x.key];
        if (d) { x.enabled = !!d.enabled; x.transposed = !!d.transposed; }
      });
    }
    if (Array.isArray(uiPref.detail_header_fields) && uiPref.detail_header_fields.length) {
      detailSelectedDims = new Set(uiPref.detail_header_fields);
    }
    if (uiPref.primary_id_field) primaryIdField = uiPref.primary_id_field;
    if (typeof uiPref.skip_empty_detail_rows === "boolean") {
      setSkipEmptyDetail(uiPref.skip_empty_detail_rows);
    }
    if (typeof uiPref.include_audit_sheet === "boolean") {
      const el = document.getElementById("optIncludeAudit");
      if (el) el.checked = uiPref.include_audit_sheet;
    }
    if (typeof uiPref.combine_in_one_workbook === "boolean") {
      const targetVal = uiPref.combine_in_one_workbook ? "combined" : "separate";
      const rad = document.querySelector(`input[name="wbMode"][value="${targetVal}"]`);
      if (rad) rad.checked = true;
      syncExportOptionStates();
    }
    if (typeof uiPref.link_summary_formulas === "boolean") {
      const el = document.getElementById("optLinkSumifs");
      if (el && !el.disabled) el.checked = uiPref.link_summary_formulas;
    }
  }
}

function buildProfilePayload() {
  const scopeName = document.getElementById("scopeNameInput").value.trim();
  const m = currentSchema.file_name.match(/【([^-【】]+)/);
  const pname = scopeName || (m ? m[1] : "单位汇总");

  const kvSheet = getKvSheet();
  const headerInfoSheet = kvSheet ? {
    sheet_name: kvSheet.sheet_name,
    sheet_state: kvSheet.sheet_state,
    sheet_type: "kv_form",
    enabled: true,
    selected_kv_fields: (kvSheet.kv_fields || []).filter(f => !f.is_custom_blank).map(f => ({
      section: f.section, label: f.label, standard_name: f.standard_name || f.label,
      label_coord: f.label_coord, value_coord: f.value_coord,
    })),
    tables: [],
  } : null;

  const summaryOptsPref = {};
  summarySheetList.forEach(x => { summaryOptsPref[x.key] = { enabled: x.enabled, transposed: x.transposed }; });
  const detailOptsPref = {};
  detailSheetList.forEach(x => { detailOptsPref[x.key] = { enabled: x.enabled, transposed: x.transposed }; });
  const wbMode = document.querySelector('input[name="wbMode"]:checked')?.value || "combined";

  return {
    profile_name: pname,
    template_mode: getTemplateMode(),
    source_sample_file: currentSchema.file_path,
    col_fingerprint: currentSchema.col_fingerprint,
    full_fingerprint: currentSchema.full_fingerprint,
    header_info_sheet: headerInfoSheet,
    ui_preferences: {
      summary_sheet_opts: summaryOptsPref,
      detail_sheet_opts: detailOptsPref,
      detail_header_fields: Array.from(detailSelectedDims),
      primary_id_field: primaryIdField,
      skip_empty_detail_rows: skipEmptyDetailRows,
      link_summary_formulas: !!document.getElementById("optLinkSumifs")?.checked,
      include_audit_sheet: !!document.getElementById("optIncludeAudit")?.checked,
      combine_in_one_workbook: (wbMode === "combined"),
    },
    sheets: currentSchema.sheets.filter(s => s.enabled).map(s => ({
      sheet_name: s.sheet_name,
      sheet_state: s.sheet_state,
      sheet_type: s.sheet_type,
      merge_basis: s.merge_basis || "auto",
      enabled: true,
      selected_kv_fields: (s.kv_fields || []).filter(f => !f.is_custom_blank).map(f => ({
        section: f.section, label: f.label, standard_name: f.standard_name || f.label,
        label_coord: f.label_coord, value_coord: f.value_coord,
      })),
      tables: (s.tables || []).filter(t => t.enabled).map(t => ({
        table_id: t.table_id, title: t.title, enabled: true,
        is_ledger: !!t.is_ledger,
        is_running_seq: !!t.is_running_seq,
        allow_downgrade: !!t.allow_downgrade,
        anchor_keyword: t.anchor_keyword || "",
        anchor_cols: t.anchor_cols || [1, 5],
        end_keyword: t.end_keyword || "",
        hdr_span: (typeof t.hdr_span === "number") ? t.hdr_span : (t.header_end_row - t.header_start_row),
        data_offset: (typeof t.data_offset === "number") ? t.data_offset : (t.data_start_row - t.header_start_row),
        header_snapshot: t.header_snapshot || {},
        row_check_map: t.row_check_map || {},
        formula_check_coords: t.formula_check_coords || [],
        header_start_row: t.header_start_row, header_end_row: t.header_end_row,
        data_start_row: t.data_start_row, data_end_row: t.data_end_row,
        all_columns: t.columns.map(c => ({
          col_idx: c.col_idx, col_letter: c.col_letter, full_path: c.full_path,
          levels: c.levels || [],
          standard_name: c.standard_name || c.full_path, role: c.role,
        })),
        selected_columns: t.columns.filter(c => c.selected).map(c => ({
          col_idx: c.col_idx, col_letter: c.col_letter, full_path: c.full_path,
          levels: c.levels || [],
          standard_name: c.standard_name || c.full_path, role: c.role,
        })),
        all_rows: t.rows.map(r => ({
          row_idx: r.row_idx, code: r.code, row_key: r.row_key, full_path: r.full_path,
          standard_name: r.standard_name || r.full_path,
          col_vals: r.col_vals || {},
          is_placeholder: r.is_placeholder,
          is_section_only: r.is_section_only,
        })),
        selected_rows: t.rows.filter(r => r.selected).map(r => ({
          row_idx: r.row_idx, code: r.code, row_key: r.row_key, full_path: r.full_path,
          standard_name: r.standard_name || r.full_path,
        })),
      })),
    })),
  };
}

async function startIdentifyAndCheck() {
  const folder = document.getElementById("dataFolderPath").value.trim();
  const baseFile = document.getElementById("baselinePath").value.trim();
  if (!folder) { toast("请先选择底稿文件夹"); return; }
  if (!baseFile) { toast("请先选择基准底稿"); return; }

  try {
    await withProgress("正在识别基准表头并核对底稿文件夹...", async () => {
      await analyzeBaselineOnly(baseFile);
      await runCheckOnly(folder);
    });
  } catch (e) { toast("核对失败：" + e.message, 4500); }
}

async function recheckFolder() {
  const folder = document.getElementById("dataFolderPath").value.trim();
  if (!currentSchema || !folder) return;
  try {
    await withProgress("正在按当前勾选工作表重新核对...", async () => {
      rebuildOutputSheetLists();
      await runCheckOnly(folder);
    });
  } catch (e) { toast("核对失败：" + e.message, 4000); }
}

async function runCheckOnly(folder) {
  const profile = buildProfilePayload();
  if (!profile.sheets.length) { toast("请至少勾选 1 张工作表"); return; }

  validationRes = await api("/api/validate_folder", { folder_path: folder, profile });
  activeFilters = {};
  excludedFilePaths = new Set();
  detailPreviewCache = {};
  selectedDimIdx = 0;

  if (!document.getElementById("scopeNameInput").value.trim()) {
    document.getElementById("scopeNameInput").value = profile.profile_name;
  }
  if (!document.getElementById("outputDirInput").value.trim()) {
    document.getElementById("outputDirInput").value = validationRes.folder_path + "\\汇总输出";
  }

  renderStep1Results();
  if (validationRes.valid_count > 0) markDone(1);
  const dupCnt = (validationRes.duplicate_warnings || []).length;
  const fCnt = (validationRes.formula_warnings || []).length;
  let msg = `核对完成：通过 ${validationRes.valid_count} 份，异常 ${validationRes.error_count} 份`;
  if (dupCnt > 0) msg += `（发现 ${dupCnt} 组重复项目）`;
  if (fCnt > 0) msg += `（${fCnt} 份含未缓存公式）`;
  toast(msg, 3800);
}

function sheetTypeText(t) {
  return ({
    kv_form: "基础信息表",
    matrix: "明细矩阵表",
    multi_table: "多子表",
    flat_table: "横向表",
    ledger: "动态台账",
    reference: "参考字典",
    toc: "目录页",
    empty: "空表",
  })[t] || t;
}

function toggleValidFileIncluded(idx, checked) {
  if (!validationRes || !validationRes.valid_files[idx]) return;
  const fp = validationRes.valid_files[idx].file_path;
  if (checked) excludedFilePaths.delete(fp);
  else excludedFilePaths.add(fp);
  detailPreviewCache = {};
  renderStep1Results();
}

function renderStep1Results() {
  document.getElementById("step1Results").style.display = "block";
  const activeValidCount = validationRes.valid_files.filter(vf => !excludedFilePaths.has(vf.file_path)).length;
  document.getElementById("statTotal").textContent = validationRes.total_scanned;
  document.getElementById("statValid").textContent = excludedFilePaths.size > 0
    ? `${activeValidCount}/${validationRes.valid_count}`
    : validationRes.valid_count;
  document.getElementById("statErr").textContent = validationRes.error_count;

  // 0a. 重复项目预警
  const dups = validationRes.duplicate_warnings || [];
  const dupBox = document.getElementById("warnDupBox");
  if (dups.length > 0) {
    dupBox.style.display = "block";
    document.getElementById("warnDupHint").textContent = `共 ${dups.length} 组同名项目，可在下方「通过文件」直接取消勾选重复底稿`;
    document.getElementById("warnDupBody").innerHTML = dups.map(d => `
      <div style="margin-bottom:4px;">
        <span class="badge b-amber">重复 ${d.count} 份</span>
        <b>${esc(d.field)} = 「${esc(d.project_name)}」</b>：
        ${d.files.map(f => `<span class="mono">${esc(f.file_name)}</span>`).join(" / ")}
      </div>`).join("");
  } else {
    dupBox.style.display = "none";
  }

  // 0b. 公式未缓存告警
  const fwarns = validationRes.formula_warnings || [];
  const fBox = document.getElementById("warnFormulaBox");
  if (fwarns.length > 0) {
    fBox.style.display = "block";
    document.getElementById("warnFormulaBody").innerHTML = fwarns.map(w => `
      <div style="margin-bottom:3px;">
        <span class="badge b-amber">${w.count} 格未缓存</span>
        <b>${esc(w.file_name)}</b> <span class="hint">(${esc(w.rel_path)})</span>
      </div>`).join("");
  } else {
    fBox.style.display = "none";
  }

  // 0c. 公式防篡改告警（满国模板专属：检测汇总/小计公式是否被改死数或报错）
  const twarns = validationRes.tamper_warnings || [];
  const tBox = document.getElementById("warnTamperBox");
  if (twarns.length > 0) {
    tBox.style.display = "block";
    document.getElementById("warnTamperBody").innerHTML = twarns.map(w => `
      <div style="margin-bottom:4px;">
        <span class="badge b-red">公式被改</span>
        <b>${esc(w.file_name)}</b>：${(w.details || []).slice(0, 3).map(d => esc(d)).join("；")}
      </div>`).join("");
  } else {
    tBox.style.display = "none";
  }

  // 0d. 明细行不统一及降级罗列说明（满国模板专属）
  const rNotices = validationRes.row_inconsistency_notices || [];
  const rnBox = document.getElementById("rowNoticeBox");
  if (rNotices.length > 0) {
    rnBox.style.display = "block";
    document.getElementById("rowNoticeTitle").textContent = `明细行不统一及降级罗列说明（共 ${rNotices.length} 张工作表）`;
    document.getElementById("rowNoticeTbody").innerHTML = rNotices.map(n => {
      const bCls = n.kind === "downgraded" ? "b-amber" : (n.kind === "ledger" ? "b-blue" : "b-gray");
      return `
        <tr>
          <td><b>${esc(n.sheet_name)}</b></td>
          <td><span class="badge ${bCls}">${esc(n.mode_label || "仅罗列")}</span></td>
          <td style="color:#92400e;">${esc(n.reason || "")}</td>
          <td class="hint">${esc(n.detail || "")}</td>
        </tr>`;
    }).join("");
  } else {
    rnBox.style.display = "none";
  }

  // 1. 异常清单表
  const errBox = document.getElementById("errorBox");
  if (validationRes.error_count > 0) {
    errBox.style.display = "block";
    document.getElementById("errorTbody").innerHTML = validationRes.error_files.map((ef, i) => `
      <tr>
        <td class="center mono">${i + 1}</td>
        <td><span class="badge ${ef.error_type === '识别出错' ? 'b-red' : 'b-amber'}">${esc(ef.error_type || '不一致')}</span></td>
        <td><b>${esc(ef.file_name)}</b><div class="hint">${esc(ef.rel_path)}</div></td>
        <td style="color:var(--danger);">${ef.reasons.map(r => esc(r)).join("<br/>")}</td>
      </tr>`).join("");
  } else {
    errBox.style.display = "none";
  }

  // 2. 工作表勾选表（含每张表的「手选合并依据」下拉框）
  document.getElementById("sheetCheckTbody").innerHTML = currentSchema.sheets.map((s, idx) => {
    const canChooseBasis = (s.sheet_type !== "kv_form" && s.sheet_type !== "toc" && s.sheet_type !== "empty" && s.sheet_type !== "reference" && (s.tables || []).length > 0);
    let basisCell = `<span class="hint">—</span>`;
    if (s.sheet_type === "kv_form") {
      basisCell = `<span class="hint">表头维度提取</span>`;
    } else if (canChooseBasis) {
      const opts = getMergeBasisOptions(s);
      const curVal = s.merge_basis || "auto";
      basisCell = `<select style="width:100%; height:24px; font-size:12px;" onchange="changeSheetMergeBasis(${idx}, this.value)">
        ${opts.map(o => `<option value="${esc(o.value)}" ${curVal === o.value ? 'selected' : ''}>${esc(o.label)}</option>`).join("")}
      </select>`;
    }
    return `
      <tr>
        <td class="center"><input type="checkbox" ${s.enabled ? 'checked' : ''} onchange="toggleCoreSheet(${idx}, this.checked)" /></td>
        <td>${esc(s.sheet_name)}</td>
        <td>${basisCell}</td>
        <td>${sheetTypeText(s.sheet_type)}</td>
        <td>${s.sheet_state === 'visible' ? '<span class="badge b-green">可见</span>' : '<span class="badge b-gray">隐藏</span>'}</td>
      </tr>`;
  }).join("");

  // 3. 基础信息表头识别预览表
  const kvSheet = getKvSheet();
  const dimOpts = validationRes.dimension_options || {};
  if (kvSheet) {
    document.getElementById("kvSheetLabel").textContent = `来源：${kvSheet.sheet_name}`;
    const kvRows = kvSheet.kv_fields.filter(f => !f.is_custom_blank);
    document.getElementById("kvPreviewTbody").innerHTML = kvRows.map(f => {
      const vals = dimOpts[f.label] || [];
      const preview = vals.slice(0, 4).join("、") + (vals.length > 4 ? ` 等${vals.length}项` : "");
      return `
        <tr>
          <td><b>${esc(f.label)}</b></td>
          <td class="center mono">${esc(f.value_coord)}</td>
          <td>${esc(preview || "（未填写）")}</td>
        </tr>`;
    }).join("");
  } else {
    document.getElementById("kvSheetLabel").textContent = "未识别到基础信息表单";
    document.getElementById("kvPreviewTbody").innerHTML = `<tr><td colspan="3" class="empty">未在基准底稿中识别到键值对基础信息表</td></tr>`;
  }

  // 4. 核对通过的底稿清单（支持直接取消勾选重复底稿，并展示重复/公式告警标签）
  const dimKeys = Object.keys(dimOpts).slice(0, 5);
  document.getElementById("validThead").innerHTML = `<tr><th class="center" style="width:42px;">纳入</th><th class="center" style="width:46px;">序号</th><th>底稿文件名</th><th style="width:96px;">检查状态</th>${dimKeys.map(k => `<th>${esc(k)}</th>`).join("")}</tr>`;
  document.getElementById("validTbody").innerHTML = validationRes.valid_files.map((vf, i) => {
    const included = !excludedFilePaths.has(vf.file_path);
    const rowCls = !included ? "row-excluded" : (vf.is_duplicate ? "row-dup" : "");
    let badges = "";
    if (vf.is_duplicate) badges += `<span class="badge b-amber">疑似重复</span> `;
    if ((vf.tampered_formulas || []).length > 0) badges += `<span class="badge b-red">公式被改</span> `;
    if ((vf.uncached_formula_count || 0) > 0) badges += `<span class="badge b-amber">公式未缓存</span>`;
    if (!badges) badges = `<span class="badge b-green">正常</span>`;
    return `
      <tr class="${rowCls}">
        <td class="center"><input type="checkbox" ${included ? 'checked' : ''} onchange="toggleValidFileIncluded(${i}, this.checked)" /></td>
        <td class="center mono">${i + 1}</td>
        <td><b>${esc(vf.file_name)}</b></td>
        <td>${badges}</td>
        ${dimKeys.map(k => `<td>${esc(vf.dimensions[k] || "—")}</td>`).join("")}
      </tr>`;
  }).join("");

  document.getElementById("btnNextStep2").disabled = (activeValidCount === 0);
}

function toggleCoreSheet(idx, checked) {
  currentSchema.sheets[idx].enabled = checked;
  rebuildOutputSheetLists();
}

function getMergeBasisOptions(s) {
  const opts = [{ value: "auto", label: "自动识别（默认）" }];
  const t0 = (s.tables || [])[0];
  if (t0 && Array.isArray(t0.columns)) {
    const firstMetric = t0.columns.find(c => c.role === "metric");
    const limitIdx = firstMetric ? firstMetric.col_idx : 999;
    const seen = new Set();
    let added = 0;
    for (const c of t0.columns) {
      if (c.role === "metric" || c.col_idx >= limitIdx) continue;
      const fp = c.full_path || "";
      const leaf = fp.split(" > ").pop().trim();
      if (!fp || seen.has(fp) || ["check", "核对", "校验"].includes(leaf.toLowerCase())) continue;
      seen.add(fp);
      const shortLbl = leaf.length > 14 ? (leaf.slice(0, 14) + "…") : leaf;
      opts.push({ value: "col:" + fp, label: `按「${shortLbl}」列` });
      added++;
      if (added >= 6) break;
    }
  }
  opts.push({ value: "label", label: "按「行标题层级」" });
  opts.push({ value: "coord", label: "按「行列坐标」对齐" });
  opts.push({ value: "list_only", label: "仅生成罗列表（不加总）" });
  return opts;
}

function changeSheetMergeBasis(idx, val) {
  if (!currentSchema || !currentSchema.sheets[idx]) return;
  const s = currentSchema.sheets[idx];
  s.merge_basis = val || "auto";
  toast(`已调整「${s.sheet_name}」合并依据，请点击「重新核对」应用`, 2600);
}

async function exportErrorExcel() {
  if (!validationRes || !validationRes.error_count) return;
  try {
    const res = await api("/api/export_errors", {
      folder_path: validationRes.folder_path,
      error_files: validationRes.error_files,
    });
    toast(`异常清单已导出：${res.saved_path}`, 3500);
    await api("/api/open_path", { path: res.saved_path });
  } catch (e) { toast("导出失败：" + e.message, 4000); }
}

// ==================== 第 2 步：汇总范围设置（双表联动） ====================
function getDimKeys() {
  return Object.keys((validationRes && validationRes.dimension_options) || {});
}

function getMatchedFiles() {
  if (!validationRes) return [];
  return validationRes.valid_files.filter(vf => {
    if (excludedFilePaths.has(vf.file_path)) return false;
    for (const [dimName, selSet] of Object.entries(activeFilters)) {
      if (!selSet || selSet.size === 0) continue;
      const v = vf.dimensions[dimName] || "（未填写）";
      if (!selSet.has(v)) return false;
    }
    return true;
  });
}

function renderStep2() {
  if (!validationRes || validationRes.valid_count === 0) {
    document.getElementById("step2Empty").style.display = "block";
    document.getElementById("step2Body").style.display = "none";
    return;
  }
  document.getElementById("step2Empty").style.display = "none";
  document.getElementById("step2Body").style.display = "block";

  const keys = getDimKeys();
  if (selectedDimIdx >= keys.length) selectedDimIdx = 0;
  const dims = validationRes.dimension_options || {};

  // 左表：全部表头维度
  if (!keys.length) {
    document.getElementById("dimListTbody").innerHTML = `<tr><td colspan="3" class="empty">无可用表头维度</td></tr>`;
    document.getElementById("dimValTbody").innerHTML = `<tr><td colspan="3" class="empty">将直接汇总全部合规底稿</td></tr>`;
  } else {
    document.getElementById("dimListTbody").innerHTML = keys.map((k, idx) => {
      const selCnt = activeFilters[k] ? activeFilters[k].size : 0;
      return `
        <tr class="${idx === selectedDimIdx ? 'row-active' : ''}" style="cursor:pointer;" onclick="selectDim(${idx})">
          <td><b>${esc(k)}</b></td>
          <td class="center mono">${dims[k].length}</td>
          <td>${selCnt > 0 ? `<span class="badge b-blue">已选 ${selCnt} 项</span>` : '<span class="hint">全部</span>'}</td>
        </tr>`;
    }).join("");

    // 右表：当前选中维度的具体选项值
    const curKey = keys[selectedDimIdx];
    const vals = dims[curKey] || [];
    const selSet = activeFilters[curKey] || new Set();
    const cntMap = {};
    validationRes.valid_files.forEach(vf => {
      const v = vf.dimensions[curKey] || "（未填写）";
      cntMap[v] = (cntMap[v] || 0) + 1;
    });

    document.getElementById("dimValBoxTitle").textContent = `汇总详细：${curKey}（${vals.length} 项）`;
    document.getElementById("dimValTbody").innerHTML = vals.map((v, vIdx) => `
      <tr style="cursor:pointer;" onclick="toggleDimValByIdx(${selectedDimIdx}, ${vIdx})">
        <td class="center"><input type="checkbox" ${selSet.has(v) ? 'checked' : ''} onclick="event.stopPropagation(); toggleDimValByIdx(${selectedDimIdx}, ${vIdx});" /></td>
        <td>${esc(v)}</td>
        <td class="num">${cntMap[v] || 0} 份</td>
      </tr>`).join("");
  }

  // 底部命中底稿清单
  const matched = getMatchedFiles();
  document.getElementById("scopeHitBadge").textContent = `共 ${matched.length} / ${validationRes.valid_count} 份`;
  const condTexts = Object.entries(activeFilters)
    .filter(([, s]) => s && s.size > 0)
    .map(([k, s]) => `【${k}】为「${Array.from(s).join("、")}」`);
  document.getElementById("activeFilterSummary").textContent = condTexts.length
    ? `将筛选出 ${condTexts.join(" 且 ")} 的进行汇总`
    : `未设置筛选条件，将对全部 ${validationRes.valid_count} 份底稿进行汇总`;

  const showCols = keys.slice(0, 6);
  document.getElementById("scopeThead").innerHTML = `<tr><th class="center" style="width:46px;">序号</th><th>底稿文件名</th>${showCols.map(k => `<th>${esc(k)}</th>`).join("")}</tr>`;
  document.getElementById("scopeTbody").innerHTML = matched.map((m, i) => `
    <tr>
      <td class="center mono">${i + 1}</td>
      <td><b>${esc(m.file_name)}</b></td>
      ${showCols.map(k => `<td>${esc(m.dimensions[k] || "—")}</td>`).join("")}
    </tr>`).join("");
  markDone(2);
}

function selectDim(idx) { selectedDimIdx = idx; renderStep2(); }

function toggleDimValByIdx(dimIdx, valIdx) {
  const keys = getDimKeys();
  const dimName = keys[dimIdx];
  const val = (validationRes.dimension_options[dimName] || [])[valIdx];
  if (!dimName || val === undefined) return;
  if (!activeFilters[dimName]) activeFilters[dimName] = new Set();
  if (activeFilters[dimName].has(val)) activeFilters[dimName].delete(val);
  else activeFilters[dimName].add(val);
  renderStep2();
}

function selectAllCurDim(flag) {
  const keys = getDimKeys();
  const dimName = keys[selectedDimIdx];
  if (!dimName) return;
  const vals = validationRes.dimension_options[dimName] || [];
  activeFilters[dimName] = flag ? new Set(vals) : new Set();
  renderStep2();
}

function clearAllFilters() { activeFilters = {}; renderStep2(); }

// ==================== 第 3 步：汇总/详细双 Sheet 列表 + 二维实时预览与转置 ====================
function renderStep3() {
  if (!validationRes || !currentSchema || validationRes.valid_count === 0) {
    document.getElementById("step3Empty").style.display = "block";
    document.getElementById("step3Body").style.display = "none";
    return;
  }
  document.getElementById("step3Empty").style.display = "none";
  document.getElementById("step3Body").style.display = "block";

  renderSheetControlTables();
  renderActivePreview();

  // 拆分维度下拉
  const dims = validationRes.dimension_options || {};
  const splitSel = document.getElementById("splitByDimSelect");
  const prevSplit = splitSel.value;
  splitSel.innerHTML = '<option value="">不拆分</option>' +
    Object.keys(dims).map(k => `<option value="${esc(k)}">按「${esc(k)}」拆分（${dims[k].length} 组）</option>`).join("");
  if (prevSplit) splitSel.value = prevSplit;

  const sCnt = summarySheetList.filter(x => x.enabled).length;
  const dCnt = detailSheetList.filter(x => x.enabled).length;
  document.getElementById("exportSummaryHint").textContent =
    `汇总 ${sCnt} 张 | 详细 ${dCnt} 张 | 底稿 ${getMatchedFiles().length} 份`;
}

function buildInterleavedTabs() {
  // 汇总与详细放到一起：每张汇总表后面紧跟对应的详细表
  const tabs = [];
  const usedDetailIdx = new Set();

  summarySheetList.forEach((sItem, sIdx) => {
    tabs.push({ group: "summary", idx: sIdx, item: sItem });
    // 查找紧随其后的对应详细表
    let matchDIdx = -1;
    if (sItem.isKv) {
      matchDIdx = detailSheetList.findIndex(d => d.kind === "project_list");
    } else {
      matchDIdx = detailSheetList.findIndex(d => d.kind === "sheet" && d.key === sItem.key);
    }
    if (matchDIdx >= 0 && !usedDetailIdx.has(matchDIdx)) {
      usedDetailIdx.add(matchDIdx);
      tabs.push({ group: "detail", idx: matchDIdx, item: detailSheetList[matchDIdx] });
    }
  });

  // 追加未配对的详细表（如 详细-项目清单 若无基础信息汇总表、以及 详细-全指标总表）
  detailSheetList.forEach((dItem, dIdx) => {
    if (!usedDetailIdx.has(dIdx)) {
      tabs.push({ group: "detail", idx: dIdx, item: dItem });
    }
  });
  return tabs;
}

function renderSheetControlTables() {
  const tabs = buildInterleavedTabs();
  if (!activePreview && tabs.length) {
    const firstNonKv = tabs.find(t => !(t.group === "summary" && t.item.isKv)) || tabs[0];
    activePreview = { group: firstNonKv.group, idx: firstNonKv.idx };
  }

  const dgMap = (validationRes && validationRes.downgraded_sheets) || {};
  const container = document.getElementById("excelTabsContainer");
  container.innerHTML = tabs.map(t => {
    const isAct = activePreview && activePreview.group === t.group && activePreview.idx === t.idx;
    const isDet = t.group === "detail";
    const isDg = !isDet && (!!dgMap[t.item.key] || (t.item.sheetIdx >= 0 && currentSchema.sheets[t.item.sheetIdx]?.sheet_type === "ledger"));
    const dotCls = isDet ? "kind-det" : (isDg ? "kind-dg" : "kind-sum");
    const dotTxt = isDet ? "详" : (isDg ? "罗" : "汇");
    return `
      <div class="excel-tab ${isDet ? 'tab-detail' : 'tab-summary'} ${isAct ? 'active' : ''} ${!t.item.enabled ? 'off' : ''}"
           onclick="openSheetPreview('${t.group}', ${t.idx})"
           title="${esc(t.item.label)}${isDg ? '（降级/仅罗列）' : ''}">
        <input type="checkbox" ${t.item.enabled ? 'checked' : ''}
               onclick="event.stopPropagation(); toggleSheetOut('${t.group}', ${t.idx}, this.checked);"
               title="勾选是否导出此 Sheet" />
        <span class="kind-dot ${dotCls}">${dotTxt}</span>
        <span class="tab-name">${esc(t.item.label)}</span>
        ${t.item.transposed ? '<span class="tr-mark">转</span>' : ''}
      </div>`;
  }).join("");
}

function scrollSheetTabs(dx) {
  const el = document.getElementById("excelTabsContainer");
  if (el) el.scrollBy({ left: dx, behavior: "smooth" });
}

function batchEnableAllTabs(flag) {
  summarySheetList.forEach(x => { x.enabled = flag; });
  detailSheetList.forEach(x => { x.enabled = flag; });
  renderStep3();
}

function toggleSheetOut(group, idx, checked) {
  const list = group === "summary" ? summarySheetList : detailSheetList;
  list[idx].enabled = checked;
  renderStep3();
}

function batchEnableSheets(group, flag) {
  const list = group === "summary" ? summarySheetList : detailSheetList;
  list.forEach(x => { x.enabled = flag; });
  renderStep3();
}

function openSheetPreview(group, idx) {
  activePreview = { group, idx };
  searchRowKeyword = "";
  renderStep3();
}

function toggleCurrentTranspose() {
  if (!activePreview) return;
  const list = activePreview.group === "summary" ? summarySheetList : detailSheetList;
  const item = list[activePreview.idx];
  item.transposed = !item.transposed;
  renderStep3();
}

function isRateName(txt) {
  return ["股比","税率","计提比例","占收比","利润率","收缴率","追缴率","综合收费率","同比%","同比增幅","增长率","现金系数","占比","比例"].some(k => txt.includes(k));
}

function renderActivePreview() {
  if (!activePreview) return;
  const isSummary = activePreview.group === "summary";
  const item = (isSummary ? summarySheetList : detailSheetList)[activePreview.idx];
  if (!item) return;

  const kb = document.getElementById("pvKindBadge");
  kb.textContent = isSummary ? "汇总" : "详细";
  kb.className = "badge " + (isSummary ? "b-green" : "b-blue");
  document.getElementById("pvSheetTitle").textContent = item.label;

  const actionsEl = document.getElementById("pvTopActions");
  const contentEl = document.getElementById("pvContentArea");

  let actHtml = `
    <label style="cursor:pointer; margin-right:6px;">
      <input type="checkbox" ${item.enabled ? 'checked' : ''} onchange="toggleSheetOut('${activePreview.group}', ${activePreview.idx}, this.checked)" />
      输出此表
    </label>
  `;
  if (!(isSummary && item.isKv)) {
    actHtml += `
      <button class="btn ${item.transposed ? 'btn-active' : 'btn-primary'} btn-xs" onclick="toggleCurrentTranspose()">
        ${item.transposed ? "取消转置" : "转置"}
      </button>
    `;
  }
  actionsEl.innerHTML = actHtml;

  // 情况 1：汇总 Sheet - 基础信息表单
  if (isSummary && item.isKv) {
    const s = currentSchema.sheets[item.sheetIdx];
    const fields = (s.kv_fields || []).filter(f => !f.is_custom_blank);
    document.getElementById("pvSheetStats").textContent = `${fields.length} 个字段`;
    contentEl.innerHTML = `
      <div class="tbl-wrap" style="max-height:380px;">
        <table class="grid">
          <thead><tr><th style="width:180px;">分组</th><th style="width:200px;">字段</th><th class="center" style="width:76px;">位置</th><th>汇总规则</th></tr></thead>
          <tbody>
            ${fields.map(f => `
              <tr>
                <td class="hint">${esc(f.section)}</td>
                <td><b>${esc(f.label)}</b></td>
                <td class="center mono">${esc(f.value_coord)}</td>
                <td class="hint">${f.label.includes("项目/门店名称") ? "汇总名称" : "自动合并"}</td>
              </tr>`).join("")}
          </tbody>
        </table>
      </div>`;
    return;
  }

  // 情况 2：汇总 Sheet - 矩阵/多子表/罗列表
  if (isSummary) {
    const s = currentSchema.sheets[item.sheetIdx];
    const dgInfo = (validationRes && validationRes.downgraded_sheets && validationRes.downgraded_sheets[s.sheet_name]) || null;
    const isLedgerOrDg = (s.sheet_type === "ledger") || !!dgInfo;
    if (isLedgerOrDg) {
      kb.textContent = "罗列表";
      kb.className = "badge b-amber";
    }
    const totalCols = s.tables.reduce((a, t) => a + t.columns.filter(c => c.selected).length, 0);
    const totalRows = s.tables.reduce((a, t) => a + t.rows.filter(r => r.selected).length, 0);
    document.getElementById("pvSheetStats").textContent = isLedgerOrDg
      ? `仅生成罗列表 | ${totalCols} 列`
      : `${item.transposed ? "转置" : "常规"} | ${totalRows} 行 × ${totalCols} 列`;
    const dgBanner = isLedgerOrDg
      ? `<div class="dg-banner">说明：${esc((dgInfo && dgInfo.reason) || "由于明细中行数不一致，无法生成加总表，只能生成罗列表")}${dgInfo && dgInfo.detail ? "（" + esc(dgInfo.detail) + "）" : ""}</div>`
      : "";
    contentEl.innerHTML = dgBanner + renderSourceMatrixHtml(item.sheetIdx, item.transposed);
    return;
  }

  // 情况 3：详细 Sheet - 项目清单
  if (item.kind === "project_list") {
    const matched = getMatchedFiles();
    const kvSheet = getKvSheet();
    const allFields = kvSheet ? kvSheet.kv_fields.filter(f => !f.is_custom_blank).map(f => f.label) : [];
    document.getElementById("pvSheetStats").textContent = `${item.transposed ? "转置" : "常规"} | ${matched.length} 份`;

    if (!item.transposed) {
      contentEl.innerHTML = `
        <div class="matrix-wrap">
          <table class="matrix">
            <thead><tr><th class="sticky-col-0">序号</th>${allFields.map(f => `<th>${esc(f)}</th>`).join("")}</tr></thead>
            <tbody>
              ${matched.map((m, i) => `<tr><td class="sticky-col-0 center mono">${i+1}</td>${allFields.map(f => `<td>${esc(m.dimensions[f] || "—")}</td>`).join("")}</tr>`).join("")}
            </tbody>
          </table>
        </div>`;
    } else {
      contentEl.innerHTML = `
        <div class="matrix-wrap">
          <table class="matrix">
            <thead><tr><th class="sticky-col-0" style="min-width:160px;">基础信息字段</th>${matched.map(m => `<th>${esc(getProjDisplayName(m))}</th>`).join("")}</tr></thead>
            <tbody>
              ${allFields.map(f => `
                <tr>
                  <td class="sticky-col-0"><b>${esc(f)}</b></td>
                  ${matched.map(m => `<td>${esc(m.dimensions[f] || "—")}</td>`).join("")}
                </tr>`).join("")}
            </tbody>
          </table>
        </div>`;
    }
    return;
  }

  // 情况 4：详细 Sheet - 单表详细列示 或 全指标总表
  renderDetailSheetWorkspace(item, contentEl);
}

function getProjDisplayName(m) {
  if (primaryIdField && m.dimensions && m.dimensions[primaryIdField]) return m.dimensions[primaryIdField];
  return m.file_name.replace(/\.xlsx$/i, "");
}

// ---------- 二维矩阵打勾表格渲染器（支持常规与实时转置！） ----------
function renderSourceMatrixHtml(sheetIdx, transposed) {
  const s = currentSchema.sheets[sheetIdx];
  const kw = searchRowKeyword.trim().toLowerCase();

  let html = `
    <div class="bar" style="justify-content:space-between; margin-bottom:10px;">
      <div class="bar">
        <input type="text" value="${esc(searchRowKeyword)}" placeholder="搜索科目或编号" style="width:200px;"
               oninput="searchRowKeyword=this.value; renderActivePreview();" />
        <button class="btn btn-xs" onclick="matrixBatchCol(${sheetIdx}, '2027total')">27年合计列</button>
        <button class="btn btn-xs" onclick="matrixBatchCol(${sheetIdx}, 'all')">全选列</button>
        <button class="btn btn-xs" onclick="matrixBatchCol(${sheetIdx}, 'none')">清空列</button>
        <span style="color:#cbd5e1;">|</span>
        <button class="btn btn-xs" onclick="matrixBatchRow(${sheetIdx}, 'core')">核心科目</button>
        <button class="btn btn-xs" onclick="matrixBatchRow(${sheetIdx}, 'all')">全选行</button>
        <button class="btn btn-xs" onclick="matrixBatchRow(${sheetIdx}, 'none')">清空行</button>
      </div>
      <div class="bar hint">
        <span class="badge b-blue">已选</span>
        <span class="badge b-amber">公式</span>
        <span class="badge b-green">迷你图</span>
      </div>
    </div>
  `;

  s.tables.forEach((t, tIdx) => {
    const displayCols = t.columns.map((c, idx) => ({c, idx})).filter(x => x.c.role === "metric" || x.c.full_path.includes("趋势"));
    const displayRows = t.rows.map((r, idx) => ({r, idx})).filter(x => {
      if (x.r.is_section_only) return false;
      if (!kw) return true;
      return (x.r.code + " " + x.r.full_path).toLowerCase().includes(kw);
    });

    html += `
      <div style="margin-bottom:14px;">
        <div class="bar" style="justify-content:space-between; margin-bottom:6px;">
          <div class="bar">
            ${s.tables.length > 1 ? `<b>子表 ${tIdx+1}：${esc(t.title)}</b>` : `<b>${esc(s.sheet_name)}</b>`}
            <span class="badge b-gray">表头 第${t.header_start_row}~${t.header_end_row}行</span>
          </div>
          <details>
            <summary>表头行号微调</summary>
            <div class="bar" style="margin-top:6px; background:#f8fafc; padding:6px 8px; border:1px solid var(--border);">
              表头起 <input type="number" id="m_hs_${tIdx}" value="${t.header_start_row}" style="width:58px;" />
              表头止 <input type="number" id="m_he_${tIdx}" value="${t.header_end_row}" style="width:58px;" />
              数据起 <input type="number" id="m_ds_${tIdx}" value="${t.data_start_row}" style="width:58px;" />
              数据止 <input type="number" id="m_de_${tIdx}" value="${t.data_end_row}" style="width:58px;" />
              <button class="btn btn-primary btn-xs" onclick="redetectMatrix(${sheetIdx}, ${tIdx})">重新识别</button>
            </div>
          </details>
        </div>
        <div class="matrix-wrap">
    `;

    if (!transposed) {
      // 还原原始底稿多级合并表头：名字在上面（按原始 colspan/rowspan 合并），列号与勾选框在最下面一行
      const normLevels = displayCols.map(({c}) => (c.levels && c.levels.length) ? c.levels : [c.full_path]);
      const maxDepth = Math.max(1, ...normLevels.map(lv => lv.length));
      const totalHdrRows = maxDepth + 1;

      html += `<table class="matrix"><thead>`;

      for (let d = 0; d < maxDepth; d++) {
        const topPx = d * 27;
        html += `<tr class="hdr-lvl">`;
        if (d === 0) {
          html += `
            <th rowspan="${totalHdrRows}" class="sticky-col-0 center" style="top:0;">选</th>
            <th rowspan="${totalHdrRows}" class="sticky-col-1" style="top:0;">科目序号</th>
            <th rowspan="${totalHdrRows}" class="sticky-col-2" style="top:0;">行标题（科目）</th>
          `;
        }
        let j = 0;
        while (j < displayCols.length) {
          const lvs = normLevels[j];
          // 单级/浅级标题在更高层已用 rowspan 占满，本层跳过
          if (d >= lvs.length) { j++; continue; }
          const text = lvs[d];
          const isLeaf = (d === lvs.length - 1);
          const rowSpan = isLeaf ? (maxDepth - d) : 1;

          // 向右合并相同父路径且同名的分组单元格
          let colSpan = 1;
          if (!isLeaf) {
            const parentKey = lvs.slice(0, d + 1).join("||");
            while (
              j + colSpan < displayCols.length &&
              normLevels[j + colSpan].length > d + 1 &&
              normLevels[j + colSpan].slice(0, d + 1).join("||") === parentKey
            ) {
              colSpan++;
            }
          }
          // 若分组内所有列都未选，淡灰显示
          let anySelected = false;
          for (let k = j; k < j + colSpan; k++) {
            if (displayCols[k].c.selected || displayCols[k].c.full_path.includes("趋势")) {
              anySelected = true; break;
            }
          }
          html += `<th colspan="${colSpan}" rowspan="${rowSpan}" class="${!anySelected ? 'col-off' : ''}" style="top:${topPx}px;" title="${esc(displayCols[j].c.full_path)}">${esc(text)}</th>`;
          j += colSpan;
        }
        html += `</tr>`;
      }

      // 最下面一行表头：勾选框 + Excel 列号（D, E, F...）
      html += `<tr class="hdr-col-let">`;
      displayCols.forEach(({c, idx}) => {
        const isSpark = c.full_path.includes("趋势");
        html += `<th class="${!c.selected && !isSpark ? 'col-off' : ''}" style="top:${maxDepth * 27}px;" title="${esc(c.full_path)}">
          ${isSpark
            ? `<span class="badge b-green">图</span> ${c.col_letter}`
            : `<label style="cursor:pointer; display:inline-flex; align-items:center; gap:3px;">
                 <input type="checkbox" ${c.selected ? 'checked' : ''} onchange="toggleMatrixCol(${sheetIdx}, ${tIdx}, ${idx}, this.checked)" />
                 <span>${c.col_letter}</span>
               </label>`
          }
        </th>`;
      });
      html += `</tr></thead><tbody>`;

      displayRows.forEach(({r, idx}) => {
        const rIsRate = isRateName(r.full_path);
        html += `<tr class="${!r.selected ? 'row-off' : ''}">
          <td class="sticky-col-0 center"><input type="checkbox" ${r.selected ? 'checked' : ''} onchange="toggleMatrixRow(${sheetIdx}, ${tIdx}, ${idx}, this.checked)" /></td>
          <td class="sticky-col-1 mono">${esc(r.code || "—")}</td>
          <td class="sticky-col-2" title="${esc(r.full_path)}">${esc(r.full_path)}</td>
          ${displayCols.map(({c}) => {
            if (c.full_path.includes("趋势")) return `<td class="cell-spark">保留迷你图</td>`;
            if (r.selected && c.selected) {
              if (rIsRate || isRateName(c.full_path)) return `<td class="cell-rate">公式重算</td>`;
              return `<td class="cell-on">已选</td>`;
            }
            return `<td class="cell-off">-</td>`;
          }).join("")}
        </tr>`;
      });
      html += `</tbody></table>`;
    } else {
      // 转置二维矩阵：顶部第 1 行=科目名称，第 2 行=勾选框+科目序号；左侧=原列标题
      html += `<table class="matrix"><thead>
        <tr class="hdr-lvl">
          <th rowspan="2" class="sticky-col-0 center" style="top:0;">选</th>
          <th rowspan="2" class="sticky-col-1" style="top:0;">列号</th>
          <th rowspan="2" class="sticky-col-2" style="top:0;">原列标题（转置为行）</th>
          ${displayRows.map(({r}) => `
            <th class="${!r.selected ? 'col-off' : ''}" style="top:0;" title="${esc(r.full_path)}">
              ${esc(r.full_path.length > 16 ? r.full_path.slice(0, 15) + "…" : r.full_path)}
            </th>`).join("")}
        </tr>
        <tr class="hdr-col-let">
          ${displayRows.map(({r, idx}) => `
            <th class="${!r.selected ? 'col-off' : ''}" style="top:27px;" title="${esc(r.full_path)}">
              <label style="cursor:pointer; display:inline-flex; align-items:center; gap:3px;">
                <input type="checkbox" ${r.selected ? 'checked' : ''} onchange="toggleMatrixRow(${sheetIdx}, ${tIdx}, ${idx}, this.checked)" />
                <span>${esc(r.code || ("R" + r.row_idx))}</span>
              </label>
            </th>`).join("")}
        </tr>
      </thead><tbody>`;

      displayCols.forEach(({c, idx}) => {
        const isSpark = c.full_path.includes("趋势");
        const cIsRate = isRateName(c.full_path);
        html += `<tr class="${!c.selected && !isSpark ? 'row-off' : ''}">
          <td class="sticky-col-0 center">${isSpark ? '<span class="badge b-green">图</span>' : `<input type="checkbox" ${c.selected ? 'checked' : ''} onchange="toggleMatrixCol(${sheetIdx}, ${tIdx}, ${idx}, this.checked)" />`}</td>
          <td class="sticky-col-1 mono center">${c.col_letter}</td>
          <td class="sticky-col-2" title="${esc(c.full_path)}">${esc(c.full_path)}</td>
          ${displayRows.map(({r}) => {
            if (isSpark) return `<td class="cell-spark">迷你图</td>`;
            if (r.selected && c.selected) {
              if (cIsRate || isRateName(r.full_path)) return `<td class="cell-rate">公式重算</td>`;
              return `<td class="cell-on">已选</td>`;
            }
            return `<td class="cell-off">-</td>`;
          }).join("")}
        </tr>`;
      });
      html += `</tbody></table>`;
    }

    html += `</div></div>`;
  });

  return html;
}

function toggleMatrixCol(sIdx, tIdx, cIdx, checked) {
  currentSchema.sheets[sIdx].tables[tIdx].columns[cIdx].selected = checked;
  detailPreviewCache = {};
  renderActivePreview();
}

function toggleMatrixRow(sIdx, tIdx, rIdx, checked) {
  currentSchema.sheets[sIdx].tables[tIdx].rows[rIdx].selected = checked;
  detailPreviewCache = {};
  renderActivePreview();
}

function matrixBatchCol(sIdx, mode) {
  currentSchema.sheets[sIdx].tables.forEach(t => {
    t.columns.forEach(c => {
      if (c.role !== "metric") { c.selected = false; return; }
      if (mode === "all") c.selected = true;
      else if (mode === "none") c.selected = false;
      else if (mode === "2027total") {
        c.selected = c.full_path.includes("预算合计") || c.full_path.includes("27年预算 > 金额") || c.full_path.includes("年度合计") || c.full_path === "2027年";
      }
    });
  });
  detailPreviewCache = {};
  renderActivePreview();
}

function matrixBatchRow(sIdx, mode) {
  currentSchema.sheets[sIdx].tables.forEach(t => {
    t.rows.forEach(r => {
      if (mode === "none") r.selected = false;
      else if (mode === "all") r.selected = !r.is_placeholder && !r.is_section_only;
      else if (mode === "core") {
        const isL3 = r.code && r.code.split("-").length >= 3;
        r.selected = !r.is_placeholder && !r.is_section_only && !isL3;
      }
    });
  });
  detailPreviewCache = {};
  renderActivePreview();
}

async function redetectMatrix(sIdx, tIdx) {
  const s = currentSchema.sheets[sIdx];
  const t = s.tables[tIdx];
  try {
    const nt = await api("/api/redetect_table", {
      file_path: currentSchema.file_path,
      sheet_name: s.sheet_name,
      table_id: t.table_id,
      title: t.title,
      header_start: parseInt(document.getElementById(`m_hs_${tIdx}`).value, 10),
      header_end: parseInt(document.getElementById(`m_he_${tIdx}`).value, 10),
      data_start: parseInt(document.getElementById(`m_ds_${tIdx}`).value, 10),
      data_end: parseInt(document.getElementById(`m_de_${tIdx}`).value, 10),
    });
    nt.enabled = true;
    nt.rows.forEach(r => { r.standard_name = r.full_path; });
    s.tables[tIdx] = nt;
    renderActivePreview();
    toast("已按新行号重新识别");
  } catch (e) { toast("重新识别失败：" + e.message, 4000); }
}

// ---------- 详细 Sheet 实时预览工作区（不汇总，按单位/项目向下新增堆叠列示） ----------
let detailPreviewCache = {}; // {cacheKey: {values: {file_path: {"sheet||tid||rk||cp": formatted}}}}

async function loadRealDetailPreview(item, force = false) {
  const matched = getMatchedFiles();
  if (!matched.length) return;
  const sName = item.kind === "sheet" ? currentSchema.sheets[item.sheetIdx].sheet_name : null;
  const cacheKey = `${sName || "__WIDE__"}__${matched.slice(0, 15).map(m => m.file_path).join("|")}`;
  if (!force && detailPreviewCache[cacheKey]) return;

  try {
    if (force) toast("正在读取实时预览数据...", 4000);
    const data = await api("/api/preview_detail", {
      profile: buildProfilePayload(),
      matched_files: matched.slice(0, 15),
      sheet_name: sName,
    });
    detailPreviewCache[cacheKey] = data;
    renderActivePreview();
    if (force) toast("已刷新实时预览数据");
  } catch (e) {
    if (force) toast("预览取数失败：" + e.message, 4000);
  }
}

function switchDetailView(mode) {
  detailViewMode = mode;
  if (mode === "preview" && activePreview && activePreview.group === "detail") {
    const item = detailSheetList[activePreview.idx];
    renderActivePreview();
    if (item && (item.kind === "sheet" || item.kind === "wide")) {
      loadRealDetailPreview(item, true);
    }
  } else {
    renderActivePreview();
  }
}

function renderDetailSheetWorkspace(item, contentEl) {
  const kvSheet = getKvSheet();
  const allKvLabels = kvSheet ? kvSheet.kv_fields.filter(f => !f.is_custom_blank).map(f => f.label) : [];
  const matched = getMatchedFiles();
  const orderedDims = primaryIdField
    ? [primaryIdField, ...Array.from(detailSelectedDims).filter(x => x !== primaryIdField)]
    : Array.from(detailSelectedDims);

  let topBar = `
    <div class="bar" style="justify-content:space-between; margin-bottom:10px; padding-bottom:8px; border-bottom:1px solid var(--border-light);">
      <div class="bar">
        <span style="font-weight:600;">项目标识：</span>
        <select id="pvPrimaryIdSel" onchange="setPrimaryIdField(this.value)">
          ${allKvLabels.length
            ? allKvLabels.map(l => `<option value="${esc(l)}" ${l === primaryIdField ? 'selected' : ''}>${esc(l)}</option>`).join("")
            : '<option value="">文件名</option>'}
        </select>
        <details style="margin-left:8px;">
          <summary>附带表头（${detailSelectedDims.size}）</summary>
          <div class="tbl-wrap" style="margin-top:6px; max-height:180px; width:340px;">
            <table class="grid">
              <thead><tr><th class="center" style="width:40px;">选</th><th>表头字段</th></tr></thead>
              <tbody>
                ${allKvLabels.map((l, i) => `
                  <tr>
                    <td class="center"><input type="checkbox" ${detailSelectedDims.has(l) ? 'checked' : ''} onchange="toggleDetailDimByIdx(${i}, this.checked)" /></td>
                    <td>${esc(l)}</td>
                  </tr>`).join("")}
              </tbody>
            </table>
          </div>
        </details>
        <label style="margin-left:10px; cursor:pointer; display:inline-flex; align-items:center; gap:4px;" title="勾选后将自动隐藏全部列均为 0 或空白的行">
          <input type="checkbox" ${skipEmptyDetailRows ? 'checked' : ''} onchange="setSkipEmptyDetail(this.checked)" />
          <span>跳过全空/全0行</span>
        </label>
      </div>
      ${item.kind === "sheet" ? `
        <div class="bar">
          <button class="btn btn-xs ${detailViewMode === 'preview' ? 'btn-active' : ''}" onclick="switchDetailView('preview')">效果预览</button>
          <button class="btn btn-xs ${detailViewMode === 'matrix' ? 'btn-active' : ''}" onclick="switchDetailView('matrix')">行列勾选</button>
        </div>` : `
        <div class="bar">
          <button class="btn btn-xs btn-primary" onclick="switchDetailView('preview')">刷新效果预览</button>
        </div>`}
    </div>
  `;

  if (item.kind === "sheet" && detailViewMode === "matrix") {
    const s = currentSchema.sheets[item.sheetIdx];
    const rowCnt = s.tables.reduce((acc, t) => acc + (t.enabled ? t.rows.filter(r => r.selected && !r.is_section_only).length : 0), 0);
    const colCnt = s.tables.reduce((acc, t) => acc + (t.enabled ? t.columns.filter(c => c.selected && c.role === "metric" && !c.full_path.includes("趋势")).length : 0), 0);
    document.getElementById("pvSheetStats").textContent =
      `行列勾选 | ${item.transposed ? "转置" : "常规"} | 已选 ${rowCnt} 科目 × ${colCnt} 列`;
    contentEl.innerHTML = topBar + renderSourceMatrixHtml(item.sheetIdx, item.transposed);
    return;
  }

  // 自动拉取真实数值预览缓存
  const sName = item.kind === "sheet" ? currentSchema.sheets[item.sheetIdx].sheet_name : null;
  const cacheKey = `${sName || "__WIDE__"}__${matched.slice(0, 15).map(m => m.file_path).join("|")}`;
  const pvData = detailPreviewCache[cacheKey];
  if (!pvData && matched.length > 0) {
    setTimeout(() => loadRealDetailPreview(item, false), 10);
  }
  const getVal = (filePath, sname, tid, rKey, cPath) => {
    if (!pvData || !pvData.values) return "…";
    const map = pvData.values[filePath];
    if (!map) return "";
    const v = map[`${sname}||${tid}||${rKey}||${cPath}`];
    return v === undefined ? "" : v;
  };
  const isNonZeroPreviewVal = (v) => {
    if (v === "…" || v === undefined || v === null) return false;
    const s = String(v).trim();
    if (!s || s === "/" || s === "-") return false;
    const num = parseFloat(s.replace(/[,%]/g, ""));
    if (!Number.isNaN(num)) return Math.abs(num) > 1e-9;
    return true;
  };

  // ==================== 情况 A：全指标总表（长表不汇总向下堆叠） ====================
  if (item.kind === "wide") {
    const targetSheets = currentSchema.sheets.filter(s => s.enabled && s.sheet_type !== "kv_form" && (s.tables || []).length > 0);
    let totalCount = 0;
    const previewRows = [];
    const MAX_WIDE_ROWS = 200;

    matched.forEach((m, pIdx) => {
      targetSheets.forEach(s => {
        const shortS = s.sheet_name.replace(/【.*?】/g, "").trim();
        s.tables.filter(t => t.enabled).forEach(t => {
          const selCols = t.columns.filter(c => c.selected && c.role === "metric" && !c.full_path.includes("趋势"));
          const selRows = t.rows.filter(r => r.selected && !r.is_section_only);
          totalCount += selRows.length * selCols.length;
          if (previewRows.length < MAX_WIDE_ROWS) {
            selRows.forEach(r => {
              const rk = r.code || r.row_key;
              selCols.forEach(c => {
                if (previewRows.length < MAX_WIDE_ROWS) {
                  previewRows.push({ m, pIdx, sname: s.sheet_name, shortS, t, r, rk, c });
                }
              });
            });
          }
        });
      });
    });

    document.getElementById("pvSheetStats").textContent =
      `不汇总向下堆叠 | ${matched.length} 份底稿 | 共 ${totalCount} 条明细`;

    if (!totalCount) {
      contentEl.innerHTML = topBar + `<div class="empty">当前尚未勾选任何科目或数据列。</div>`;
      return;
    }

    let tblHtml = `<div class="matrix-wrap"><table class="matrix"><thead><tr>
      ${orderedDims.map(d => `<th>${esc(d)}</th>`).join("")}
      <th>工作表</th><th>子表</th><th>科目序号</th><th>科目</th><th>列标题（口径）</th><th style="text-align:right;">数值</th>
    </tr></thead><tbody>`;

    let lastProj = -1;
    previewRows.forEach(row => {
      const isNewProj = (lastProj !== -1 && row.pIdx !== lastProj);
      lastProj = row.pIdx;
      const bgStyle = row.pIdx % 2 === 1 ? "background:#f8fafc;" : "";
      const sepStyle = isNewProj ? "border-top:2px solid #94a3b8;" : "";
      const val = getVal(row.m.file_path, row.sname, row.t.table_id, row.rk, row.c.full_path);
      tblHtml += `<tr style="${bgStyle}">
        ${orderedDims.map(d => `<td style="${sepStyle}">${esc(row.m.dimensions[d] || "—")}</td>`).join("")}
        <td style="${sepStyle}">${esc(row.shortS)}</td>
        <td style="${sepStyle}">${esc(row.t.title)}</td>
        <td class="mono" style="${sepStyle}">${esc(row.r.code || "—")}</td>
        <td style="${sepStyle}">${esc(row.r.full_path)}</td>
        <td style="${sepStyle}">${esc(row.c.full_path)}</td>
        <td class="mono" style="text-align:right; ${sepStyle}">${esc(val)}</td>
      </tr>`;
    });
    tblHtml += `</tbody></table></div>`;
    const tip = totalCount > previewRows.length
      ? `<div class="hint" style="margin-top:6px;">预览展示前 ${previewRows.length} 条（共 ${totalCount} 条明细记录，导出 Excel 时完整输出）。</div>` : "";
    contentEl.innerHTML = topBar + tblHtml + tip;
    return;
  }

  // ==================== 情况 B：单表详细列示（不汇总，按底稿向下堆叠） ====================
  const s = currentSchema.sheets[item.sheetIdx];
  const enabledTables = s.tables.filter(t => t.enabled);
  const multiT = enabledTables.length > 1;

  // 收集选中列（保留原表多级表头结构，去重并集）
  const unionCols = [];
  const seenCPath = new Set();
  let hasAnyCode = false;
  let totalSelRowsPerProj = 0;
  enabledTables.forEach(t => {
    t.rows.forEach(r => {
      if (r.selected && !r.is_section_only) {
        totalSelRowsPerProj++;
        if (r.code) hasAnyCode = true;
      }
    });
    t.columns.forEach(c => {
      if (c.selected && c.role === "metric" && !c.full_path.includes("趋势")) {
        if (!seenCPath.has(c.full_path)) {
          seenCPath.add(c.full_path);
          unionCols.push(c);
        }
      }
    });
  });

  if (!unionCols.length || !totalSelRowsPerProj) {
    document.getElementById("pvSheetStats").textContent = `${item.transposed ? "转置" : "常规"} | 尚未勾选行列`;
    contentEl.innerHTML = topBar + `<div class="empty">当前工作表尚未勾选任何行标题或列标题，请点击右上角「行列勾选」进行勾选。</div>`;
    return;
  }

  const MAX_PREVIEW_ROWS = 240;

  if (!item.transposed) {
    // ---- 常规向下堆叠：保留原表多级合并表头，单位/项目数据不汇总依次往下新增列示 ----
    const totalOutRows = matched.length * totalSelRowsPerProj;
    document.getElementById("pvSheetStats").textContent =
      `常规（不汇总向下堆叠） | ${matched.length} 份底稿 × ${totalSelRowsPerProj} 科目 = ${totalOutRows} 行 × ${unionCols.length} 列`;

    const leftHeaders = [...orderedDims];
    if (multiT) leftHeaders.push("子表");
    if (hasAnyCode) leftHeaders.push("科目序号");
    leftHeaders.push("科目");

    const normLevels = unionCols.map(c => {
      if (c.levels && c.levels.length) return c.levels;
      return c.full_path.split(" > ").map(x => x.trim()).filter(Boolean);
    });
    const maxDepth = Math.max(1, ...normLevels.map(lv => lv.length));

    let tblHtml = `<div class="matrix-wrap"><table class="matrix"><thead>`;
    for (let d = 0; d < maxDepth; d++) {
      const topPx = d * 27;
      tblHtml += `<tr class="hdr-lvl">`;
      if (d === 0) {
        leftHeaders.forEach((lh, li) => {
          const stickyCls = li === 0 ? "sticky-col-0" : "";
          tblHtml += `<th rowspan="${maxDepth}" class="${stickyCls}" style="top:0; min-width:${lh === '科目' ? '180px' : '96px'};">${esc(lh)}</th>`;
        });
      }
      let j = 0;
      while (j < unionCols.length) {
        const lvs = normLevels[j];
        if (d >= lvs.length) { j++; continue; }
        const text = lvs[d];
        const isLeaf = (d === lvs.length - 1);
        const rowSpan = isLeaf ? (maxDepth - d) : 1;
        let colSpan = 1;
        if (!isLeaf) {
          const pKey = lvs.slice(0, d + 1).join("||");
          while (
            j + colSpan < unionCols.length &&
            normLevels[j + colSpan].length > d + 1 &&
            normLevels[j + colSpan].slice(0, d + 1).join("||") === pKey
          ) {
            colSpan++;
          }
        }
        tblHtml += `<th colspan="${colSpan}" rowspan="${rowSpan}" style="top:${topPx}px;" title="${esc(unionCols[j].full_path)}">${esc(text)}</th>`;
        j += colSpan;
      }
      tblHtml += `</tr>`;
    }
    tblHtml += `</thead><tbody>`;

    let renderedRows = 0;
    const showProjs = matched.slice(0, 15);
    for (let pIdx = 0; pIdx < showProjs.length; pIdx++) {
      const m = showProjs[pIdx];
      const bgStyle = pIdx % 2 === 1 ? "background:#f8fafc;" : "";
      let isFirstRowOfProj = true;
      for (const t of enabledTables) {
        const selRows = t.rows.filter(r => r.selected && !r.is_section_only);
        for (const r of selRows) {
          if (renderedRows >= MAX_PREVIEW_ROWS) break;
          const rk = r.code || r.row_key;
          if (skipEmptyDetailRows && pvData && pvData.values) {
            const hasAny = unionCols.some(c => isNonZeroPreviewVal(getVal(m.file_path, s.sheet_name, t.table_id, rk, c.full_path)));
            if (!hasAny) continue;
          }
          const rIsRate = isRateName(r.full_path);
          const sepStyle = (pIdx > 0 && isFirstRowOfProj) ? "border-top:2px solid #94a3b8;" : "";
          isFirstRowOfProj = false;

          tblHtml += `<tr style="${bgStyle}">`;
          orderedDims.forEach((d, di) => {
            const stickyCls = di === 0 ? "sticky-col-0" : "";
            tblHtml += `<td class="${stickyCls}" style="${bgStyle}${sepStyle}">${esc(m.dimensions[d] || "—")}</td>`;
          });
          if (multiT) tblHtml += `<td style="${sepStyle}">${esc(t.title)}</td>`;
          if (hasAnyCode) tblHtml += `<td class="mono" style="${sepStyle}">${esc(r.code || "—")}</td>`;
          tblHtml += `<td style="${sepStyle}" title="${esc(r.full_path)}">${esc(r.full_path)}</td>`;

          unionCols.forEach(c => {
            const val = getVal(m.file_path, s.sheet_name, t.table_id, rk, c.full_path);
            const isRate = rIsRate || isRateName(c.full_path);
            tblHtml += `<td class="mono ${isRate ? 'cell-rate' : ''}" style="text-align:right; ${sepStyle}">${esc(val)}</td>`;
          });
          tblHtml += `</tr>`;
          renderedRows++;
        }
        if (renderedRows >= MAX_PREVIEW_ROWS) break;
      }
      if (renderedRows >= MAX_PREVIEW_ROWS) break;
    }
    tblHtml += `</tbody></table></div>`;

    const truncatedTip = totalOutRows > renderedRows
      ? `<div class="hint" style="margin-top:6px;">预览展示前 ${renderedRows} 行（共 ${matched.length} 份底稿 × ${totalSelRowsPerProj} 科目 = ${totalOutRows} 行，导出 Excel 时将完整输出全部底稿数据）。</div>`
      : `<div class="hint" style="margin-top:6px;">不汇总原样列示：每份底稿的已勾科目依次向下堆叠，已保留原表多级表头，导出 Excel 自动开启筛选。</div>`;
    contentEl.innerHTML = topBar + tblHtml + truncatedTip;
  } else {
    // ---- 转置向下堆叠：科目作为列标题，各底稿的选中口径行依次向下新增列示 ----
    const subjCols = [];
    const seenRK = new Set();
    enabledTables.forEach(t => {
      t.rows.forEach(r => {
        if (!r.selected || r.is_section_only) return;
        const rk = r.code || r.row_key;
        const uid = multiT ? `${t.table_id}||${rk}` : rk;
        if (!seenRK.has(uid)) {
          seenRK.add(uid);
          subjCols.push({
            tid: t.table_id,
            rk,
            code: r.code || "",
            label: (multiT ? `[${t.title}] ` : "") + r.full_path,
          });
        }
      });
    });

    const totalSelColsPerProj = enabledTables.reduce(
      (acc, t) => acc + t.columns.filter(c => c.selected && c.role === "metric" && !c.full_path.includes("趋势")).length,
      0
    );
    const totalOutRows = matched.length * totalSelColsPerProj;
    document.getElementById("pvSheetStats").textContent =
      `转置（不汇总向下堆叠） | ${matched.length} 份底稿 × ${totalSelColsPerProj} 口径 = ${totalOutRows} 行 × ${subjCols.length} 科目`;

    const leftHeaders = [...orderedDims];
    if (multiT) leftHeaders.push("子表");
    leftHeaders.push("列标题（口径）");
    const hdrRows = hasAnyCode ? 2 : 1;

    let tblHtml = `<div class="matrix-wrap"><table class="matrix"><thead>
      <tr class="hdr-lvl">
        ${leftHeaders.map((lh, li) => `<th rowspan="${hdrRows}" class="${li === 0 ? 'sticky-col-0' : ''}" style="top:0; min-width:105px;">${esc(lh)}</th>`).join("")}
        ${subjCols.map(sc => `<th style="top:0;" title="${esc(sc.label)}">${esc(sc.label.length > 16 ? sc.label.slice(0, 15) + "…" : sc.label)}</th>`).join("")}
      </tr>
      ${hasAnyCode ? `<tr class="hdr-col-let">
        ${subjCols.map(sc => `<th style="top:27px;" class="mono">${esc(sc.code || "—")}</th>`).join("")}
      </tr>` : ""}
    </thead><tbody>`;

    let renderedRows = 0;
    const showProjs = matched.slice(0, 15);
    for (let pIdx = 0; pIdx < showProjs.length; pIdx++) {
      const m = showProjs[pIdx];
      const bgStyle = pIdx % 2 === 1 ? "background:#f8fafc;" : "";
      let isFirstRowOfProj = true;
      for (const t of enabledTables) {
        const selCols = t.columns.filter(c => c.selected && c.role === "metric" && !c.full_path.includes("趋势"));
        for (const c of selCols) {
          if (renderedRows >= MAX_PREVIEW_ROWS) break;
          if (skipEmptyDetailRows && pvData && pvData.values) {
            const hasAny = subjCols.some(sc => {
              if (multiT && sc.tid !== t.table_id) return false;
              return isNonZeroPreviewVal(getVal(m.file_path, s.sheet_name, t.table_id, sc.rk, c.full_path));
            });
            if (!hasAny) continue;
          }
          const sepStyle = (pIdx > 0 && isFirstRowOfProj) ? "border-top:2px solid #94a3b8;" : "";
          isFirstRowOfProj = false;

          tblHtml += `<tr style="${bgStyle}">`;
          orderedDims.forEach((d, di) => {
            const stickyCls = di === 0 ? "sticky-col-0" : "";
            tblHtml += `<td class="${stickyCls}" style="${bgStyle}${sepStyle}">${esc(m.dimensions[d] || "—")}</td>`;
          });
          if (multiT) tblHtml += `<td style="${sepStyle}">${esc(t.title)}</td>`;
          tblHtml += `<td style="${sepStyle}" title="${esc(c.full_path)}">${esc(c.full_path)}</td>`;

          subjCols.forEach(sc => {
            if (multiT && sc.tid !== t.table_id) {
              tblHtml += `<td style="${sepStyle}"></td>`;
            } else {
              const val = getVal(m.file_path, s.sheet_name, t.table_id, sc.rk, c.full_path);
              const isRate = isRateName(sc.label + " " + c.full_path);
              tblHtml += `<td class="mono ${isRate ? 'cell-rate' : ''}" style="text-align:right; ${sepStyle}">${esc(val)}</td>`;
            }
          });
          tblHtml += `</tr>`;
          renderedRows++;
        }
        if (renderedRows >= MAX_PREVIEW_ROWS) break;
      }
      if (renderedRows >= MAX_PREVIEW_ROWS) break;
    }
    tblHtml += `</tbody></table></div>`;

    const truncatedTip = totalOutRows > renderedRows
      ? `<div class="hint" style="margin-top:6px;">预览展示前 ${renderedRows} 行（共 ${totalOutRows} 行，导出 Excel 时完整输出）。</div>`
      : `<div class="hint" style="margin-top:6px;">转置不汇总列示：科目为列头，各底稿选中口径依次向下新增列示。</div>`;
    contentEl.innerHTML = topBar + tblHtml + truncatedTip;
  }
}

function setPrimaryIdField(val) {
  primaryIdField = val;
  if (val) detailSelectedDims.add(val);
  renderActivePreview();
}

function toggleDetailDimByIdx(idx, checked) {
  const kvSheet = getKvSheet();
  if (!kvSheet) return;
  const allKvLabels = kvSheet.kv_fields.filter(f => !f.is_custom_blank).map(f => f.label);
  const label = allKvLabels[idx];
  if (!label) return;
  if (checked) detailSelectedDims.add(label);
  else detailSelectedDims.delete(label);
  renderActivePreview();
}

// ==================== 保存配置 & 执行导出 ====================
async function pickOutputFolder() {
  const res = await api("/api/pick_folder?title=" + encodeURIComponent("选择导出保存目录"));
  if (res.path) document.getElementById("outputDirInput").value = res.path;
}

async function saveUnitProfile() {
  if (!currentSchema) { toast("请先在第 1 步导入基准底稿后再保存配置"); return; }
  try {
    const prof = buildProfilePayload();
    const res = await api("/api/save_profile", prof);
    activeProfileFile = res.file_name || "";
    await refreshProfiles();
    toast(`已保存单位配置：${prof.profile_name}`);
  } catch (e) { toast("保存失败：" + e.message, 4000); }
}

async function runExport() {
  const matched = getMatchedFiles();
  if (!matched.length) { toast("当前汇总范围没有命中的底稿，请返回第 2 步调整筛选"); return; }

  const summaryOpts = {};
  summarySheetList.forEach(x => { summaryOpts[x.key] = { enabled: x.enabled, transposed: x.transposed }; });
  const detailOpts = {};
  detailSheetList.forEach(x => { detailOpts[x.key] = { enabled: x.enabled, transposed: x.transposed }; });

  if (!Object.values(summaryOpts).some(v => v.enabled) && !Object.values(detailOpts).some(v => v.enabled)) {
    toast("请至少勾选 1 张「汇总 Sheet」或「详细 Sheet」"); return;
  }

  const filtersObj = {};
  for (const [k, set] of Object.entries(activeFilters)) {
    if (set && set.size > 0) filtersObj[k] = Array.from(set);
  }

  const orderedDims = primaryIdField
    ? [primaryIdField, ...Array.from(detailSelectedDims).filter(x => x !== primaryIdField)]
    : Array.from(detailSelectedDims);

  const wbMode = document.querySelector('input[name="wbMode"]:checked')?.value || "combined";
  const outDir = document.getElementById("outputDirInput").value.trim() || (validationRes.folder_path + "\\汇总输出");
  const activeValidFiles = validationRes.valid_files.filter(vf => !excludedFilePaths.has(vf.file_path));
  const includeAudit = !!document.getElementById("optIncludeAudit")?.checked;
  const linkSumifs = (wbMode === "combined") && !!document.getElementById("optLinkSumifs")?.checked;

  try {
    const res = await withProgress("正在汇总计算并生成 Excel（保留迷你图与比率公式）...", async () => {
      return await api("/api/consolidate", {
        profile: buildProfilePayload(),
        valid_files: activeValidFiles,
        output_dir: outDir,
        filters: filtersObj,
        split_by_dim: document.getElementById("splitByDimSelect").value,
        summary_sheet_opts: summaryOpts,
        detail_sheet_opts: detailOpts,
        combine_in_one_workbook: (wbMode === "combined"),
        detail_header_fields: orderedDims,
        primary_id_field: primaryIdField,
        excluded_metric_keys: Array.from(excludedPairs),
        custom_scope_name: document.getElementById("scopeNameInput").value.trim(),
        skip_empty_detail_rows: skipEmptyDetailRows,
        link_summary_formulas: linkSumifs,
        include_audit_sheet: includeAudit,
        downgraded_sheets: (validationRes && validationRes.downgraded_sheets) || {},
      });
    });
    lastOutputDir = res.output_dir;
    markDone(3);
    document.getElementById("resultBox").style.display = "block";
    document.getElementById("resultTbody").innerHTML = res.generated_files.map((f, i) => `
      <tr>
        <td class="center mono">${i + 1}</td>
        <td>${esc(f.type)}</td>
        <td><b>${esc(f.file_name)}</b></td>
        <td class="center mono">${f.project_count}</td>
        <td class="center mono">${f.sheet_count || "-"}</td>
      </tr>`).join("");
    toast("输出完成！", 3500);
  } catch (e) {
    toast("生成失败：" + e.message, 5000);
  }
}

async function openOutputFolder() {
  if (lastOutputDir) await api("/api/open_path", { path: lastOutputDir });
}

async function restoreLastState() {
  try {
    const st = await api("/api/last_state");
    if (st.template_mode) setTemplateMode(st.template_mode);
    if (st.data_folder && !document.getElementById("dataFolderPath").value.trim()) {
      document.getElementById("dataFolderPath").value = st.data_folder;
    }
    if (st.baseline_file && !document.getElementById("baselinePath").value.trim()) {
      document.getElementById("baselinePath").value = st.baseline_file;
    }
    if (st.output_dir && !document.getElementById("outputDirInput").value.trim()) {
      document.getElementById("outputDirInput").value = st.output_dir;
    }
  } catch (e) {}
}

async function loadAppVersion() {
  try {
    const info = await api("/api/version");
    const verTxt = info.display_version || ("V" + (info.version || "2.2.0"));
    const b1 = document.getElementById("appVerBadge");
    const b2 = document.getElementById("sideVerLabel");
    if (b1) b1.textContent = verTxt;
    if (b2) b2.textContent = verTxt;
  } catch (e) {}
}

async function checkUpdates(silent = false) {
  const statusEl = document.getElementById("sideUpdateStatus");
  if (!silent && statusEl) statusEl.textContent = "正在连接 GitHub 检查更新...";
  try {
    const res = await api("/api/update/check");
    if (!res.ok) {
      if (statusEl) statusEl.textContent = "暂未连上更新服务器";
      if (!silent) toast(res.error || "检查更新失败，请检查网络连接", 4000);
      return;
    }
    if (res.has_update) {
      const mb = res.size_bytes ? `（${(res.size_bytes / 1024 / 1024).toFixed(1)} MB）` : "";
      if (statusEl) statusEl.innerHTML = `<span class="badge b-green">新版本 V${esc(res.latest_version)}</span>`;
      document.getElementById("updateBannerTitle").textContent = `发现新版本 V${res.latest_version}（当前 V${res.current_version}）${mb}`;
      document.getElementById("updateBannerBody").innerHTML = `
        <div style="margin-bottom:4px;">${esc(res.notes || "包含最新模板兼容优化与问题修复")}</div>
        <div class="hint">检测通道：${esc(res.channel || "GitHub")} | 自动校验 SHA-256 完整性，保留所有已保存的单位配置</div>`;
      document.getElementById("updateBanner").style.display = "block";
      if (!silent) toast(`发现新版本 V${res.latest_version}，可点击顶部横幅立即更新`, 3500);
    } else {
      if (statusEl) statusEl.textContent = `已是最新（V${res.current_version}）`;
      if (!silent) toast(`当前已是最新版本 V${res.current_version}`, 2600);
    }
  } catch (e) {
    if (statusEl) statusEl.textContent = "检查更新失败";
    if (!silent) toast("检查更新失败：" + e.message, 4000);
  }
}

async function installUpdateNow() {
  const btn = document.getElementById("btnInstallUpdate");
  if (btn) btn.disabled = true;
  try {
    const res = await withProgress("正在下载并校验最新更新包...", async () => {
      return await api("/api/update/install", {});
    });
    toast(res.message || "更新已就绪", 5000);
    if (res.restarting) {
      document.getElementById("updateBannerTitle").textContent = "更新包已校验通过，程序正在自动重启...";
      document.getElementById("updateBannerBody").innerHTML =
        `<div>请稍候 3~5 秒，新版本启动后将自动打开或刷新浏览器页面。</div>`;
      setTimeout(() => { window.location.reload(); }, 4500);
    }
  } catch (e) {
    toast("更新失败：" + e.message, 5000);
  } finally {
    if (btn) btn.disabled = false;
  }
}

refreshProfiles();
const initFile = new URLSearchParams(window.location.search).get("file");
if (initFile) document.getElementById("baselinePath").value = initFile;
restoreLastState();
syncExportOptionStates();
loadAppVersion();
setTimeout(() => { checkUpdates(true); }, 1500);
</script>
</body>
</html>
"""


class Handler(BaseHTTPRequestHandler):
    def log_message(self, format: str, *args: Any) -> None:
        pass

    def _send_json(self, obj: Dict[str, Any], status: int = 200) -> None:
        raw = json.dumps(obj, ensure_ascii=False).encode("utf-8")
        self.send_response(status)
        self.send_header("Content-Type", "application/json; charset=utf-8")
        self.send_header("Content-Length", str(len(raw)))
        self.end_headers()
        self.wfile.write(raw)

    def _read_json(self) -> Dict[str, Any]:
        length = int(self.headers.get("Content-Length", "0"))
        body = self.rfile.read(length) if length > 0 else b"{}"
        return json.loads(body.decode("utf-8"))

    def do_GET(self) -> None:
        parsed = urllib.parse.urlparse(self.path)
        qs = urllib.parse.parse_qs(parsed.query)
        if parsed.path == "/":
            raw = HTML_PAGE.encode("utf-8")
            self.send_response(200)
            self.send_header("Content-Type", "text/html; charset=utf-8")
            self.send_header("Content-Length", str(len(raw)))
            self.end_headers()
            self.wfile.write(raw)
        elif parsed.path == "/api/pick_file":
            p = pick_file_dialog()
            if p:
                save_last_state(baseline_file=p)
            self._send_json({"path": p})
        elif parsed.path == "/api/pick_folder":
            title = qs.get("title", ["选择文件夹"])[0]
            p = pick_folder_dialog(title)
            if p and "输出" not in title and "保存" not in title:
                save_last_state(data_folder=p)
            elif p:
                save_last_state(output_dir=p)
            self._send_json({"path": p})
        elif parsed.path == "/api/first_excel":
            folder = qs.get("folder", [""])[0]
            first_fp = find_first_excel_in_folder(folder)
            if first_fp:
                save_last_state(baseline_file=first_fp)
            self._send_json({"path": first_fp})
        elif parsed.path == "/api/last_state":
            self._send_json(load_last_state())
        elif parsed.path == "/api/progress":
            self._send_json(_get_progress())
        elif parsed.path == "/api/version":
            self._send_json({
                "version": APP_VERSION,
                "display_version": DISPLAY_VERSION,
                "is_frozen": bool(getattr(sys, "frozen", False)),
            })
        elif parsed.path == "/api/update/check":
            self._send_json(check_for_updates())
        elif parsed.path == "/api/profiles":
            items = []
            for fn in sorted(os.listdir(PROFILES_DIR)):
                if fn.endswith(".json") and not fn.startswith("_"):
                    try:
                        with open(os.path.join(PROFILES_DIR, fn), "r", encoding="utf-8") as f:
                            d = json.load(f)
                        items.append({
                            "file_name": fn,
                            "profile_name": d.get("profile_name", fn),
                            "sheet_count": len(d.get("sheets", [])),
                        })
                    except Exception:
                        pass
            self._send_json({"profiles": items})
        elif parsed.path == "/api/load_profile":
            name = os.path.basename(qs.get("name", [""])[0])
            p = os.path.join(PROFILES_DIR, name)
            if not os.path.isfile(p):
                self._send_json({"error": "配置文件不存在"}, 404)
                return
            with open(p, "r", encoding="utf-8") as f:
                self._send_json(json.load(f))
        else:
            self.send_error(404)

    def do_POST(self) -> None:
        parsed = urllib.parse.urlparse(self.path)
        try:
            body = self._read_json()
            if parsed.path == "/api/analyze":
                fp = body.get("file_path", "").strip().strip('"')
                if not os.path.isfile(fp):
                    self._send_json({"error": f"找不到基准底稿：{fp}"}, 400)
                    return
                tmode = body.get("template_mode", "incubation")
                save_last_state(baseline_file=fp, template_mode=tmode)
                if tmode == "manguo":
                    self._send_json(analyze_manguo_workbook(fp))
                else:
                    self._send_json(schema_to_dict(analyze_workbook(fp)))
            elif parsed.path == "/api/redetect_table":
                tb = redetect_table_manual(
                    xlsx_path=body["file_path"],
                    sheet_name=body["sheet_name"],
                    table_id=body["table_id"],
                    title=body["title"],
                    header_start=int(body["header_start"]),
                    header_end=int(body["header_end"]),
                    data_start=int(body["data_start"]),
                    data_end=int(body["data_end"]),
                )
                self._send_json(asdict(tb))
            elif parsed.path == "/api/save_profile":
                pname = safe_filename(body.get("profile_name", "默认单位"))
                src_xlsx = body.get("source_sample_file", "")
                if src_xlsx and os.path.isfile(src_xlsx):
                    stored_tmpl = os.path.join(TEMPLATES_DIR, f"{pname}.xlsx")
                    if os.path.abspath(src_xlsx) != os.path.abspath(stored_tmpl):
                        shutil.copy2(src_xlsx, stored_tmpl)
                    body["stored_template_path"] = stored_tmpl
                fn = f"{pname}.json"
                out_path = os.path.join(PROFILES_DIR, fn)
                with open(out_path, "w", encoding="utf-8") as f:
                    json.dump(body, f, ensure_ascii=False, indent=2)
                self._send_json({"ok": True, "file_name": fn, "saved_path": out_path, "profile": body})
            elif parsed.path == "/api/delete_profile":
                fn = os.path.basename(body.get("file_name", ""))
                p = os.path.join(PROFILES_DIR, fn)
                if not fn or fn.startswith("_") or not os.path.isfile(p):
                    self._send_json({"error": "找不到要删除的配置"}, 404)
                    return
                try:
                    with open(p, "r", encoding="utf-8") as f:
                        d = json.load(f)
                    tmpl = d.get("stored_template_path", "")
                    if tmpl and os.path.isfile(tmpl) and os.path.abspath(tmpl).startswith(os.path.abspath(TEMPLATES_DIR)):
                        os.remove(tmpl)
                except Exception:
                    pass
                os.remove(p)
                self._send_json({"ok": True})
            elif parsed.path == "/api/rename_profile":
                old_fn = os.path.basename(body.get("old_file_name", ""))
                new_name = safe_filename(body.get("new_name", "").strip())
                old_p = os.path.join(PROFILES_DIR, old_fn)
                if not old_fn or old_fn.startswith("_") or not os.path.isfile(old_p):
                    self._send_json({"error": "原配置不存在"}, 404)
                    return
                if not new_name:
                    self._send_json({"error": "新名称不能为空"}, 400)
                    return
                new_fn = f"{new_name}.json"
                new_p = os.path.join(PROFILES_DIR, new_fn)
                if os.path.abspath(new_p) != os.path.abspath(old_p) and os.path.isfile(new_p):
                    self._send_json({"error": f"已存在同名配置：{new_name}"}, 400)
                    return
                with open(old_p, "r", encoding="utf-8") as f:
                    d = json.load(f)
                d["profile_name"] = new_name
                old_tmpl = d.get("stored_template_path", "")
                if old_tmpl and os.path.isfile(old_tmpl) and os.path.abspath(old_tmpl).startswith(os.path.abspath(TEMPLATES_DIR)):
                    new_tmpl = os.path.join(TEMPLATES_DIR, f"{new_name}.xlsx")
                    if os.path.abspath(old_tmpl) != os.path.abspath(new_tmpl):
                        shutil.move(old_tmpl, new_tmpl)
                    d["stored_template_path"] = new_tmpl
                with open(new_p, "w", encoding="utf-8") as f:
                    json.dump(d, f, ensure_ascii=False, indent=2)
                if os.path.abspath(new_p) != os.path.abspath(old_p):
                    os.remove(old_p)
                self._send_json({"ok": True, "file_name": new_fn, "profile_name": new_name})
            elif parsed.path == "/api/validate_folder":
                folder = body.get("folder_path", "").strip().strip('"')
                if not os.path.isdir(folder):
                    self._send_json({"error": f"找不到底稿文件夹：{folder}"}, 400)
                    return
                prof = body["profile"]
                tmode = prof.get("template_mode", "incubation")
                save_last_state(data_folder=folder, template_mode=tmode)
                _set_progress(True, 0, 1, "正在扫描底稿文件夹...")
                try:
                    if tmode == "manguo":
                        res = validate_manguo_folder(
                            folder,
                            prof,
                            progress_cb=lambda c, t, m: _set_progress(True, c, t, m),
                        )
                    else:
                        res = validate_folder_against_profile(
                            folder,
                            prof,
                            progress_cb=lambda c, t, m: _set_progress(True, c, t, m),
                        )
                finally:
                    _set_progress(False, 1, 1, "核对完成")
                self._send_json(res)
            elif parsed.path == "/api/preview_detail":
                prof = body["profile"]
                if prof.get("template_mode") == "manguo":
                    res = build_manguo_detail_preview(
                        profile=prof,
                        matched_files=body.get("matched_files", []),
                        sheet_name=body.get("sheet_name"),
                    )
                else:
                    res = build_detail_preview_data(
                        profile=prof,
                        matched_files=body.get("matched_files", []),
                        sheet_name=body.get("sheet_name"),
                    )
                self._send_json(res)
            elif parsed.path == "/api/export_errors":
                folder = body.get("folder_path", BASE_DIR)
                ts = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
                out_path = os.path.join(folder, f"【异常清单】_{ts}.xlsx")
                export_error_report(body.get("error_files", []), out_path)
                self._send_json({"ok": True, "saved_path": out_path})
            elif parsed.path == "/api/consolidate":
                out_dir = body["output_dir"]
                prof = body["profile"]
                tmode = prof.get("template_mode", "incubation")
                save_last_state(output_dir=out_dir, template_mode=tmode)
                _set_progress(True, 0, 1, "正在准备合并数据...")
                try:
                    if tmode == "manguo":
                        res = execute_manguo_consolidation(
                            profile=prof,
                            valid_files=body["valid_files"],
                            output_dir=out_dir,
                            filters=body.get("filters"),
                            split_by_dim=body.get("split_by_dim", ""),
                            summary_sheet_opts=body.get("summary_sheet_opts"),
                            detail_sheet_opts=body.get("detail_sheet_opts"),
                            combine_in_one_workbook=bool(body.get("combine_in_one_workbook", True)),
                            detail_header_fields=body.get("detail_header_fields", []),
                            primary_id_field=body.get("primary_id_field", ""),
                            custom_scope_name=body.get("custom_scope_name", ""),
                            skip_empty_detail_rows=bool(body.get("skip_empty_detail_rows", False)),
                            link_summary_formulas=bool(body.get("link_summary_formulas", False)),
                            include_audit_sheet=bool(body.get("include_audit_sheet", True)),
                            downgraded_sheets=body.get("downgraded_sheets"),
                            progress_cb=lambda c, t, m: _set_progress(True, c, t, m),
                        )
                    else:
                        res = execute_consolidation(
                            profile=prof,
                            valid_files=body["valid_files"],
                            output_dir=out_dir,
                            filters=body.get("filters"),
                            split_by_dim=body.get("split_by_dim", ""),
                            summary_sheet_opts=body.get("summary_sheet_opts"),
                            detail_sheet_opts=body.get("detail_sheet_opts"),
                            combine_in_one_workbook=bool(body.get("combine_in_one_workbook", True)),
                            detail_header_fields=body.get("detail_header_fields", []),
                            primary_id_field=body.get("primary_id_field", ""),
                            excluded_metric_keys=body.get("excluded_metric_keys", []),
                            custom_scope_name=body.get("custom_scope_name", ""),
                            skip_empty_detail_rows=bool(body.get("skip_empty_detail_rows", False)),
                            link_summary_formulas=bool(body.get("link_summary_formulas", False)),
                            include_audit_sheet=bool(body.get("include_audit_sheet", True)),
                            downgraded_sheets=body.get("downgraded_sheets"),
                            progress_cb=lambda c, t, m: _set_progress(True, c, t, m),
                        )
                finally:
                    _set_progress(False, 1, 1, "导出完成")
                self._send_json(res)
            elif parsed.path == "/api/update/install":
                _set_progress(True, 2, 100, "正在检查并准备下载更新...")
                try:
                    res = download_and_install_update(
                        progress_cb=lambda c, t, m: _set_progress(True, c, t, m),
                    )
                finally:
                    _set_progress(False, 100, 100, "更新完成")
                self._send_json(res)
            elif parsed.path == "/api/open_path":
                open_in_explorer(body.get("path", ""))
                self._send_json({"ok": True})
            else:
                self.send_error(404)
        except Exception as e:
            self._send_json({"error": str(e)}, 500)


def main() -> None:
    server = None
    port = 18765
    for cand in range(18765, 18786):
        try:
            server = ThreadingHTTPServer(("127.0.0.1", cand), Handler)
            port = cand
            break
        except OSError:
            continue
    if server is None:
        print("启动失败：本地端口 18765-18785 均被占用，请关闭其他正在运行的预算合并工具窗口后重试。")
        input("按回车键退出...")
        return

    init_file = sys.argv[1] if len(sys.argv) > 1 and os.path.isfile(sys.argv[1]) else ""
    url = f"http://127.0.0.1:{port}/"
    if init_file:
        url += "?file=" + urllib.parse.quote(os.path.abspath(init_file))
    print("==============================================")
    print("  预算合并工具已启动")
    print(f"  访问地址：{url}")
    print("  提示：使用期间请勿关闭此窗口，关闭即退出程序。")
    print("==============================================")
    threading.Timer(0.6, lambda: webbrowser.open(url)).start()
    try:
        server.serve_forever()
    except KeyboardInterrupt:
        print("\n工具已退出。")


if __name__ == "__main__":
    try:
        main()
    except Exception as exc:
        print(f"程序运行出错：{exc}")
        input("按回车键退出...")
