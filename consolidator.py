# -*- coding: utf-8 -*-
"""
孵化业务板块年度预算表 - 模板校验、同模板汇总与数据列示引擎
核心能力：
1. 基础信息表头独立强制读取（不因是否输出基础信息页而丢失维度与项目名称）。
2. 仅针对基准底稿选中的核心 Sheet 做严格一致性校验，自动忽略各单位自定义的额外底稿 Sheet。
3. 科目行按「科目序号」作为唯一值精准对齐；识别出错与表头不一致的 Excel 单独列示并可导出。
4. 无损保留原模板中的 Excel 迷你图（Sparkline，如损益表 AE 列「趋势」），汇总后自动出图。
5. 所有比率/比例/率类指标严禁直接相加，全部按汇总后的分子/分母动态生成公式计算。
6. 支持每个「汇总 Sheet」与每个「详细 Sheet」独立勾选是否导出、独立控制是否转置（行列互换）。
"""

from __future__ import annotations

import concurrent.futures
import datetime
import os
import re
import threading
import warnings
import xml.etree.ElementTree as ET
import zipfile
from typing import Any, Callable, Dict, List, Optional, Tuple

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from header_detector import (
    SUBJECT_CODE_RE,
    SheetGrid,
    clean_text,
    detect_sheet,
    is_number,
)

warnings.filterwarnings("ignore", category=UserWarning, module="openpyxl")


# ------------------------- 财务防错与比率重算规则 -------------------------

NON_ADDITIVE_RATIO_KEYWORDS = (
    "股比", "税率", "计提比例", "占收比", "利润率", "收缴率", "追缴率",
    "综合收费率", "同比%", "同比增幅", "增长率", "现金系数", "占比", "比例",
)

FORCE_SUM_VALUE_ROW_KEYWORDS = (
    "归母税前利润", "归母净利润", "所得税费用",
)

KEEP_FORMULA_COL_KEYWORDS = (
    "占收比", "同比", "增幅", "增长率", "增长额", "趋势", "check",
    "全年-全量预估", "全年-常态预估", "全年预估", "季度铺排节奏", "Q1", "Q2", "Q3", "Q4", "欠费余额",
)

DYNAMIC_RATE_ROW_RULES: List[Tuple[Tuple[str, ...], Tuple[str, ...], Tuple[str, ...], str]] = [
    (("2-0113", "税前利润率"), ("2-0112", "税前利润"), ("2-0001", "一、收入"), "0.00%"),
    (("2-0118", "归母税前利润率"), ("2-0117", "归母税前利润（归属碧桂园服务）"), ("2-0001", "一、收入"), "0.00%"),
    (("2-0122", "净利润率"), ("2-0121", "净利润"), ("2-0001", "一、收入"), "0.00%"),
    (("2-0114", "归本单位股比"), ("2-0123", "归母净利润（归属本单位）"), ("2-0121", "净利润"), "0.00%"),
    (("2-0116", "归碧桂园服务股比"), ("2-0124", "归母净利润（归属碧桂园服务）"), ("2-0123", "归母净利润（归属本单位）"), "0.00%"),
    (("2-0119", "所得税税率"), ("2-0120", "所得税费用"), ("2-0112", "税前利润"), "0.00%"),
    (("收缴率",), ("收缴回款",), ("本期应收总额",), "0.00%"),
    (("追缴率",), ("追缴回款",), ("历史欠费期初余额",), "0.00%"),
    (("综合收费率",), ("回款总额",), ("本期应收总额",), "0.00%"),
    (("现金系数",), ("3-0001", "考核口径经营性现金流净额"), ("2-0112", "税前利润"), "0.00"),
    (("管理干部占比",), ("经理级及以上岗位",), ("1.人员编制合计",), "0.00%"),
]

ERROR_STRINGS = {"#DIV/0!", "#REF!", "#VALUE!", "#NAME?", "#N/A", "#NUM!"}
SPARKLINE_URI = "{05C60535-1F16-4fd2-B633-F4F36F0B64E0}"


def safe_filename(name: str) -> str:
    s = re.sub(r'[\\/:*?"<>|\r\n]+', "_", str(name).strip())
    return s[:80] if s else "汇总结果"


def to_float(val: Any) -> Optional[float]:
    if val is None or isinstance(val, bool):
        return None
    if isinstance(val, (int, float)):
        return float(val)
    if isinstance(val, str):
        s = val.strip()
        if not s or s in ERROR_STRINGS or s == "/":
            return None
        try:
            if s.endswith("%"):
                return float(s[:-1]) / 100.0
            return float(s.replace(",", ""))
        except ValueError:
            return None
    return None


def is_ratio_label(text: str) -> bool:
    return any(k in text for k in NON_ADDITIVE_RATIO_KEYWORDS)


def is_force_sum_row(text: str) -> bool:
    return any(k in text for k in FORCE_SUM_VALUE_ROW_KEYWORDS)


def is_keep_formula_col(text: str) -> bool:
    return any(k in text for k in KEEP_FORMULA_COL_KEYWORDS)


def _match_row_meta(r_meta: Dict[str, Any], patterns: Tuple[str, ...]) -> bool:
    code = r_meta.get("code") or ""
    full_path = r_meta.get("full_path") or ""
    leaf = full_path.split(" > ")[-1] if full_path else ""
    for pat in patterns:
        if code and code == pat:
            return True
        if pat in leaf:
            return True
    return False


def _find_matching_rate_rule(
    r_meta: Dict[str, Any],
    all_rows: List[Dict[str, Any]],
) -> Optional[Tuple[Dict[str, Any], Dict[str, Any], str]]:
    r_prefix = r_meta.get("full_path", "").split(" > ")[0] if " > " in r_meta.get("full_path", "") else ""
    for target_pats, num_pats, den_pats, num_fmt in DYNAMIC_RATE_ROW_RULES:
        if not _match_row_meta(r_meta, target_pats):
            continue
        num_row = None
        den_row = None
        for cand in all_rows:
            if r_prefix and " > " in cand.get("full_path", "") and cand["full_path"].split(" > ")[0] != r_prefix:
                continue
            if num_row is None and _match_row_meta(cand, num_pats):
                num_row = cand
            if den_row is None and _match_row_meta(cand, den_pats):
                den_row = cand
        if num_row is None or den_row is None:
            for cand in all_rows:
                if num_row is None and _match_row_meta(cand, num_pats):
                    num_row = cand
                if den_row is None and _match_row_meta(cand, den_pats):
                    den_row = cand
        if num_row is not None and den_row is not None:
            return num_row, den_row, num_fmt
    return None


# ------------------------- Excel 迷你图（Sparkline）无损保留 -------------------------

def _map_sheet_names_to_xml_paths(zf: zipfile.ZipFile) -> Dict[str, str]:
    mapping: Dict[str, str] = {}
    if "xl/workbook.xml" not in zf.namelist() or "xl/_rels/workbook.xml.rels" not in zf.namelist():
        return mapping
    ns_main = {"m": "http://schemas.openxmlformats.org/spreadsheetml/2006/main"}
    ns_rel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"

    rels_root = ET.fromstring(zf.read("xl/_rels/workbook.xml.rels"))
    rid_to_target: Dict[str, str] = {}
    for rel in rels_root:
        rid = rel.attrib.get("Id")
        target = rel.attrib.get("Target", "")
        if rid and target:
            target_norm = target.lstrip("/")
            if not target_norm.startswith("xl/"):
                target_norm = "xl/" + target_norm
            rid_to_target[rid] = target_norm

    wb_root = ET.fromstring(zf.read("xl/workbook.xml"))
    for sheet in wb_root.findall(".//m:sheets/m:sheet", ns_main):
        name = sheet.attrib.get("name", "")
        rid = sheet.attrib.get(f"{{{ns_rel}}}id", "")
        if name and rid in rid_to_target:
            mapping[name.strip()] = rid_to_target[rid]
    return mapping


def preserve_sparklines(baseline_xlsx: str, output_xlsx: str, skip_sheet_names: Optional[set] = None) -> int:
    skip_set = {s.strip() for s in (skip_sheet_names or set())}
    sparkline_exts: Dict[str, str] = {}

    with zipfile.ZipFile(baseline_xlsx, "r") as z_src:
        src_map = _map_sheet_names_to_xml_paths(z_src)
        for sname, xml_path in src_map.items():
            if sname in skip_set or xml_path not in z_src.namelist():
                continue
            xml_str = z_src.read(xml_path).decode("utf-8", errors="ignore")
            if SPARKLINE_URI not in xml_str:
                continue
            m = re.search(
                r'<ext\b[^>]*uri="' + re.escape(SPARKLINE_URI) + r'"[^>]*>.*?</ext>',
                xml_str,
                re.S,
            )
            if m:
                ext_xml = re.sub(r'\s+xr\d*:uid="[^"]*"', "", m.group(0))
                sparkline_exts[sname] = ext_xml

    if not sparkline_exts:
        return 0

    restored_count = 0
    tmp_path = output_xlsx + ".tmp_sp.xlsx"
    with zipfile.ZipFile(output_xlsx, "r") as z_in:
        out_map = _map_sheet_names_to_xml_paths(z_in)
        path_to_ext = {out_map[sn]: ext for sn, ext in sparkline_exts.items() if sn in out_map}
        if not path_to_ext:
            return 0
        with zipfile.ZipFile(tmp_path, "w", compression=zipfile.ZIP_DEFLATED) as z_out:
            for item in z_in.infolist():
                raw = z_in.read(item.filename)
                if item.filename in path_to_ext:
                    xml_str = raw.decode("utf-8", errors="ignore")
                    ext_xml = path_to_ext[item.filename]
                    if SPARKLINE_URI not in xml_str:
                        if "</extLst>" in xml_str:
                            xml_str = xml_str.replace("</extLst>", ext_xml + "</extLst>", 1)
                        elif "</worksheet>" in xml_str:
                            xml_str = xml_str.replace("</worksheet>", f"<extLst>{ext_xml}</extLst></worksheet>", 1)
                        restored_count += 1
                    raw = xml_str.encode("utf-8")
                z_out.writestr(item, raw)

    os.replace(tmp_path, output_xlsx)
    return restored_count


# ------------------------- 基础信息表头独立读取 -------------------------

def _get_kv_sheet_cfg(profile: Dict[str, Any]) -> Optional[Dict[str, Any]]:
    # 优先取专门的 header_info_sheet，兼容旧格式从 sheets 里找 kv_form
    if profile.get("header_info_sheet"):
        return profile["header_info_sheet"]
    return next((s for s in profile.get("sheets", []) if s.get("sheet_type") == "kv_form"), None)


def extract_kv_from_sheet(ws_v, kv_fields: List[Dict[str, Any]]) -> Dict[str, str]:
    dims: Dict[str, str] = {}
    for f in kv_fields:
        coord = f["value_coord"]
        val = ws_v[coord].value
        key = f.get("standard_name") or f["label"]
        dims[key] = clean_text(val) if val is not None else ""
    return dims


# ------------------------- 内存缓存（避免核对/预览/导出重复磁盘解析） -------------------------

_PROJECT_DATA_CACHE: Dict[Tuple[str, float, int, str], Dict[str, Any]] = {}
_CACHE_LOCK = threading.Lock()
_CACHE_MAX_ITEMS = 600


def _profile_cache_sig(profile: Dict[str, Any]) -> str:
    kv = _get_kv_sheet_cfg(profile)
    kv_part = (
        kv["sheet_name"] + ":" + ",".join(f["value_coord"] for f in kv.get("selected_kv_fields", []))
        if kv else ""
    )
    sheets_part = "|".join(
        s["sheet_name"] + "=" + str(s.get("merge_basis", "auto")) + ":" + ",".join(t["table_id"] for t in s.get("tables", []) if t.get("enabled", True))
        for s in profile.get("sheets", [])
        if s.get("enabled", True) and s.get("sheet_type") != "kv_form"
    )
    return kv_part + "||" + sheets_part


def _cache_key_for_file(file_path: str, profile: Dict[str, Any]) -> Optional[Tuple[str, float, int, str]]:
    try:
        st = os.stat(file_path)
        return (os.path.abspath(file_path), st.st_mtime, st.st_size, _profile_cache_sig(profile))
    except OSError:
        return None


def _put_project_cache(key: Optional[Tuple[str, float, int, str]], data: Dict[str, Any]) -> None:
    if not key:
        return
    with _CACHE_LOCK:
        if len(_PROJECT_DATA_CACHE) >= _CACHE_MAX_ITEMS:
            # 清理最早一批缓存，控制内存占用
            for old_k in list(_PROJECT_DATA_CACHE.keys())[: _CACHE_MAX_ITEMS // 4]:
                _PROJECT_DATA_CACHE.pop(old_k, None)
        _PROJECT_DATA_CACHE[key] = data


def _get_project_cache(key: Optional[Tuple[str, float, int, str]]) -> Optional[Dict[str, Any]]:
    if not key:
        return None
    with _CACHE_LOCK:
        return _PROJECT_DATA_CACHE.get(key)


# ------------------------- 底稿文件夹扫描与一致性校验 -------------------------

INC_DOWNGRADE_REASON = "由于明细中行数不一致，无法生成加总表，只能生成罗列表"
INC_CORE_FIXED_SHEET_KEYWORDS = (
    "【固定模板】",
    "1-关键指标汇总",
    "2-损益明细表",
    "3-资金计划明细表",
    "4-应收回款与减值明细",
    "5-人力成本预算",
)
INC_AUX_CHECK_LEAVES = {"check", "核对", "校验", "检查"}
INC_LISTING_SKIP_TOKENS = {"合计", "合计：", "合计:", "小计", "小计：", "小计:", "总计", "汇总", "xx", "xxx", "...", "…", "…. "}


def _is_aux_check_col_path(col_path: str) -> bool:
    """判断列路径是否为最右侧辅助核对列（如 check / 核对 / 校验），缺失或多余不阻断汇总。"""
    leaf = clean_text(col_path.split(" > ")[-1]).lower() if col_path else ""
    return leaf in INC_AUX_CHECK_LEAVES


def _norm_row_key_for_match(key: str) -> str:
    """
    行标题容错归一化：剥离尾随或括号内的年份批注（如 '1-2年 2025年' -> '1-2年'、'2-3年(2024年)' -> '2-3年'），
    用于非编码表（如 4-应收回款与减值明细）的兜底精确映射。
    """
    s = clean_text(key)
    if not s:
        return ""
    s = re.sub(r"[（(]\s*20\d{2}年?\s*[）)]", "", s)
    s = re.sub(r"\s+20\d{2}年?$", "", s)
    s = re.sub(r"(?<=年)20\d{2}年?$", "", s)
    return clean_text(s)


def _is_downgrade_eligible_sheet(s_cfg: Dict[str, Any]) -> bool:
    """
    判断孵化板块中某张工作表是否属于「单位新增/可降级明细表」：
    - 核心 5 张标准表与带「【固定模板】」的表保持严格校验；
    - 其余单位新增附表（如中鸿的 6-车辆设备折旧与运营成本、7-物料与水电管理）或仅含流水号(1,2,3...)的明细表，
      允许在各底稿增删行、增列或空表时自动降级为「罗列表」，不阻断核心报表汇总！
    """
    sname = s_cfg.get("sheet_name", "")
    if any(k in sname for k in INC_CORE_FIXED_SHEET_KEYWORDS):
        return False
    # 单位新增表默认允许降级罗列
    return True


def _is_running_seq_table(bt: Dict[str, Any]) -> bool:
    if bt.get("is_running_seq"):
        return True
    rows_meta = bt.get("all_rows", bt.get("selected_rows", []))
    codes = [r.get("code", "") for r in rows_meta if r.get("code")]
    if not codes:
        return False
    struct_cnt = sum(1 for cd in codes if SUBJECT_CODE_RE.match(str(cd)))
    int_cnt = sum(1 for cd in codes if re.fullmatch(r"\d+", str(cd)))
    return struct_cnt == 0 and int_cnt >= len(codes) * 0.7


def _extract_inc_dynamic_rows(
    ws_f,
    ws_v,
    dt,
) -> Tuple[List[Dict[str, Any]], List[Dict[str, Any]]]:
    """
    从可降级自定义表（如 6-车辆设备折旧与运营成本、7-物料与水电管理）的识别结果中动态提取真实业务行。
    返回 (col_defs, records)，每条 record 为 {col_full_path: value}，自动继承大类/部门列并跳过合计与 XX 占位行。
    """
    col_defs: List[Dict[str, Any]] = []
    for c in dt.columns:
        if _is_aux_check_col_path(c.full_path):
            continue
        col_defs.append({
            "col_idx": c.col_idx,
            "full_path": c.full_path,
            "levels": list(c.levels),
            "role": c.role,
        })

    label_cols = [c for c in col_defs if c["role"] == "row_label"]
    metric_cols = [c for c in col_defs if c["role"] == "metric"]
    grid_v = SheetGrid(ws_v, ws_v)
    grid_f = SheetGrid(ws_f, ws_f)

    records: List[Dict[str, Any]] = []
    last_group_vals: Dict[str, Any] = {}
    group_label_cols = label_cols[:-1] if len(label_cols) >= 2 else []

    for r in range(dt.data_start_row, min(ws_f.max_row, dt.data_end_row) + 1):
        # 检查左侧标签文本
        label_texts: List[str] = []
        for lc in label_cols:
            v = ws_v.cell(r, lc["col_idx"]).value
            if v is None:
                vf = ws_f.cell(r, lc["col_idx"]).value
                if isinstance(vf, str) and not vf.startswith("="):
                    v = vf
            txt = clean_text(v)
            if txt:
                label_texts.append(txt)

        # 检查是否合计/小计/总计行或表尾说明行
        is_skip = False
        for lt in label_texts:
            lt_norm = lt.rstrip("：:").strip().lower()
            if lt_norm in ("合计", "小计", "总计", "汇总") or lt_norm.endswith(("合计", "小计", "总计")):
                is_skip = True
                break
            if any(mk in lt for mk in ("在此行之上", "填写说明", "说明：", "自行扩充")):
                is_skip = True
                break
        if is_skip:
            continue

        # 判断是否有非零数值指标
        has_nonzero_metric = False
        for mc in metric_cols:
            v = ws_v.cell(r, mc["col_idx"]).value
            num = to_float(v)
            if num is None:
                vf = ws_f.cell(r, mc["col_idx"]).value
                if is_number(vf):
                    num = float(vf)
            if num is not None and abs(num) > 1e-9:
                has_nonzero_metric = True
                break

        # 更新大类/部门/类别向下继承（如 部门=机械清扫队、类别=保洁物料/水费）
        for gc in group_label_cols:
            gv = grid_v.merged_val(r, gc["col_idx"])
            if gv is None:
                gvf = grid_f.merged_val(r, gc["col_idx"])
                if isinstance(gvf, str) and not gvf.startswith("="):
                    gv = gvf
            gt = clean_text(gv)
            if gt and gt.lower() not in ("xx", "xxx", "/", "-", "—", "——"):
                last_group_vals[gc["full_path"]] = gt

        # 最核心明细名称列（最右侧 row_label 列，如 车辆类别 / 小项）
        primary_lbl_txt = ""
        if label_cols:
            plc = label_cols[-1]
            pv = ws_v.cell(r, plc["col_idx"]).value
            if pv is None:
                pvf = ws_f.cell(r, plc["col_idx"]).value
                if isinstance(pvf, str) and not pvf.startswith("="):
                    pv = pvf
            primary_lbl_txt = clean_text(pv)

        # 跳过纯空行、纯底部小附表（标签列全空）、以及无金额的 XX 占位行
        if not label_texts:
            continue
        if primary_lbl_txt.lower() in ("xx", "xxx", "...", "…", "….", "/", "-", "—") and not has_nonzero_metric:
            continue
        if not primary_lbl_txt and not has_nonzero_metric:
            continue

        rec: Dict[str, Any] = {}
        for cd in col_defs:
            ci = cd["col_idx"]
            fp = cd["full_path"]
            v = ws_v.cell(r, ci).value
            if v is None:
                vf = ws_f.cell(r, ci).value
                if is_number(vf):
                    v = vf
                elif isinstance(vf, str) and not vf.startswith("="):
                    v = vf
                elif cd in group_label_cols:
                    mv = grid_v.merged_val(r, ci)
                    v = mv if mv is not None else last_group_vals.get(fp, "")
            rec[fp] = v
        records.append(rec)

    return col_defs, records


def _compute_inc_downgraded_and_notices(
    target_sheets: List[Dict[str, Any]],
    file_metas: List[Dict[str, Any]],
) -> Tuple[Dict[str, Dict[str, Any]], List[Dict[str, Any]]]:
    """跨所有通过校验的孵化底稿汇总可降级自定义表与手选仅罗列表，识别需要输出为罗列表的 Sheet。"""
    downgraded_sheets: Dict[str, Dict[str, Any]] = {}
    notices: List[Dict[str, Any]] = []

    for s_cfg in target_sheets:
        if s_cfg.get("sheet_type") == "kv_form":
            continue
        sname = s_cfg["sheet_name"]
        merge_basis = s_cfg.get("merge_basis", "auto") or "auto"
        base_tables = [t for t in s_cfg.get("tables", []) if t.get("enabled", True)]
        if not base_tables:
            continue

        # 手动指定为「仅生成罗列表」
        if merge_basis == "list_only":
            total_recs = sum(int(fm.get("sheet_meta", {}).get(sname, {}).get("record_count", 0)) for fm in file_metas)
            info = {
                "sheet_name": sname,
                "kind": "ledger",
                "mode_label": "手选仅罗列",
                "reason": "已手动指定按「仅生成罗列表」合并（不加总）",
                "detail": f"共提取 {total_recs} 条明细行，按底稿纵向罗列",
            }
            downgraded_sheets[sname] = info
            notices.append(info)
            continue

        # 手动指定了按列/行标题/坐标对齐 -> 尊重用户手选，不自动降级
        if merge_basis != "auto":
            continue

        if not _is_downgrade_eligible_sheet(s_cfg):
            continue

        mismatch_files: List[str] = []
        extra_cols_seen: List[str] = []
        empty_files: List[str] = []
        sig_set = set()
        total_recs = 0

        for fm in file_metas:
            smeta = fm.get("sheet_meta", {}).get(sname, {})
            if smeta.get("empty_table"):
                empty_files.append(fm["file_name"])
            if smeta.get("mismatch"):
                mismatch_files.append(fm["file_name"])
            for ec in smeta.get("extra_cols", []):
                if ec not in extra_cols_seen:
                    extra_cols_seen.append(ec)
            if smeta.get("row_sig") is not None:
                sig_set.add(smeta["row_sig"])
            total_recs += int(smeta.get("record_count", 0))

        need_downgrade = bool(mismatch_files or empty_files or extra_cols_seen or len(sig_set) > 1)
        if not need_downgrade:
            continue

        parts = []
        if mismatch_files:
            sample = "、".join(mismatch_files[:3]) + (f" 等{len(mismatch_files)}份" if len(mismatch_files) > 3 else "")
            parts.append(f"明细行或序号不一致（{sample}）")
        elif len(sig_set) > 1:
            parts.append(f"各单位明细行结构存在 {len(sig_set)} 种差异")
        if extra_cols_seen:
            parts.append(f"含自定义扩展列 {extra_cols_seen[:5]}，已自动并列展示")
        if empty_files:
            parts.append(f"{len(empty_files)} 份底稿该表为空已自动跳过")
        detail = "；".join(parts) + f"（共提取 {total_recs} 条明细）"

        info = {
            "sheet_name": sname,
            "kind": "downgraded",
            "mode_label": "自动降级为罗列表",
            "reason": INC_DOWNGRADE_REASON,
            "detail": detail,
        }
        downgraded_sheets[sname] = info
        notices.append(info)

    return downgraded_sheets, notices


def _extract_table_by_custom_basis(
    ws_f,
    ws_v,
    bt: Dict[str, Any],
    dt,
    merge_basis: str,
    t_label: str,
) -> Tuple[List[str], Dict[Tuple[str, str], Any], int]:
    """
    按用户手选的合并依据（coord / label / col:<列名>）校验并提取单元格数值，
    返回 (reasons, tbl_vals, uncached_formula_count)。
    """
    reasons: List[str] = []
    tbl_vals: Dict[Tuple[str, str], Any] = {}
    uncached = 0
    base_rows_meta = bt.get("all_rows", bt.get("selected_rows", []))
    base_cols_meta = bt.get("all_columns", bt.get("selected_columns", []))
    metric_col_paths = {
        c["full_path"] for c in base_cols_meta
        if c.get("role") == "metric" and "趋势" not in c.get("full_path", "")
    }
    col_lookup = {c.full_path: c.col_idx for c in dt.columns}

    def _read_cell(r_idx: int, c_idx: int, c_path: str, is_sec: bool) -> Any:
        nonlocal uncached
        if r_idx < 1 or r_idx > ws_f.max_row or c_idx < 1 or c_idx > ws_f.max_column:
            return None
        v = ws_v.cell(r_idx, c_idx).value
        if v is None:
            vf = ws_f.cell(r_idx, c_idx).value
            if is_number(vf):
                v = vf
            elif not is_sec and c_path in metric_col_paths and isinstance(vf, str) and vf.startswith("="):
                uncached += 1
        return v

    # 1. 按行列坐标直接对齐（coord）
    if merge_basis == "coord":
        for rm in base_rows_meta:
            r_idx = rm["row_idx"]
            is_sec = bool(rm.get("is_section_only"))
            canon_k = rm["code"] if rm.get("code") else rm["row_key"]
            for cm in base_cols_meta:
                c_path = cm["full_path"]
                c_idx = col_lookup.get(c_path, cm["col_idx"])
                tbl_vals[(canon_k, c_path)] = _read_cell(r_idx, c_idx, c_path, is_sec)
        return reasons, tbl_vals, uncached

    # 2. 按行标题层级匹配（label）
    if merge_basis == "label":
        base_fp_to_canon: Dict[str, str] = {}
        base_norm_to_canon: Dict[str, str] = {}
        occ_base: Dict[str, int] = {}
        for rm in base_rows_meta:
            if rm.get("is_section_only"):
                continue
            canon_k = rm["code"] if rm.get("code") else rm["row_key"]
            fp = clean_text(rm.get("full_path", ""))
            if not fp:
                continue
            occ_base[fp] = occ_base.get(fp, 0) + 1
            k_eff = fp if occ_base[fp] == 1 else f"{fp}#{occ_base[fp]}"
            base_fp_to_canon[k_eff] = canon_k
            nfp = _norm_row_key_for_match(fp)
            if nfp and nfp not in base_norm_to_canon:
                base_norm_to_canon[nfp] = canon_k

        occ_det: Dict[str, int] = {}
        for r in dt.rows:
            if r.is_section_only:
                continue
            fp = clean_text(r.full_path)
            if not fp:
                continue
            occ_det[fp] = occ_det.get(fp, 0) + 1
            k_eff = fp if occ_det[fp] == 1 else f"{fp}#{occ_det[fp]}"
            canon_k = base_fp_to_canon.get(k_eff) or base_norm_to_canon.get(_norm_row_key_for_match(fp))
            if not canon_k:
                continue
            for c_path, c_idx in col_lookup.items():
                tbl_vals[(canon_k, c_path)] = _read_cell(r.row_idx, c_idx, c_path, False)
        return reasons, tbl_vals, uncached

    # 3. 按指定列匹配（col:<target_col_path>）
    if merge_basis.startswith("col:"):
        target_path = merge_basis[4:]
        target_dt_col = next((c for c in dt.columns if c.full_path == target_path), None)
        if target_dt_col is None:
            reasons.append(f"{t_label}缺少指定的合并依据列「{target_path}」")
            return reasons, tbl_vals, uncached

        # 统计基准表该列是否存在重名（有重名则按出现次序1对1对齐，防重复加总；唯一则支持多行归集相加）
        raw_base_vals: List[Tuple[str, str]] = []
        base_val_counts: Dict[str, int] = {}
        for rm in base_rows_meta:
            if rm.get("is_section_only"):
                continue
            canon_k = rm["code"] if rm.get("code") else rm["row_key"]
            bv = clean_text((rm.get("col_vals") or {}).get(target_path, ""))
            if not bv or bv in ("/", "—", "——", "-"):
                continue
            raw_base_vals.append((bv, canon_k))
            base_val_counts[bv] = base_val_counts.get(bv, 0) + 1

        base_has_dups = any(cnt > 1 for cnt in base_val_counts.values())
        base_map: Dict[str, str] = {}
        base_norm_map: Dict[str, str] = {}
        occ_b: Dict[str, int] = {}
        for bv, canon_k in raw_base_vals:
            if base_has_dups:
                occ_b[bv] = occ_b.get(bv, 0) + 1
                base_map[f"{bv}#{occ_b[bv]}"] = canon_k
            else:
                base_map[bv] = canon_k
                nbv = _norm_row_key_for_match(bv)
                if nbv and nbv not in base_norm_map:
                    base_norm_map[nbv] = canon_k

        grid_v = SheetGrid(ws_v, ws_v)
        grid_f = SheetGrid(ws_f, ws_f)
        occ_d: Dict[str, int] = {}
        for r in dt.rows:
            if r.is_section_only:
                continue
            dv = clean_text(r.col_vals.get(target_path, "")) if getattr(r, "col_vals", None) else ""
            if not dv:
                v_raw = grid_v.merged_val(r.row_idx, target_dt_col.col_idx)
                if v_raw is None:
                    v_raw = grid_f.merged_val(r.row_idx, target_dt_col.col_idx)
                dv = clean_text(v_raw)
            if not dv or dv in ("/", "—", "——", "-"):
                continue
            if base_has_dups:
                occ_d[dv] = occ_d.get(dv, 0) + 1
                canon_k = base_map.get(f"{dv}#{occ_d[dv]}")
            else:
                canon_k = base_map.get(dv) or base_norm_map.get(_norm_row_key_for_match(dv))
            if not canon_k:
                continue
            for c_path, c_idx in col_lookup.items():
                val = _read_cell(r.row_idx, c_idx, c_path, False)
                if (canon_k, c_path) in tbl_vals and c_path in metric_col_paths:
                    old_n = to_float(tbl_vals[(canon_k, c_path)])
                    new_n = to_float(val)
                    if old_n is not None and new_n is not None:
                        tbl_vals[(canon_k, c_path)] = round(old_n + new_n, 6)
                        continue
                tbl_vals[(canon_k, c_path)] = val
        return reasons, tbl_vals, uncached

    return reasons, tbl_vals, uncached


def _validate_and_extract_single_file(
    fpath: str,
    folder_path: str,
    profile: Dict[str, Any],
    target_sheets: List[Dict[str, Any]],
    kv_sheet_cfg: Optional[Dict[str, Any]],
) -> Tuple[bool, Dict[str, Any]]:
    fname = os.path.basename(fpath)
    rel_path = os.path.relpath(fpath, folder_path)
    reasons: List[str] = []
    error_type = "表头/结构不一致"
    dimensions: Dict[str, str] = {}
    values: Dict[str, Dict[str, Dict[Tuple[str, str], Any]]] = {}
    dynamic_rows: Dict[str, List[Dict[str, Any]]] = {}
    dynamic_col_defs: Dict[str, List[Dict[str, Any]]] = {}
    sheet_meta: Dict[str, Dict[str, Any]] = {}
    uncached_formula_count = 0

    wb_f = None
    wb_v = None
    try:
        wb_f = openpyxl.load_workbook(fpath, data_only=False)
        wb_v = openpyxl.load_workbook(fpath, data_only=True)
    except Exception as e:
        return False, {
            "file_path": fpath,
            "file_name": fname,
            "rel_path": rel_path,
            "error_type": "识别出错",
            "reasons": [f"文件读取或解析失败：{e}"],
        }

    try:
        # 1. 无论是否将基础信息表纳入汇总输出，始终优先读取并核对基础信息表头
        if kv_sheet_cfg:
            kv_name = kv_sheet_cfg["sheet_name"]
            actual_kv = kv_name if kv_name in wb_f.sheetnames else next(
                (n for n in wb_f.sheetnames if n.strip() == kv_name.strip()), None
            )
            if not actual_kv:
                reasons.append(f"缺少基础信息表「{kv_name}」")
            else:
                ws_kv = wb_v[actual_kv]
                kv_fields = kv_sheet_cfg.get("selected_kv_fields", [])
                for f in kv_fields:
                    expected_lbl = clean_text(f["label"])
                    actual_lbl = clean_text(ws_kv[f["label_coord"]].value)
                    if expected_lbl and actual_lbl != expected_lbl:
                        reasons.append(
                            f"「{kv_name}」{f['label_coord']} 表头不一致：基准为「{expected_lbl}」，当前为「{actual_lbl or '空'}」"
                        )
                dimensions = extract_kv_from_sheet(ws_kv, kv_fields)

        # 2. 校验选中的核心明细工作表（同时顺带提取数据与检查未缓存公式，避免后续重复读盘）
        for s_cfg in target_sheets:
            if s_cfg["sheet_type"] == "kv_form":
                continue
            sname = s_cfg["sheet_name"]
            merge_basis = s_cfg.get("merge_basis", "auto") or "auto"
            allow_downgrade = (merge_basis == "list_only") or (merge_basis == "auto" and _is_downgrade_eligible_sheet(s_cfg))
            is_l3_custom_sheet = ("三级自定义" in sname)
            actual_sname = sname if sname in wb_f.sheetnames else next(
                (n for n in wb_f.sheetnames if n.strip() == sname.strip()), None
            )
            if not actual_sname:
                if allow_downgrade:
                    dynamic_rows[sname] = []
                    dynamic_col_defs[sname] = []
                    sheet_meta[sname] = {"empty_table": True, "mismatch": True, "extra_cols": [], "record_count": 0}
                else:
                    reasons.append(f"缺少核心工作表「{sname}」")
                continue

            ws_f = wb_f[actual_sname]
            ws_v = wb_v[actual_sname]
            detected = detect_sheet(ws_f, ws_v)
            base_tables = [t for t in s_cfg.get("tables", []) if t.get("enabled", True)]

            # 手选「仅生成罗列表」：跳过行列强对齐，直接动态抽取所有有效行
            if merge_basis == "list_only":
                all_cdefs: List[Dict[str, Any]] = []
                all_recs: List[Dict[str, Any]] = []
                seen_fp = set()
                for dt_any in detected.tables:
                    cd_list, recs = _extract_inc_dynamic_rows(ws_f, ws_v, dt_any)
                    for cd in cd_list:
                        if cd["full_path"] not in seen_fp:
                            seen_fp.add(cd["full_path"])
                            all_cdefs.append(cd)
                    all_recs.extend(recs)
                dynamic_col_defs[sname] = all_cdefs
                dynamic_rows[sname] = all_recs
                sheet_meta[sname] = {"empty_table": len(detected.tables) == 0, "mismatch": False, "extra_cols": [], "record_count": len(all_recs)}
                continue

            if len(detected.tables) == 0 and len(base_tables) > 0:
                if allow_downgrade:
                    dynamic_rows[sname] = []
                    dynamic_col_defs[sname] = []
                    sheet_meta[sname] = {"empty_table": True, "mismatch": True, "extra_cols": [], "record_count": 0}
                    continue
                error_type = "识别出错"
                reasons.append(f"「{sname}」未能识别出有效表头（可能格式被大幅改动或为空表）")
                continue

            if len(detected.tables) != len(base_tables):
                if allow_downgrade:
                    all_cdefs = []
                    all_recs = []
                    seen_fp = set()
                    for dt_any in detected.tables:
                        cd_list, recs = _extract_inc_dynamic_rows(ws_f, ws_v, dt_any)
                        for cd in cd_list:
                            if cd["full_path"] not in seen_fp:
                                seen_fp.add(cd["full_path"])
                                all_cdefs.append(cd)
                        all_recs.extend(recs)
                    dynamic_col_defs[sname] = all_cdefs
                    dynamic_rows[sname] = all_recs
                    sheet_meta[sname] = {"empty_table": False, "mismatch": True, "extra_cols": [], "record_count": len(all_recs)}
                    continue
                reasons.append(
                    f"「{sname}」子表数量不一致：基准为 {len(base_tables)} 个，当前识别为 {len(detected.tables)} 个"
                )
                continue

            values[sname] = {}
            s_mismatch = False
            s_extra_cols: List[str] = []
            s_dyn_cdefs: List[Dict[str, Any]] = []
            s_dyn_recs: List[Dict[str, Any]] = []
            s_dyn_seen_fp = set()
            s_sig_parts: List[Any] = []

            for bt, dt in zip(base_tables, detected.tables):
                t_label = f"「{sname}」" if len(base_tables) == 1 else f"「{sname} - {bt['title']}」"

                # 用户手动指定了合并依据（coord / label / col:<列名>）
                if merge_basis != "auto":
                    custom_errs, custom_vals, custom_unc = _extract_table_by_custom_basis(
                        ws_f, ws_v, bt, dt, merge_basis, t_label
                    )
                    if custom_errs:
                        reasons.extend(custom_errs)
                    else:
                        values[sname][bt["table_id"]] = custom_vals
                        uncached_formula_count += custom_unc
                    continue

                table_allow_dg = allow_downgrade or _is_running_seq_table(bt)

                # 忽略最右侧辅助核对列（如 check / 核对 / 校验）的缺失或多余
                base_cols = [
                    c["full_path"] for c in bt.get("all_columns", bt.get("selected_columns", []))
                    if not _is_aux_check_col_path(c["full_path"])
                ]
                det_cols = [c.full_path for c in dt.columns if not _is_aux_check_col_path(c.full_path)]

                col_mismatch_here = False
                if base_cols != det_cols:
                    missing_c = [c for c in base_cols if c not in det_cols]
                    extra_c = [c for c in det_cols if c not in base_cols]
                    if table_allow_dg:
                        col_mismatch_here = True
                        s_mismatch = True
                        for ec in extra_c:
                            if ec not in s_extra_cols:
                                s_extra_cols.append(ec)
                    else:
                        if missing_c or extra_c:
                            parts = []
                            if missing_c:
                                parts.append(f"缺少列 {missing_c[:4]}{'...' if len(missing_c)>4 else ''}")
                            if extra_c:
                                parts.append(f"多出列 {extra_c[:4]}{'...' if len(extra_c)>4 else ''}")
                            reasons.append(f"{t_label}列标题不一致：{'；'.join(parts)}")
                        else:
                            reasons.append(f"{t_label}列标题顺序与基准底稿不一致")

                base_rows_meta = bt.get("all_rows", bt.get("selected_rows", []))
                has_codes = any(bool(r.get("code")) for r in base_rows_meta)
                row_key_remap: Dict[str, str] = {}  # det_key -> base_key（支持 1-2年 2025年 -> 1-2年 映射）
                row_mismatch_here = False

                if has_codes:
                    base_codes = [r["code"] for r in base_rows_meta if r.get("code")]
                    det_codes = [r.code for r in dt.rows if r.code]
                    seen = set()
                    dups = []
                    for cd in det_codes:
                        if cd in seen and cd not in dups:
                            dups.append(cd)
                        seen.add(cd)
                    base_set = set(base_codes)
                    det_set = set(det_codes)
                    missing_r = [c for c in base_codes if c not in det_set]
                    extra_r = [c for c in det_codes if c not in base_set]
                    # 2-损益明细表【三级自定义】：允许单位删减可选的三级子目（如 2-0037-09），核心一二级仍严格核对
                    if is_l3_custom_sheet:
                        missing_r = [c for c in missing_r if len(str(c).split("-")) < 3]
                    if table_allow_dg:
                        if dups or missing_r or extra_r:
                            row_mismatch_here = True
                            s_mismatch = True
                    else:
                        if dups:
                            reasons.append(f"{t_label}存在重复科目编号：{dups[:5]}")
                        if missing_r or extra_r:
                            parts = []
                            if missing_r:
                                parts.append(f"缺少编号 {missing_r[:5]}{'...' if len(missing_r)>5 else ''}")
                            if extra_r:
                                parts.append(f"多出编号 {extra_r[:5]}{'...' if len(extra_r)>5 else ''}")
                            reasons.append(f"{t_label}科目编号不一致：{'；'.join(parts)}")
                else:
                    base_keys = [r["row_key"] for r in base_rows_meta if not r.get("is_section_only")]
                    det_keys = [r.row_key for r in dt.rows if not r.is_section_only]
                    base_set = set(base_keys)
                    base_norm_map: Dict[str, str] = {}
                    for bk in base_keys:
                        nk = _norm_row_key_for_match(bk)
                        if nk and nk not in base_norm_map:
                            base_norm_map[nk] = bk

                    matched_base_keys = set()
                    unmatched_det_keys = []
                    for dk in det_keys:
                        if dk in base_set:
                            matched_base_keys.add(dk)
                            row_key_remap[dk] = dk
                        else:
                            ndk = _norm_row_key_for_match(dk)
                            if ndk in base_norm_map:
                                bk = base_norm_map[ndk]
                                matched_base_keys.add(bk)
                                row_key_remap[dk] = bk
                            else:
                                unmatched_det_keys.append(dk)

                    missing_k = [k for k in base_keys if k not in matched_base_keys]
                    extra_k = unmatched_det_keys
                    if table_allow_dg:
                        if missing_k or extra_k:
                            row_mismatch_here = True
                            s_mismatch = True
                    elif missing_k or extra_k:
                        parts = []
                        if missing_k:
                            parts.append(f"缺少行 {missing_k[:4]}{'...' if len(missing_k)>4 else ''}")
                        if extra_k:
                            parts.append(f"多出行 {extra_k[:4]}{'...' if len(extra_k)>4 else ''}")
                        reasons.append(f"{t_label}行标题不一致：{'；'.join(parts)}")

                # 对可降级自定义表，始终顺带提取动态明细行和行签名（供跨文件降级罗列使用）
                if table_allow_dg:
                    cd_list, recs = _extract_inc_dynamic_rows(ws_f, ws_v, dt)
                    for cd in cd_list:
                        if cd["full_path"] not in s_dyn_seen_fp:
                            s_dyn_seen_fp.add(cd["full_path"])
                            s_dyn_cdefs.append(cd)
                    s_dyn_recs.extend(recs)
                    s_sig_parts.append(tuple(
                        (r.code, r.label) for r in dt.rows if not r.is_section_only and not r.is_placeholder
                    ))

                # 若当前表结构无报错且未发生降级失配，提取单元格数据与检测未缓存公式
                if not reasons and not col_mismatch_here and not row_mismatch_here:
                    tid = bt["table_id"]
                    tbl_vals: Dict[Tuple[str, str], Any] = {}
                    metric_col_paths = {
                        c["full_path"] for c in bt.get("all_columns", [])
                        if c.get("role") == "metric" and "趋势" not in c.get("full_path", "")
                    }
                    col_lookup = {c.full_path: c.col_idx for c in dt.columns}
                    row_lookup: Dict[str, Tuple[int, bool]] = {}
                    for r in dt.rows:
                        raw_k = r.code if r.code else r.row_key
                        mapped_k = row_key_remap.get(raw_k, raw_k)
                        row_lookup[mapped_k] = (r.row_idx, r.is_section_only)
                    for r_key, (r_idx, is_sec) in row_lookup.items():
                        for c_path, c_idx in col_lookup.items():
                            v = ws_v.cell(r_idx, c_idx).value
                            if v is None:
                                vf = ws_f.cell(r_idx, c_idx).value
                                if is_number(vf):
                                    v = vf
                                elif (
                                    not is_sec
                                    and c_path in metric_col_paths
                                    and isinstance(vf, str)
                                    and vf.startswith("=")
                                ):
                                    uncached_formula_count += 1
                            tbl_vals[(r_key, c_path)] = v
                    values[sname][tid] = tbl_vals

            if allow_downgrade:
                dynamic_col_defs[sname] = s_dyn_cdefs
                dynamic_rows[sname] = s_dyn_recs
                sheet_meta[sname] = {
                    "empty_table": False,
                    "mismatch": s_mismatch,
                    "extra_cols": s_extra_cols,
                    "row_sig": tuple(s_sig_parts),
                    "record_count": len(s_dyn_recs),
                }
    except Exception as e:
        error_type = "识别出错"
        reasons.append(f"表头识别过程异常：{e}")
    finally:
        try:
            if wb_f is not None:
                wb_f.close()
        except Exception:
            pass
        try:
            if wb_v is not None:
                wb_v.close()
        except Exception:
            pass

    if reasons:
        return False, {
            "file_path": fpath,
            "file_name": fname,
            "rel_path": rel_path,
            "error_type": error_type,
            "reasons": reasons,
        }

    # 校验通过：直接把已提取好的数据写入缓存，后续预览与汇总零重复读盘！
    ckey = _cache_key_for_file(fpath, profile)
    _put_project_cache(ckey, {
        "file_path": fpath,
        "file_name": fname,
        "rel_path": rel_path,
        "dimensions": dimensions,
        "values": values,
        "dynamic_rows": dynamic_rows,
        "dynamic_col_defs": dynamic_col_defs,
        "sheet_meta": sheet_meta,
        "uncached_formula_count": uncached_formula_count,
    })

    return True, {
        "file_path": fpath,
        "file_name": fname,
        "rel_path": rel_path,
        "dimensions": dimensions,
        "uncached_formula_count": uncached_formula_count,
        "is_duplicate": False,
        "duplicate_group": "",
        "_sheet_meta": sheet_meta,
    }


def validate_folder_against_profile(
    folder_path: str,
    profile: Dict[str, Any],
    progress_cb: Optional[Callable[[int, int, str], None]] = None,
) -> Dict[str, Any]:
    target_sheets = [s for s in profile.get("sheets", []) if s.get("enabled", True)]
    kv_sheet_cfg = _get_kv_sheet_cfg(profile)

    valid_files: List[Dict[str, Any]] = []
    error_files: List[Dict[str, Any]] = []
    file_metas_for_dg: List[Dict[str, Any]] = []
    dim_values_map: Dict[str, set] = {}

    if kv_sheet_cfg:
        for f in kv_sheet_cfg.get("selected_kv_fields", []):
            dim_values_map[f.get("standard_name") or f["label"]] = set()

    excel_files: List[str] = []
    for root, dirs, files in os.walk(folder_path):
        dirs[:] = [d for d in dirs if d not in ("汇总输出", "output", "__pycache__")]
        for fn in sorted(files):
            if not fn.lower().endswith(".xlsx") or fn.startswith("~$"):
                continue
            if fn.startswith(("【汇总】", "【汇总+详细】", "【汇总+明细】", "【详细】", "【明细】", "【总明细】", "【异常清单】")):
                continue
            excel_files.append(os.path.join(root, fn))

    total = len(excel_files)
    if progress_cb:
        progress_cb(0, max(1, total), f"扫描到 {total} 份底稿，正在并发核对...")

    results_ordered: List[Optional[Tuple[bool, Dict[str, Any]]]] = [None] * total
    if total <= 1:
        for idx, fpath in enumerate(excel_files):
            results_ordered[idx] = _validate_and_extract_single_file(fpath, folder_path, profile, target_sheets, kv_sheet_cfg)
            if progress_cb:
                progress_cb(idx + 1, max(1, total), f"已核对 {idx + 1}/{total}：{os.path.basename(fpath)}")
    else:
        max_workers = min(6, max(2, os.cpu_count() or 4), total)
        done_cnt = 0
        lock = threading.Lock()
        with concurrent.futures.ThreadPoolExecutor(max_workers=max_workers) as pool:
            fut_to_idx = {
                pool.submit(_validate_and_extract_single_file, fpath, folder_path, profile, target_sheets, kv_sheet_cfg): (idx, fpath)
                for idx, fpath in enumerate(excel_files)
            }
            for fut in concurrent.futures.as_completed(fut_to_idx):
                idx, fpath = fut_to_idx[fut]
                try:
                    results_ordered[idx] = fut.result()
                except Exception as e:
                    results_ordered[idx] = (False, {
                        "file_path": fpath,
                        "file_name": os.path.basename(fpath),
                        "rel_path": os.path.relpath(fpath, folder_path),
                        "error_type": "识别出错",
                        "reasons": [f"并发解析异常：{e}"],
                    })
                with lock:
                    done_cnt += 1
                    cur = done_cnt
                if progress_cb:
                    progress_cb(cur, total, f"已核对 {cur}/{total}：{os.path.basename(fpath)}")

    for item in results_ordered:
        if item is None:
            continue
        ok, payload = item
        if ok:
            smeta = payload.pop("_sheet_meta", {})
            file_metas_for_dg.append({"file_name": payload["file_name"], "sheet_meta": smeta})
            for k, v in payload["dimensions"].items():
                dim_values_map.setdefault(k, set()).add(v if v else "（未填写）")
            valid_files.append(payload)
        else:
            error_files.append(payload)

    # 跨底稿检测可降级自定义表（如中鸿的 6-车辆设备折旧与运营成本、7-物料与水电管理）
    downgraded_sheets, row_inconsistency_notices = _compute_inc_downgraded_and_notices(
        target_sheets, file_metas_for_dg
    )

    # 检测重复项目（按「项目/门店名称」或首个表头字段查重）
    primary_field = ""
    if kv_sheet_cfg:
        kv_names = [(f.get("standard_name") or f["label"]) for f in kv_sheet_cfg.get("selected_kv_fields", [])]
        primary_field = next((n for n in kv_names if "项目/门店名称" in n or "项目/门店简称" in n), kv_names[0] if kv_names else "")

    duplicate_warnings: List[Dict[str, Any]] = []
    if primary_field:
        by_name: Dict[str, List[Dict[str, Any]]] = {}
        for vf in valid_files:
            pname = clean_text(vf.get("dimensions", {}).get(primary_field, ""))
            if pname:
                by_name.setdefault(pname, []).append(vf)
        for pname, group in by_name.items():
            if len(group) >= 2:
                for vf in group:
                    vf["is_duplicate"] = True
                    vf["duplicate_group"] = pname
                duplicate_warnings.append({
                    "project_name": pname,
                    "field": primary_field,
                    "count": len(group),
                    "files": [{"file_name": x["file_name"], "rel_path": x["rel_path"], "file_path": x["file_path"]} for x in group],
                })

    # 汇总未缓存公式告警
    formula_warnings: List[Dict[str, Any]] = [
        {
            "file_name": vf["file_name"],
            "rel_path": vf["rel_path"],
            "file_path": vf["file_path"],
            "count": vf["uncached_formula_count"],
        }
        for vf in valid_files
        if vf.get("uncached_formula_count", 0) > 0
    ]

    dim_options = {k: sorted(list(vals)) for k, vals in dim_values_map.items() if vals}

    return {
        "folder_path": os.path.abspath(folder_path),
        "total_scanned": total,
        "valid_count": len(valid_files),
        "error_count": len(error_files),
        "valid_files": valid_files,
        "error_files": error_files,
        "dimension_options": dim_options,
        "duplicate_warnings": duplicate_warnings,
        "formula_warnings": formula_warnings,
        "downgraded_sheets": downgraded_sheets,
        "row_inconsistency_notices": row_inconsistency_notices,
        "primary_id_field": primary_field,
    }


def export_error_report(error_files: List[Dict[str, Any]], out_path: str) -> str:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "异常Excel清单"

    headers = ["序号", "异常类型", "出错的 Excel 文件名", "相对路径", "具体原因", "完整路径"]
    header_fill = PatternFill("solid", fgColor="991B1B")
    header_font = Font(name="微软雅黑", size=10, bold=True, color="FFFFFF")
    body_font = Font(name="微软雅黑", size=10)
    thin = Side(style="thin", color="CBD5E1")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    for c_idx, h in enumerate(headers, 1):
        cell = ws.cell(1, c_idx, h)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = border
    ws.row_dimensions[1].height = 24

    for idx, ef in enumerate(error_files, 1):
        r = idx + 1
        vals = [
            idx,
            ef.get("error_type", "表头/结构不一致"),
            ef["file_name"],
            ef.get("rel_path", ef["file_name"]),
            "\n".join(f"{i+1}. {msg}" for i, msg in enumerate(ef["reasons"])),
            ef["file_path"],
        ]
        for c_idx, v in enumerate(vals, 1):
            cell = ws.cell(r, c_idx, v)
            cell.font = body_font
            cell.border = border
            cell.alignment = Alignment(vertical="top", wrap_text=(c_idx == 5))

    for i, w in enumerate([8, 16, 36, 32, 66, 52], 1):
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.freeze_panes = "A2"

    os.makedirs(os.path.dirname(os.path.abspath(out_path)), exist_ok=True)
    wb.save(out_path)
    return out_path


# ------------------------- 单个合规底稿数据读取 -------------------------

def load_project_data(file_path: str, profile: Dict[str, Any]) -> Dict[str, Any]:
    ckey = _cache_key_for_file(file_path, profile)
    cached = _get_project_cache(ckey)
    if cached is not None:
        return cached

    wb_f = openpyxl.load_workbook(file_path, data_only=False)
    wb_v = openpyxl.load_workbook(file_path, data_only=True)
    try:
        kv_sheet_cfg = _get_kv_sheet_cfg(profile)
        dimensions: Dict[str, str] = {}
        if kv_sheet_cfg:
            kv_name = kv_sheet_cfg["sheet_name"]
            actual_kv = kv_name if kv_name in wb_f.sheetnames else next(
                (n for n in wb_f.sheetnames if n.strip() == kv_name.strip()), None
            )
            if actual_kv:
                dimensions = extract_kv_from_sheet(wb_v[actual_kv], kv_sheet_cfg.get("selected_kv_fields", []))

        target_sheets = [s for s in profile.get("sheets", []) if s.get("enabled", True)]
        values: Dict[str, Dict[str, Dict[Tuple[str, str], Any]]] = {}
        dynamic_rows: Dict[str, List[Dict[str, Any]]] = {}
        dynamic_col_defs: Dict[str, List[Dict[str, Any]]] = {}
        sheet_meta: Dict[str, Dict[str, Any]] = {}

        for s_cfg in target_sheets:
            if s_cfg["sheet_type"] == "kv_form":
                continue
            sname = s_cfg["sheet_name"]
            merge_basis = s_cfg.get("merge_basis", "auto") or "auto"
            allow_dg = (merge_basis == "list_only") or (merge_basis == "auto" and _is_downgrade_eligible_sheet(s_cfg))
            actual_sname = sname if sname in wb_f.sheetnames else next(
                (n for n in wb_f.sheetnames if n.strip() == sname.strip()), None
            )
            if not actual_sname:
                if allow_dg:
                    dynamic_rows[sname] = []
                    dynamic_col_defs[sname] = []
                    sheet_meta[sname] = {"empty_table": True, "mismatch": True, "extra_cols": [], "record_count": 0}
                continue

            ws_f = wb_f[actual_sname]
            ws_v = wb_v[actual_sname]
            detected = detect_sheet(ws_f, ws_v)
            base_tables = [t for t in s_cfg.get("tables", []) if t.get("enabled", True)]
            values[sname] = {}

            if allow_dg:
                all_cdefs: List[Dict[str, Any]] = []
                all_recs: List[Dict[str, Any]] = []
                seen_fp = set()
                for dt_any in detected.tables:
                    cd_list, recs = _extract_inc_dynamic_rows(ws_f, ws_v, dt_any)
                    for cd in cd_list:
                        if cd["full_path"] not in seen_fp:
                            seen_fp.add(cd["full_path"])
                            all_cdefs.append(cd)
                    all_recs.extend(recs)
                dynamic_col_defs[sname] = all_cdefs
                dynamic_rows[sname] = all_recs
                sheet_meta[sname] = {"empty_table": len(detected.tables) == 0, "mismatch": False, "extra_cols": [], "record_count": len(all_recs)}
                if merge_basis == "list_only":
                    continue

            for bt, dt in zip(base_tables, detected.tables):
                tid = bt["table_id"]
                if merge_basis != "auto":
                    _, custom_vals, _ = _extract_table_by_custom_basis(
                        ws_f, ws_v, bt, dt, merge_basis, f"「{sname}」"
                    )
                    values[sname][tid] = custom_vals
                    continue
                tbl_vals: Dict[Tuple[str, str], Any] = {}
                col_lookup = {c.full_path: c.col_idx for c in dt.columns}
                base_rows_meta = bt.get("all_rows", bt.get("selected_rows", []))
                base_norm_map = {
                    _norm_row_key_for_match(r["row_key"]): r["row_key"]
                    for r in base_rows_meta if not r.get("is_section_only") and not r.get("code")
                }
                row_lookup = {}
                for r in dt.rows:
                    raw_k = r.code if r.code else r.row_key
                    if not r.code and raw_k not in base_norm_map.values():
                        nk = _norm_row_key_for_match(raw_k)
                        if nk in base_norm_map:
                            raw_k = base_norm_map[nk]
                    row_lookup[raw_k] = r.row_idx

                for r_key, r_idx in row_lookup.items():
                    for c_path, c_idx in col_lookup.items():
                        v = ws_v.cell(r_idx, c_idx).value
                        if v is None:
                            vf = ws_f.cell(r_idx, c_idx).value
                            if is_number(vf):
                                v = vf
                        tbl_vals[(r_key, c_path)] = v
                values[sname][tid] = tbl_vals

        data = {
            "file_path": file_path,
            "file_name": os.path.basename(file_path),
            "dimensions": dimensions,
            "values": values,
            "dynamic_rows": dynamic_rows,
            "dynamic_col_defs": dynamic_col_defs,
            "sheet_meta": sheet_meta,
            "uncached_formula_count": 0,
        }
        _put_project_cache(ckey, data)
        return data
    finally:
        try:
            wb_f.close()
        except Exception:
            pass
        try:
            wb_v.close()
        except Exception:
            pass


def _project_display_name(p: Dict[str, Any], primary_id_field: str) -> str:
    if primary_id_field:
        v = clean_text(p.get("dimensions", {}).get(primary_id_field, ""))
        if v:
            return v
    return os.path.splitext(p["file_name"])[0]


# ------------------------- 汇总 Sheet（支持常规同模板 & 单 Sheet 转置） -------------------------

def _write_transposed_summary_sheet(
    ws,
    s_cfg: Dict[str, Any],
    projects: List[Dict[str, Any]],
) -> None:
    """
    当用户对某张「汇总 Sheet」点了「转置」按钮时：
    行 = 勾选的列标题（期间/口径），列 = 勾选的行标题（科目），写入汇总后的合并数值（比率行动态计算）。
    """
    sname = s_cfg["sheet_name"]
    thin = Side(style="thin", color="CBD5E1")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    hdr_fill = PatternFill("solid", fgColor="1E3A8A")
    sub_fill = PatternFill("solid", fgColor="EFF6FF")
    zebra_fill = PatternFill("solid", fgColor="F8FAFC")
    h_font = Font(name="微软雅黑", size=10, bold=True, color="FFFFFF")
    sub_font = Font(name="微软雅黑", size=9.5, bold=True, color="1E3A8A")
    b_font = Font(name="微软雅黑", size=10)

    cur_row = 1
    for bt in [t for t in s_cfg.get("tables", []) if t.get("enabled", True)]:
        tid = bt["table_id"]
        all_rows = bt.get("all_rows", bt.get("selected_rows", []))
        sel_rows = bt.get("selected_rows") or [r for r in all_rows if not r.get("is_section_only") and not r.get("is_placeholder")]
        sel_cols = [c for c in (bt.get("selected_columns") or bt.get("all_columns", [])) if c.get("role") == "metric"]
        if not sel_rows or not sel_cols:
            continue

        # 表头第 1 行：科目名称；第 2 行：科目序号
        ws.cell(cur_row, 1, f"{bt['title']}（转置汇总）" if len(s_cfg.get("tables", [])) > 1 else "列标题（口径）")
        ws.cell(cur_row + 1, 1, "科目序号")
        for j, rm in enumerate(sel_rows, 2):
            ws.cell(cur_row, j, rm.get("standard_name") or rm.get("full_path"))
            ws.cell(cur_row + 1, j, rm.get("code") or "—")

        for c_i in range(1, len(sel_rows) + 2):
            c1 = ws.cell(cur_row, c_i)
            c1.fill = hdr_fill; c1.font = h_font; c1.border = border
            c1.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            c2 = ws.cell(cur_row + 1, c_i)
            c2.fill = sub_fill; c2.font = sub_font; c2.border = border
            c2.alignment = Alignment(horizontal="center", vertical="center")
        ws.row_dimensions[cur_row].height = 30
        ws.row_dimensions[cur_row + 1].height = 20

        # 登记科目列索引用于比率重算
        row_key_to_col = {(rm.get("code") or rm["row_key"]): j for j, rm in enumerate(sel_rows, 2)}

        r_ptr = cur_row + 2
        for cm in sel_cols:
            c_path = cm["full_path"]
            ws.cell(r_ptr, 1, cm.get("standard_name") or c_path)
            ws.cell(r_ptr, 1).font = b_font
            ws.cell(r_ptr, 1).border = border
            ws.cell(r_ptr, 1).alignment = Alignment(horizontal="left", vertical="center")
            if r_ptr % 2 == 1:
                ws.cell(r_ptr, 1).fill = zebra_fill

            for j, rm in enumerate(sel_rows, 2):
                r_key = rm["code"] if rm.get("code") else rm["row_key"]
                r_name = rm.get("full_path", "")
                cell = ws.cell(r_ptr, j)
                cell.font = b_font
                cell.border = border
                if r_ptr % 2 == 1:
                    cell.fill = zebra_fill

                if is_ratio_label(r_name):
                    rule = _find_matching_rate_rule(rm, all_rows)
                    if rule:
                        num_m, den_m, num_fmt = rule
                        nk = num_m["code"] if num_m.get("code") else num_m["row_key"]
                        dk = den_m["code"] if den_m.get("code") else den_m["row_key"]
                        if nk in row_key_to_col and dk in row_key_to_col:
                            n_let = get_column_letter(row_key_to_col[nk])
                            d_let = get_column_letter(row_key_to_col[dk])
                            cell.value = f'=IFERROR({n_let}{r_ptr}/{d_let}{r_ptr},"")'
                        else:
                            sn = sum(to_float(p["values"].get(sname, {}).get(tid, {}).get((nk, c_path))) or 0.0 for p in projects)
                            sd = sum(to_float(p["values"].get(sname, {}).get(tid, {}).get((dk, c_path))) or 0.0 for p in projects)
                            cell.value = round(sn / sd, 6) if sd != 0 else ""
                        cell.number_format = num_fmt
                    else:
                        cell.value = "/"
                    cell.alignment = Alignment(horizontal="right", vertical="center")
                elif is_ratio_label(c_path):
                    cell.value = "/"
                    cell.alignment = Alignment(horizontal="center", vertical="center")
                else:
                    total = sum(to_float(p["values"].get(sname, {}).get(tid, {}).get((r_key, c_path))) or 0.0 for p in projects)
                    cell.value = round(total, 6)
                    cell.number_format = "#,##0.00"
                    cell.alignment = Alignment(horizontal="right", vertical="center")
            ws.row_dimensions[r_ptr].height = 21
            r_ptr += 1

        cur_row = r_ptr + 2

    ws.column_dimensions["A"].width = 28
    for c_i in range(2, ws.max_column + 1):
        ws.column_dimensions[get_column_letter(c_i)].width = 18
    ws.freeze_panes = "B3"
    if ws.max_row >= 2 and ws.max_column >= 1:
        ws.auto_filter.ref = f"A2:{get_column_letter(ws.max_column)}{ws.max_row}"


def _write_inc_downgraded_listing_sheet(
    ws,
    s_cfg: Dict[str, Any],
    dim_fields: List[str],
    projects: List[Dict[str, Any]],
    downgrade_info: Optional[Dict[str, Any]] = None,
    skip_empty_rows: bool = False,
) -> None:
    """
    将孵化板块中发生明细行/列不一致的单位自定义表（如 6-车辆设备折旧与运营成本、7-物料与水电管理）
    自动降级输出为规范的「罗列表」：
    - 第 1 行固定写明原因：说明：由于明细中行数不一致，无法生成加总表，只能生成罗列表（...）
    - 列头自动取基准列与各底稿新增列（如 GPS、车牌号、其他费用）的有序并集。
    - 保留表头筛选与冻结窗格。
    """
    sname = s_cfg["sheet_name"]
    reason_text = (downgrade_info or {}).get("reason") or INC_DOWNGRADE_REASON
    detail_text = (downgrade_info or {}).get("detail") or ""

    # 收集有序并集列（基准列优先 + 各底稿扩展列追加在右侧）
    union_cols: List[Dict[str, Any]] = []
    seen_fp = set()
    for bt in s_cfg.get("tables", []):
        if not bt.get("enabled", True):
            continue
        for c in bt.get("all_columns", bt.get("selected_columns", [])):
            fp = c.get("full_path", "")
            if not fp or _is_aux_check_col_path(fp) or fp in seen_fp:
                continue
            seen_fp.add(fp)
            union_cols.append({
                "full_path": fp,
                "levels": c.get("levels") or [p.strip() for p in fp.split(" > ") if p.strip()] or [fp],
                "role": c.get("role", "metric"),
            })
    for p in projects:
        for cd in p.get("dynamic_col_defs", {}).get(sname, []):
            fp = cd.get("full_path", "")
            if not fp or _is_aux_check_col_path(fp) or fp in seen_fp:
                continue
            seen_fp.add(fp)
            union_cols.append({
                "full_path": fp,
                "levels": cd.get("levels") or [p.strip() for p in fp.split(" > ") if p.strip()] or [fp],
                "role": cd.get("role", "metric"),
            })

    if not union_cols:
        ws.cell(1, 1, f"说明：{reason_text}")
        return

    left_headers = list(dim_fields)
    n_left = len(left_headers)
    n_total = n_left + len(union_cols)

    # 1. 第 1 行：醒目琥珀色降级原因横幅
    banner_txt = reason_text if reason_text.startswith("说明：") else f"说明：{reason_text}"
    if detail_text:
        banner_txt = f"{banner_txt}（{detail_text}）"
    ws.cell(1, 1, banner_txt)
    if n_total > 1:
        ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=n_total)
    b_fill = PatternFill("solid", fgColor="FEF3C7")
    b_font_hdr = Font(name="微软雅黑", size=10, bold=True, color="92400E")
    b_side = Side(style="thin", color="F59E0B")
    b_border = Border(left=b_side, right=b_side, top=b_side, bottom=b_side)
    for ci in range(1, n_total + 1):
        c = ws.cell(1, ci)
        c.fill = b_fill; c.font = b_font_hdr; c.border = b_border
        c.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
    ws.row_dimensions[1].height = 26

    # 2. 第 2 行起：多级合并列头
    thin = Side(style="thin", color="CBD5E1")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    left_fill = PatternFill("solid", fgColor="1E3A8A")
    right_fill = PatternFill("solid", fgColor="2563EB")
    sub_fill = PatternFill("solid", fgColor="1D4ED8")
    h_font = Font(name="微软雅黑", size=10, bold=True, color="FFFFFF")

    norm_levels = [c["levels"] for c in union_cols]
    max_depth = max([1] + [len(lv) for lv in norm_levels])
    start_row = 2
    end_hdr_row = start_row + max_depth - 1

    for i, lh in enumerate(left_headers, 1):
        ws.cell(start_row, i, lh)
        if max_depth > 1:
            ws.merge_cells(start_row=start_row, start_column=i, end_row=end_hdr_row, end_column=i)
        for rr in range(start_row, end_hdr_row + 1):
            cell = ws.cell(rr, i)
            cell.fill = left_fill; cell.font = h_font; cell.border = border
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

    for d in range(max_depth):
        rr = start_row + d
        ws.row_dimensions[rr].height = 24 if max_depth > 1 else 30
        j = 0
        while j < len(union_cols):
            lvs = norm_levels[j]
            if d >= len(lvs):
                j += 1; continue
            txt = lvs[d]
            is_leaf = (d == len(lvs) - 1)
            row_span = (max_depth - d) if is_leaf else 1
            col_span = 1
            if not is_leaf:
                pkey = tuple(lvs[: d + 1])
                while (
                    j + col_span < len(union_cols)
                    and len(norm_levels[j + col_span]) > d + 1
                    and tuple(norm_levels[j + col_span][: d + 1]) == pkey
                ):
                    col_span += 1
            cs = n_left + j + 1
            ce = cs + col_span - 1
            re_r = rr + row_span - 1
            ws.cell(rr, cs, txt)
            if col_span > 1 or row_span > 1:
                ws.merge_cells(start_row=rr, start_column=cs, end_row=re_r, end_column=ce)
            for rrr in range(rr, re_r + 1):
                for ccc in range(cs, ce + 1):
                    cell = ws.cell(rrr, ccc)
                    cell.fill = right_fill if d == 0 else sub_fill
                    cell.font = h_font; cell.border = border
                    cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            j += col_span

    # 3. 写入全部底稿有效明细行
    body_font = Font(name="微软雅黑", size=10)
    proj_alt_fill = PatternFill("solid", fgColor="F8FAFC")
    cur_r = end_hdr_row + 1

    for p_idx, p in enumerate(projects):
        use_alt = (p_idx % 2 == 1)
        recs = p.get("dynamic_rows", {}).get(sname, [])
        for rec in recs:
            if skip_empty_rows:
                has_nz = False
                for cd in union_cols:
                    if cd.get("role") != "metric":
                        continue
                    num_chk = to_float(rec.get(cd["full_path"]))
                    if num_chk is not None and abs(num_chk) > 1e-9:
                        has_nz = True
                        break
                if not has_nz:
                    continue
            ci = 1
            for dname in left_headers:
                ws.cell(cur_r, ci, p.get("dimensions", {}).get(dname, ""))
                ci += 1
            for cd in union_cols:
                val = rec.get(cd["full_path"])
                cell = ws.cell(cur_r, ci)
                num = to_float(val) if cd.get("role") == "metric" else None
                if num is not None:
                    cell.value = num
                    cell.number_format = "0.00%" if is_ratio_label(cd["full_path"]) else "#,##0.00"
                    cell.alignment = Alignment(horizontal="right", vertical="center")
                else:
                    cell.value = "" if val in ERROR_STRINGS or val is None else val
                    cell.alignment = Alignment(horizontal="left", vertical="center")
                ci += 1
            ws.row_dimensions[cur_r].height = 20
            for cc in range(1, n_total + 1):
                cell = ws.cell(cur_r, cc)
                cell.font = body_font; cell.border = border
                if use_alt:
                    cell.fill = proj_alt_fill
                if cc <= n_left:
                    cell.alignment = Alignment(horizontal="left", vertical="center")
            cur_r += 1

    for cc in range(1, n_total + 1):
        ws.column_dimensions[get_column_letter(cc)].width = 18 if cc <= n_left else 16
    ws.freeze_panes = f"{get_column_letter(min(n_left + 1, n_total + 1))}{end_hdr_row + 1}"
    if n_total >= 1:
        ws.auto_filter.ref = f"A{end_hdr_row}:{get_column_letter(n_total)}{max(end_hdr_row, cur_r - 1)}"


def _append_inc_downgrade_audit_notes(
    wb: openpyxl.Workbook,
    downgraded_sheets: Dict[str, Dict[str, Any]],
) -> None:
    if not downgraded_sheets or "合并说明" not in wb.sheetnames:
        return
    ws = wb["合并说明"]
    cur_r = ws.max_row + 2
    thin = Side(style="thin", color="CBD5E1")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    h_fill = PatternFill("solid", fgColor="92400E")
    h_font = Font(name="微软雅黑", size=10, bold=True, color="FFFFFF")
    b_font = Font(name="微软雅黑", size=10)
    warn_fill = PatternFill("solid", fgColor="FEF3C7")

    ws.cell(cur_r, 1, "四、明细行不一致自动降级为罗列表说明").font = Font(name="微软雅黑", size=11, bold=True, color="92400E")
    ws.row_dimensions[cur_r].height = 24
    cur_r += 1

    for ci, h in enumerate(["工作表名称", "处理方式", "原因说明", "检测详情"], 1):
        c = ws.cell(cur_r, ci, h)
        c.fill = h_fill; c.font = h_font; c.border = border
        c.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[cur_r].height = 22
    cur_r += 1

    for sn, info in downgraded_sheets.items():
        for ci, v in enumerate([sn, info.get("mode_label", "自动降级为罗列表"), info.get("reason", INC_DOWNGRADE_REASON), info.get("detail", "")], 1):
            c = ws.cell(cur_r, ci, v)
            c.font = b_font; c.border = border; c.fill = warn_fill
            c.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
        ws.row_dimensions[cur_r].height = 22
        cur_r += 1


def build_same_template_workbook(
    baseline_xlsx: str,
    profile: Dict[str, Any],
    projects: List[Dict[str, Any]],
    scope_label: str,
    summary_sheet_opts: Optional[Dict[str, Dict[str, Any]]] = None,
    leaf_tracker: Optional[Dict[str, List[Dict[str, Any]]]] = None,
    downgraded_sheets: Optional[Dict[str, Dict[str, Any]]] = None,
    dim_fields: Optional[List[str]] = None,
    skip_empty_detail_rows: bool = False,
    listed_out: Optional[set] = None,
) -> Tuple[openpyxl.Workbook, set]:
    """
    构建同模板汇总工作簿。
    summary_sheet_opts: {sheet_name: {"enabled": bool, "transposed": bool}}
    返回 (Workbook, transposed_sheet_names_set)
    """
    wb = openpyxl.load_workbook(baseline_xlsx, data_only=False)
    opts = summary_sheet_opts or {}
    dg_map = downgraded_sheets or {}

    all_profile_sheets = list(profile.get("sheets", []))
    kv_cfg = _get_kv_sheet_cfg(profile)
    if kv_cfg and not any(s["sheet_name"] == kv_cfg["sheet_name"] for s in all_profile_sheets):
        all_profile_sheets.insert(0, kv_cfg)

    chosen_dims = list(dim_fields or [])
    if not chosen_dims and kv_cfg:
        chosen_dims = [
            (f.get("standard_name") or f["label"])
            for f in kv_cfg.get("selected_kv_fields", [])[:3]
        ]

    keep_names = set()
    for s in all_profile_sheets:
        sn = s["sheet_name"]
        if sn in opts:
            if opts[sn].get("enabled", False):
                keep_names.add(sn.strip())
        elif s.get("enabled", True):
            keep_names.add(sn.strip())

    for existing in list(wb.sheetnames):
        if existing.strip() not in keep_names:
            del wb[existing]

    transposed_names: set = set()

    for s_cfg in all_profile_sheets:
        sname = s_cfg["sheet_name"]
        if sname.strip() not in keep_names:
            continue
        actual_sname = sname if sname in wb.sheetnames else next(
            (n for n in wb.sheetnames if n.strip() == sname.strip()), None
        )
        if not actual_sname:
            continue

        # 降级为罗列表的自定义表 -> 直接替换为带原因说明的罗列表，跳过迷你图复制与重复详细页
        if sname in dg_map and s_cfg["sheet_type"] != "kv_form":
            idx_pos = wb.sheetnames.index(actual_sname)
            del wb[actual_sname]
            ws_dg = wb.create_sheet(actual_sname, idx_pos)
            _write_inc_downgraded_listing_sheet(
                ws_dg, s_cfg, chosen_dims, projects,
                downgrade_info=dg_map.get(sname),
                skip_empty_rows=skip_empty_detail_rows,
            )
            transposed_names.add(actual_sname.strip())
            if listed_out is not None:
                listed_out.add(actual_sname.strip())
            continue

        is_tr = bool(opts.get(sname, {}).get("transposed", False))
        if is_tr and s_cfg["sheet_type"] != "kv_form":
            # 替换成转置汇总 Sheet
            idx_pos = wb.sheetnames.index(actual_sname)
            del wb[actual_sname]
            ws_tr = wb.create_sheet(actual_sname, idx_pos)
            _write_transposed_summary_sheet(ws_tr, s_cfg, projects)
            transposed_names.add(actual_sname.strip())
            continue

        ws = wb[actual_sname]

        if s_cfg["sheet_type"] == "kv_form":
            for f in s_cfg.get("selected_kv_fields", []):
                key = f.get("standard_name") or f["label"]
                coord = f["value_coord"]
                vals = [p["dimensions"].get(key, "") for p in projects]
                non_empty = sorted(set(v for v in vals if v))
                if "项目/门店名称" in f["label"]:
                    ws[coord].value = f"【汇总】{scope_label}（共{len(projects)}份底稿）"
                elif "项目编号" in f["label"]:
                    ws[coord].value = f"SUMMARY-{len(projects)}"
                elif len(non_empty) == 1:
                    ws[coord].value = non_empty[0]
                elif len(non_empty) > 1:
                    ws[coord].value = "、".join(non_empty[:3]) + (f" 等{len(non_empty)}项" if len(non_empty) > 3 else "")
                else:
                    ws[coord].value = ""
            continue

        base_tables = [t for t in s_cfg.get("tables", []) if t.get("enabled", True)]
        for bt in base_tables:
            tid = bt["table_id"]
            all_cols = bt.get("all_columns", bt.get("selected_columns", []))
            all_rows = bt.get("all_rows", bt.get("selected_rows", []))

            month_cols = [
                c["col_idx"] for c in all_cols
                if c.get("role") == "metric" and ("月度分解" in c["full_path"] or re.search(r"(?:^|> )(?:1[0-2]|[1-9])月?$", c["full_path"]))
            ]
            month_start_let = get_column_letter(min(month_cols)) if len(month_cols) >= 12 else None
            month_end_let = get_column_letter(max(month_cols)) if len(month_cols) >= 12 else None

            for r_meta in all_rows:
                if r_meta.get("is_section_only"):
                    continue
                r_idx = r_meta["row_idx"]
                r_key = r_meta["code"] if r_meta.get("code") else r_meta["row_key"]
                r_name = r_meta.get("full_path", "")
                row_is_ratio = is_ratio_label(r_name)
                row_force_sum = is_force_sum_row(r_name)
                rate_rule = _find_matching_rate_rule(r_meta, all_rows) if row_is_ratio else None

                for c_meta in all_cols:
                    if c_meta.get("role") != "metric":
                        continue
                    c_idx = c_meta["col_idx"]
                    c_let = get_column_letter(c_idx)
                    c_path = c_meta["full_path"]
                    col_is_ratio = is_ratio_label(c_path)
                    col_keep_f = is_keep_formula_col(c_path)

                    tmpl_cell = ws.cell(r_idx, c_idx)
                    tmpl_val = tmpl_cell.value
                    has_formula = isinstance(tmpl_val, str) and tmpl_val.startswith("=")
                    has_broken_ref = has_formula and ("#REF!" in tmpl_val)

                    if row_is_ratio:
                        if col_is_ratio:
                            if "占收比" in c_path:
                                tmpl_cell.value = "/"
                            elif has_formula and not has_broken_ref:
                                continue
                            else:
                                tmpl_cell.value = None
                            continue
                        if rate_rule is not None:
                            num_meta, den_meta, num_fmt = rate_rule
                            is_valid_div = (
                                has_formula and not has_broken_ref
                                and ("/" in tmpl_val) and ("SUM(" not in tmpl_val.upper())
                            )
                            if not is_valid_div:
                                tmpl_cell.value = f'=IFERROR({c_let}{num_meta["row_idx"]}/{c_let}{den_meta["row_idx"]},"")'
                                tmpl_cell.number_format = num_fmt
                            continue
                        else:
                            if not has_formula:
                                tmpl_cell.value = None
                            continue

                    if col_is_ratio:
                        if has_formula and not has_broken_ref:
                            continue
                        tmpl_cell.value = None
                        continue

                    if row_force_sum:
                        if ("预算合计" in c_path or "年度合计" in c_path) and month_start_let and month_end_let:
                            total_m = 0.0
                            has_m = False
                            for p in projects:
                                num = to_float(p["values"].get(sname, {}).get(tid, {}).get((r_key, c_path)))
                                if num is not None:
                                    total_m += num
                                    has_m = True
                            has_month_vals = any(
                                to_float(p["values"].get(sname, {}).get(tid, {}).get((r_key, mc["full_path"]))) not in (None, 0.0)
                                for p in projects
                                for mc in all_cols if mc["col_idx"] in month_cols
                            )
                            if has_month_vals:
                                tmpl_cell.value = f"=SUM({month_start_let}{r_idx}:{month_end_let}{r_idx})"
                            elif has_m:
                                tmpl_cell.value = round(total_m, 6)
                            else:
                                tmpl_cell.value = f"=SUM({month_start_let}{r_idx}:{month_end_let}{r_idx})"
                            continue
                        if col_keep_f and has_formula and not has_broken_ref:
                            continue
                        total = 0.0
                        has_num = False
                        for p in projects:
                            num = to_float(p["values"].get(sname, {}).get(tid, {}).get((r_key, c_path)))
                            if num is not None:
                                total += num
                                has_num = True
                        tmpl_cell.value = round(total, 6) if has_num else 0
                        if leaf_tracker is not None:
                            leaf_tracker.setdefault(sname, []).append({
                                "sheet_actual": actual_sname,
                                "row_idx": r_idx,
                                "col_idx": c_idx,
                                "tid": tid,
                                "table_title": bt["title"],
                                "r_key": r_key,
                                "r_code": r_meta.get("code", ""),
                                "r_name": r_meta.get("standard_name") or r_meta.get("full_path") or r_key,
                                "c_path": c_path,
                            })
                        continue

                    if has_formula:
                        continue

                    total = 0.0
                    has_num = False
                    for p in projects:
                        raw = p["values"].get(sname, {}).get(tid, {}).get((r_key, c_path))
                        num = to_float(raw)
                        if num is not None:
                            total += num
                            has_num = True
                    if has_num:
                        tmpl_cell.value = round(total, 6)
                        if leaf_tracker is not None:
                            leaf_tracker.setdefault(sname, []).append({
                                "sheet_actual": actual_sname,
                                "row_idx": r_idx,
                                "col_idx": c_idx,
                                "tid": tid,
                                "table_title": bt["title"],
                                "r_key": r_key,
                                "r_code": r_meta.get("code", ""),
                                "r_name": r_meta.get("standard_name") or r_meta.get("full_path") or r_key,
                                "c_path": c_path,
                            })
                    elif tmpl_val != "/":
                        tmpl_cell.value = None
                        if leaf_tracker is not None:
                            leaf_tracker.setdefault(sname, []).append({
                                "sheet_actual": actual_sname,
                                "row_idx": r_idx,
                                "col_idx": c_idx,
                                "tid": tid,
                                "table_title": bt["title"],
                                "r_key": r_key,
                                "r_code": r_meta.get("code", ""),
                                "r_name": r_meta.get("standard_name") or r_meta.get("full_path") or r_key,
                                "c_path": c_path,
                            })

            # 统一规整数值格对齐与字体，消除原底稿中部分行左对齐/斜体/General格式混杂导致的歪扭问题
            for r_meta in all_rows:
                if r_meta.get("is_section_only"):
                    continue
                r_idx = r_meta["row_idx"]
                r_is_ratio = is_ratio_label(r_meta.get("full_path", ""))
                for c_meta in all_cols:
                    if c_meta.get("role") != "metric":
                        continue
                    c_idx = c_meta["col_idx"]
                    cell = ws.cell(r_idx, c_idx)
                    val = cell.value
                    if val is None or val == "/":
                        continue
                    is_num_or_formula = is_number(val) or (isinstance(val, str) and val.startswith("="))
                    if is_num_or_formula:
                        # 保留原字体名称/字号/加粗/颜色，仅消除意外斜体
                        f_old = cell.font
                        if f_old and f_old.italic:
                            cell.font = Font(
                                name=f_old.name,
                                size=f_old.size,
                                bold=f_old.bold,
                                italic=False,
                                color=f_old.color,
                                underline=f_old.underline,
                            )
                        # 统一数值右对齐、垂直居中
                        al_old = cell.alignment
                        cell.alignment = Alignment(
                            horizontal="right",
                            vertical="center",
                            wrap_text=al_old.wrap_text if al_old else False,
                        )
                        # 原格为 General 且非比率格时统一千分位两位小数，与月度列一致
                        if (not cell.number_format or cell.number_format == "General") and not r_is_ratio and not is_ratio_label(c_meta.get("full_path", "")):
                            cell.number_format = "#,##0.00"

        # 为汇总表表头加上 Excel 自动筛选（单表或多子表首表）
        if base_tables:
            first_t = base_tables[0]
            all_c = first_t.get("all_columns", [])
            if all_c:
                c_min = min(c["col_idx"] for c in all_c)
                c_max = max(c["col_idx"] for c in all_c)
                h_end = first_t.get("header_end_row", 1)
                d_end = first_t.get("data_end_row", ws.max_row)
                if d_end >= h_end:
                    ws.auto_filter.ref = f"{get_column_letter(c_min)}{h_end}:{get_column_letter(c_max)}{d_end}"

    wb.calculation.calcMode = "auto"
    wb.calculation.fullCalcOnLoad = True
    return wb, transposed_names


# ------------------------- 详细 Sheet（支持每 Sheet 独立勾选与转置） -------------------------

def _unique_sheet_title(wb: openpyxl.Workbook, desired: str) -> str:
    clean = re.sub(r'[\[\]:*?/\\]', "", desired)[:31]
    if clean not in wb.sheetnames:
        return clean
    i = 2
    while True:
        cand = f"{clean[:28]}_{i}"
        if cand not in wb.sheetnames:
            return cand
        i += 1


def _write_multi_level_header(
    ws,
    left_headers: List[str],
    right_cols: List[Dict[str, Any]],
) -> int:
    """
    在详细表顶部写入「左侧维度/标识列 + 右侧原表多级合并列头」，返回表头占用的总行数（header_rows）。
    """
    thin = Side(style="thin", color="CBD5E1")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    left_fill = PatternFill("solid", fgColor="1E3A8A")
    right_fill = PatternFill("solid", fgColor="2563EB")
    sub_fill = PatternFill("solid", fgColor="1D4ED8")
    h_font = Font(name="微软雅黑", size=10, bold=True, color="FFFFFF")

    norm_levels = []
    for c in right_cols:
        lvs = c.get("levels")
        if not lvs:
            fp = c.get("standard_name") or c.get("full_path") or ""
            lvs = [p.strip() for p in fp.split(" > ") if p.strip()] or [fp]
        norm_levels.append(lvs)

    max_depth = max([1] + [len(lv) for lv in norm_levels])
    n_left = len(left_headers)

    # 左侧列纵向合并 max_depth 行
    for i, lh in enumerate(left_headers, 1):
        ws.cell(1, i, lh)
        if max_depth > 1:
            ws.merge_cells(start_row=1, start_column=i, end_row=max_depth, end_column=i)
        for r in range(1, max_depth + 1):
            cell = ws.cell(r, i)
            cell.fill = left_fill
            cell.font = h_font
            cell.border = border
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

    # 右侧列按原始多级表头合并
    for d in range(max_depth):
        r = d + 1
        ws.row_dimensions[r].height = 24 if max_depth > 1 else 32
        j = 0
        while j < len(right_cols):
            lvs = norm_levels[j]
            if d >= len(lvs):
                j += 1
                continue
            txt = lvs[d]
            is_leaf = (d == len(lvs) - 1)
            row_span = (max_depth - d) if is_leaf else 1
            col_span = 1
            if not is_leaf:
                pkey = tuple(lvs[: d + 1])
                while (
                    j + col_span < len(right_cols)
                    and len(norm_levels[j + col_span]) > d + 1
                    and tuple(norm_levels[j + col_span][: d + 1]) == pkey
                ):
                    col_span += 1
            c_start = n_left + j + 1
            c_end = c_start + col_span - 1
            r_end = r + row_span - 1
            ws.cell(r, c_start, txt)
            if col_span > 1 or row_span > 1:
                ws.merge_cells(start_row=r, start_column=c_start, end_row=r_end, end_column=c_end)
            for rr in range(r, r_end + 1):
                for cc in range(c_start, c_end + 1):
                    cell = ws.cell(rr, cc)
                    cell.fill = right_fill if d == 0 else sub_fill
                    cell.font = h_font
                    cell.border = border
                    cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            j += col_span

    return max_depth


def _write_stacked_detail_sheet(
    ws,
    s_cfg: Dict[str, Any],
    dim_fields: List[str],
    projects: List[Dict[str, Any]],
    skip_empty_rows: bool = False,
) -> Optional[Dict[str, Any]]:
    """
    常规明细表（不汇总，按单位/项目依次向下新增堆叠列示）：
    - 列标题 = [附带表头字段] + ([子表]) + [科目序号] + [行标题（科目）] + [原表选中的多级列标题]
    - 行数据 = 项目1的全部选中科目行 -> 紧接着项目2的全部选中科目行 -> ...
    返回该明细表的列位置元数据（供汇总表可选 SUMIFS 公式联动使用）。
    """
    sname = s_cfg["sheet_name"]
    enabled_tables = [t for t in s_cfg.get("tables", []) if t.get("enabled", True)]
    if not enabled_tables:
        return None
    multi_t = len(enabled_tables) > 1

    # 收集选中列（单表按原表顺序保留多级表头；多子表按列路径去重并集）
    union_cols: List[Dict[str, Any]] = []
    seen_cpath = set()
    has_any_code = False
    for bt in enabled_tables:
        for rm in bt.get("selected_rows", []):
            if rm.get("code"):
                has_any_code = True
        for cm in bt.get("selected_columns", []):
            if cm.get("role") != "metric" or "趋势" in cm.get("full_path", ""):
                continue
            cp = cm["full_path"]
            if cp not in seen_cpath:
                seen_cpath.add(cp)
                union_cols.append(cm)

    if not union_cols:
        return None

    left_headers = list(dim_fields)
    subtable_col: Optional[int] = None
    code_col: Optional[int] = None
    if multi_t:
        left_headers.append("子表")
        subtable_col = len(left_headers)
    if has_any_code:
        left_headers.append("科目序号")
        code_col = len(left_headers)
    left_headers.append("科目")
    name_col = len(left_headers)

    hdr_rows = _write_multi_level_header(ws, left_headers, union_cols)
    n_left = len(left_headers)
    n_total = n_left + len(union_cols)
    metric_col_map = {cm["full_path"]: n_left + idx + 1 for idx, cm in enumerate(union_cols)}

    thin = Side(style="thin", color="CBD5E1")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    b_font = Font(name="微软雅黑", size=10)
    proj_alt_fill = PatternFill("solid", fgColor="F8FAFC")

    cur_r = hdr_rows + 1
    for p_idx, p in enumerate(projects):
        use_alt = (p_idx % 2 == 1)
        for bt in enabled_tables:
            tid = bt["table_id"]
            tbl_vals = p["values"].get(sname, {}).get(tid, {})
            for rm in bt.get("selected_rows", []):
                if rm.get("is_section_only"):
                    continue
                r_key = rm["code"] if rm.get("code") else rm["row_key"]
                r_name = rm.get("standard_name") or rm.get("full_path") or r_key
                r_is_ratio = is_ratio_label(r_name)

                # 若开启「跳过全空/全0行」，先检查本行选中列是否有非零有效值
                if skip_empty_rows:
                    has_nonzero = False
                    for cm in union_cols:
                        raw_chk = tbl_vals.get((r_key, cm["full_path"]))
                        num_chk = to_float(raw_chk)
                        if num_chk is not None:
                            if abs(num_chk) > 1e-9:
                                has_nonzero = True
                                break
                        elif raw_chk not in ERROR_STRINGS and raw_chk is not None:
                            txt_chk = str(raw_chk).strip()
                            if txt_chk and txt_chk != "/":
                                has_nonzero = True
                                break
                    if not has_nonzero:
                        continue

                c = 1
                for dname in dim_fields:
                    ws.cell(cur_r, c, p["dimensions"].get(dname, ""))
                    c += 1
                if multi_t:
                    ws.cell(cur_r, c, bt["title"])
                    c += 1
                if has_any_code:
                    ws.cell(cur_r, c, rm.get("code", ""))
                    c += 1
                ws.cell(cur_r, c, r_name)
                c += 1

                for cm in union_cols:
                    cp = cm["full_path"]
                    raw = tbl_vals.get((r_key, cp))
                    num = to_float(raw)
                    cell = ws.cell(cur_r, c)
                    if num is not None:
                        cell.value = num
                        is_pct = (r_is_ratio or is_ratio_label(cp)) and ("现金系数" not in r_name)
                        cell.number_format = "0.00%" if is_pct else "#,##0.00"
                        cell.alignment = Alignment(horizontal="right", vertical="center")
                    else:
                        cell.value = "" if raw in ERROR_STRINGS or raw is None else raw
                        cell.alignment = Alignment(horizontal="center" if cell.value == "/" else "left", vertical="center")
                    c += 1

                ws.row_dimensions[cur_r].height = 20
                for ci in range(1, n_total + 1):
                    cell = ws.cell(cur_r, ci)
                    cell.font = b_font
                    cell.border = border
                    if use_alt:
                        cell.fill = proj_alt_fill
                    if ci <= n_left:
                        cell.alignment = Alignment(horizontal="left", vertical="center")
                cur_r += 1

    # 自动列宽、冻结表头与左侧标识列、开启表头筛选
    for ci in range(1, n_left + 1):
        hdr_txt = str(ws.cell(1, ci).value or "")
        if hdr_txt == "科目":
            ws.column_dimensions[get_column_letter(ci)].width = 32
        elif hdr_txt == "科目序号":
            ws.column_dimensions[get_column_letter(ci)].width = 14
        else:
            ws.column_dimensions[get_column_letter(ci)].width = max(14, min(24, len(hdr_txt) * 1.8 + 4))
    for ci in range(n_left + 1, n_total + 1):
        leaf_txt = str(ws.cell(hdr_rows, ci).value or ws.cell(1, ci).value or "")
        ws.column_dimensions[get_column_letter(ci)].width = max(13, min(22, len(leaf_txt) * 1.6 + 5))

    ws.freeze_panes = f"{get_column_letter(min(n_left + 1, n_total + 1))}{hdr_rows + 1}"
    if n_total >= 1:
        ws.auto_filter.ref = f"A{hdr_rows}:{get_column_letter(n_total)}{max(hdr_rows, cur_r - 1)}"

    return {
        "detail_sheet_title": ws.title,
        "hdr_rows": hdr_rows,
        "data_start_row": hdr_rows + 1,
        "data_end_row": cur_r - 1,
        "multi_t": multi_t,
        "subtable_col": subtable_col,
        "code_col": code_col,
        "name_col": name_col,
        "metric_col_map": metric_col_map,
    }


def _write_transposed_stacked_detail_sheet(
    ws,
    s_cfg: Dict[str, Any],
    dim_fields: List[str],
    projects: List[Dict[str, Any]],
    skip_empty_rows: bool = False,
) -> None:
    """
    转置明细表（不汇总，每份底稿转置后依次向下新增列示）：
    - 列标题 = [附带表头字段] + ([子表]) + [列标题（口径）] + [选中的各个科目（列标题）]
    - 行数据 = 项目1的各选中口径行 -> 项目2的各选中口径行 -> ...
      （若仅勾选 1 个口径如 2027年预算合计，则正好是「一个项目一行，科目作为列标题」向下扩充！）
    """
    sname = s_cfg["sheet_name"]
    enabled_tables = [t for t in s_cfg.get("tables", []) if t.get("enabled", True)]
    if not enabled_tables:
        return
    multi_t = len(enabled_tables) > 1

    # 收集所有选中科目作为横向列
    subj_cols: List[Dict[str, Any]] = []
    seen_rkey = set()
    has_any_code = False
    for bt in enabled_tables:
        for rm in bt.get("selected_rows", []):
            if rm.get("is_section_only"):
                continue
            rk = rm["code"] if rm.get("code") else rm["row_key"]
            uid = f"{bt['table_id']}||{rk}" if multi_t else rk
            if uid not in seen_rkey:
                seen_rkey.add(uid)
                if rm.get("code"):
                    has_any_code = True
                subj_cols.append({
                    "tid": bt["table_id"],
                    "r_key": rk,
                    "code": rm.get("code", ""),
                    "label": (f"[{bt['title']}] " if multi_t else "") + (rm.get("standard_name") or rm.get("full_path") or rk),
                })

    if not subj_cols:
        return

    left_headers = list(dim_fields)
    if multi_t:
        left_headers.append("子表")
    left_headers.append("列标题（口径）")

    hdr_rows = 2 if has_any_code else 1
    n_left = len(left_headers)
    n_total = n_left + len(subj_cols)

    thin = Side(style="thin", color="CBD5E1")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    left_fill = PatternFill("solid", fgColor="1E3A8A")
    subj_fill = PatternFill("solid", fgColor="2563EB")
    code_fill = PatternFill("solid", fgColor="EFF6FF")
    proj_alt_fill = PatternFill("solid", fgColor="F8FAFC")
    h_font = Font(name="微软雅黑", size=10, bold=True, color="FFFFFF")
    code_font = Font(name="微软雅黑", size=9.5, bold=True, color="1E3A8A")
    b_font = Font(name="微软雅黑", size=10)

    ws.row_dimensions[1].height = 30
    if hdr_rows == 2:
        ws.row_dimensions[2].height = 20

    for i, lh in enumerate(left_headers, 1):
        ws.cell(1, i, lh)
        if hdr_rows == 2:
            ws.merge_cells(start_row=1, start_column=i, end_row=2, end_column=i)
        for rr in range(1, hdr_rows + 1):
            cell = ws.cell(rr, i)
            cell.fill = left_fill; cell.font = h_font; cell.border = border
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

    for j, sc in enumerate(subj_cols, n_left + 1):
        c1 = ws.cell(1, j, sc["label"])
        c1.fill = subj_fill; c1.font = h_font; c1.border = border
        c1.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        if hdr_rows == 2:
            c2 = ws.cell(2, j, sc["code"] or "—")
            c2.fill = code_fill; c2.font = code_font; c2.border = border
            c2.alignment = Alignment(horizontal="center", vertical="center")

    cur_r = hdr_rows + 1
    for p_idx, p in enumerate(projects):
        use_alt = (p_idx % 2 == 1)
        for bt in enabled_tables:
            tid = bt["table_id"]
            tbl_vals = p["values"].get(sname, {}).get(tid, {})
            for cm in bt.get("selected_columns", []):
                if cm.get("role") != "metric" or "趋势" in cm.get("full_path", ""):
                    continue
                cp = cm["full_path"]
                c_std = cm.get("standard_name") or cp

                if skip_empty_rows:
                    has_nonzero = False
                    for sc in subj_cols:
                        if multi_t and sc["tid"] != tid:
                            continue
                        raw_chk = tbl_vals.get((sc["r_key"], cp))
                        num_chk = to_float(raw_chk)
                        if num_chk is not None:
                            if abs(num_chk) > 1e-9:
                                has_nonzero = True
                                break
                        elif raw_chk not in ERROR_STRINGS and raw_chk is not None:
                            txt_chk = str(raw_chk).strip()
                            if txt_chk and txt_chk != "/":
                                has_nonzero = True
                                break
                    if not has_nonzero:
                        continue

                c = 1
                for dname in dim_fields:
                    ws.cell(cur_r, c, p["dimensions"].get(dname, ""))
                    c += 1
                if multi_t:
                    ws.cell(cur_r, c, bt["title"])
                    c += 1
                ws.cell(cur_r, c, c_std)
                c += 1

                for sc in subj_cols:
                    cell = ws.cell(cur_r, c)
                    if multi_t and sc["tid"] != tid:
                        cell.value = ""
                    else:
                        raw = tbl_vals.get((sc["r_key"], cp))
                        num = to_float(raw)
                        if num is not None:
                            cell.value = num
                            is_pct = (is_ratio_label(sc["label"]) or is_ratio_label(cp)) and ("现金系数" not in sc["label"])
                            cell.number_format = "0.00%" if is_pct else "#,##0.00"
                            cell.alignment = Alignment(horizontal="right", vertical="center")
                        else:
                            cell.value = "" if raw in ERROR_STRINGS or raw is None else raw
                            cell.alignment = Alignment(horizontal="center" if cell.value == "/" else "left", vertical="center")
                    c += 1

                ws.row_dimensions[cur_r].height = 20
                for ci in range(1, n_total + 1):
                    cell = ws.cell(cur_r, ci)
                    cell.font = b_font; cell.border = border
                    if use_alt:
                        cell.fill = proj_alt_fill
                    if ci <= n_left:
                        cell.alignment = Alignment(horizontal="left", vertical="center")
                cur_r += 1

    for ci in range(1, n_left + 1):
        ws.column_dimensions[get_column_letter(ci)].width = 22 if ci == n_left else 18
    for ci in range(n_left + 1, n_total + 1):
        ws.column_dimensions[get_column_letter(ci)].width = 18
    ws.freeze_panes = f"{get_column_letter(min(n_left + 1, n_total + 1))}{hdr_rows + 1}"
    if n_total >= 1:
        ws.auto_filter.ref = f"A{hdr_rows}:{get_column_letter(n_total)}{max(hdr_rows, cur_r - 1)}"


def _write_project_list_normal(
    ws,
    dim_fields: List[str],
    projects: List[Dict[str, Any]],
) -> None:
    """详细-项目清单（常规：一行一项目向下扩充，无来源文件名）。"""
    headers = ["序号"] + list(dim_fields)
    n_total = len(headers)
    thin = Side(style="thin", color="CBD5E1")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    hdr_fill = PatternFill("solid", fgColor="1E3A8A")
    zebra_fill = PatternFill("solid", fgColor="F8FAFC")
    h_font = Font(name="微软雅黑", size=10, bold=True, color="FFFFFF")
    b_font = Font(name="微软雅黑", size=10)

    ws.row_dimensions[1].height = 28
    for c_idx, h in enumerate(headers, 1):
        cell = ws.cell(1, c_idx, h)
        cell.fill = hdr_fill; cell.font = h_font; cell.border = border
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

    for idx, p in enumerate(projects, 1):
        r = idx + 1
        ws.row_dimensions[r].height = 20
        ws.cell(r, 1, idx)
        for j, dname in enumerate(dim_fields, 2):
            ws.cell(r, j, p["dimensions"].get(dname, ""))
        for ci in range(1, n_total + 1):
            cell = ws.cell(r, ci)
            cell.font = b_font; cell.border = border
            if r % 2 == 1:
                cell.fill = zebra_fill
            cell.alignment = Alignment(horizontal="center" if ci == 1 else "left", vertical="center")

    for ci in range(1, n_total + 1):
        ws.column_dimensions[get_column_letter(ci)].width = 8 if ci == 1 else 18
    ws.freeze_panes = "C2"
    ws.auto_filter.ref = f"A1:{get_column_letter(n_total)}{max(1, len(projects) + 1)}"


def _write_wide_stacked_detail_sheet(
    ws,
    profile: Dict[str, Any],
    dim_fields: List[str],
    projects: List[Dict[str, Any]],
    transposed: bool = False,
    skip_empty_rows: bool = False,
) -> None:
    """
    详细-全指标总表（不汇总向下堆叠长表，可直接做数据透视表）：
    - 常规：列 = [附带表头字段] + [工作表] + [科目序号] + [科目] + [列标题（口径）] + [数值]
    - 转置：列 = [附带表头字段] + [工作表] + [列标题（口径）] + [选中科目...]（按项目×表×口径向下堆叠）
    """
    thin = Side(style="thin", color="CBD5E1")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    hdr_fill = PatternFill("solid", fgColor="1E3A8A")
    proj_alt_fill = PatternFill("solid", fgColor="F8FAFC")
    h_font = Font(name="微软雅黑", size=10, bold=True, color="FFFFFF")
    b_font = Font(name="微软雅黑", size=10)

    headers = list(dim_fields) + ["工作表", "子表", "科目序号", "科目", "列标题（口径）", "数值"]
    n_total = len(headers)
    ws.row_dimensions[1].height = 28
    for ci, h in enumerate(headers, 1):
        cell = ws.cell(1, ci, h)
        cell.fill = hdr_fill; cell.font = h_font; cell.border = border
        cell.alignment = Alignment(horizontal="center", vertical="center")

    cur_r = 2
    for p_idx, p in enumerate(projects):
        use_alt = (p_idx % 2 == 1)
        for s_cfg in profile.get("sheets", []):
            if s_cfg["sheet_type"] == "kv_form" or not s_cfg.get("enabled", True):
                continue
            sname = s_cfg["sheet_name"]
            short_s = re.sub(r"【.*?】", "", sname).strip()
            for bt in [t for t in s_cfg.get("tables", []) if t.get("enabled", True)]:
                tid = bt["table_id"]
                tbl_vals = p["values"].get(sname, {}).get(tid, {})
                for rm in bt.get("selected_rows", []):
                    if rm.get("is_section_only"):
                        continue
                    rk = rm["code"] if rm.get("code") else rm["row_key"]
                    r_name = rm.get("standard_name") or rm.get("full_path") or rk
                    for cm in bt.get("selected_columns", []):
                        if cm.get("role") != "metric" or "趋势" in cm.get("full_path", ""):
                            continue
                        cp = cm["full_path"]
                        raw = tbl_vals.get((rk, cp))
                        num = to_float(raw)
                        if skip_empty_rows:
                            if num is not None:
                                if abs(num) <= 1e-9:
                                    continue
                            else:
                                txt_chk = "" if raw in ERROR_STRINGS or raw is None else str(raw).strip()
                                if not txt_chk or txt_chk == "/":
                                    continue
                        c = 1
                        for dname in dim_fields:
                            ws.cell(cur_r, c, p["dimensions"].get(dname, "")); c += 1
                        ws.cell(cur_r, c, short_s); c += 1
                        ws.cell(cur_r, c, bt["title"]); c += 1
                        ws.cell(cur_r, c, rm.get("code", "")); c += 1
                        ws.cell(cur_r, c, r_name); c += 1
                        ws.cell(cur_r, c, cm.get("standard_name") or cp); c += 1
                        vcell = ws.cell(cur_r, c)
                        if num is not None:
                            vcell.value = num
                            is_pct = (is_ratio_label(r_name) or is_ratio_label(cp)) and ("现金系数" not in r_name)
                            vcell.number_format = "0.00%" if is_pct else "#,##0.00"
                            vcell.alignment = Alignment(horizontal="right", vertical="center")
                        else:
                            vcell.value = "" if raw in ERROR_STRINGS or raw is None else raw
                            vcell.alignment = Alignment(horizontal="left", vertical="center")

                        ws.row_dimensions[cur_r].height = 20
                        for ci in range(1, n_total + 1):
                            cell = ws.cell(cur_r, ci)
                            cell.font = b_font; cell.border = border
                            if use_alt:
                                cell.fill = proj_alt_fill
                            if ci < n_total:
                                cell.alignment = Alignment(horizontal="left", vertical="center")
                        cur_r += 1

    for ci in range(1, n_total + 1):
        ws.column_dimensions[get_column_letter(ci)].width = 24 if ci in (n_total - 2, n_total - 1) else 16
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:{get_column_letter(n_total)}{max(1, cur_r - 1)}"


def _write_transposed_project_list(
    ws,
    dim_fields: List[str],
    primary_id_field: str,
    projects: List[Dict[str, Any]],
) -> None:
    """项目基础信息清单的转置视图：行 = 表头字段，列 = 各项目。"""
    thin = Side(style="thin", color="CBD5E1")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    hdr_fill = PatternFill("solid", fgColor="1E3A8A")
    zebra_fill = PatternFill("solid", fgColor="F8FAFC")
    h_font = Font(name="微软雅黑", size=10, bold=True, color="FFFFFF")
    b_font = Font(name="微软雅黑", size=10)

    ws.cell(1, 1, "基础信息字段")
    for j, p in enumerate(projects, 2):
        ws.cell(1, j, _project_display_name(p, primary_id_field))
    for c in range(1, len(projects) + 2):
        cell = ws.cell(1, c)
        cell.fill = hdr_fill; cell.font = h_font; cell.border = border
        cell.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 28

    rows_to_show = list(dim_fields)
    for idx, fname_field in enumerate(rows_to_show, 2):
        ws.cell(idx, 1, fname_field)
        ws.cell(idx, 1).font = Font(name="微软雅黑", size=10, bold=True)
        ws.cell(idx, 1).border = border
        if idx % 2 == 1:
            ws.cell(idx, 1).fill = zebra_fill
        for j, p in enumerate(projects, 2):
            v = p["dimensions"].get(fname_field, "")
            cell = ws.cell(idx, j, v)
            cell.font = b_font; cell.border = border
            if idx % 2 == 1:
                cell.fill = zebra_fill
        ws.row_dimensions[idx].height = 21

    ws.column_dimensions["A"].width = 24
    for j in range(2, len(projects) + 2):
        ws.column_dimensions[get_column_letter(j)].width = 22
    ws.freeze_panes = "B2"
    ws.auto_filter.ref = f"A1:{get_column_letter(len(projects) + 1)}{max(1, len(rows_to_show) + 1)}"


def append_detail_sheets(
    wb: openpyxl.Workbook,
    profile: Dict[str, Any],
    projects: List[Dict[str, Any]],
    detail_header_fields: List[str],
    primary_id_field: str,
    detail_sheet_opts: Dict[str, Dict[str, Any]],
    excluded_metric_keys: Optional[set] = None,
    interleave_after_summary: bool = True,
    skip_empty_detail_rows: bool = False,
    detail_layout_out: Optional[Dict[str, Dict[str, Any]]] = None,
    downgraded_sheets: Optional[Dict[str, Dict[str, Any]]] = None,
    skip_already_listed: Optional[set] = None,
) -> int:
    """
    按每个详细 Sheet 独立的 enabled / transposed 设置写入工作簿（不汇总，按项目向下堆叠列示）。
    当 interleave_after_summary=True 时，每张详细表紧跟在对应的汇总表下一张插入。
    """
    kv_sheet = _get_kv_sheet_cfg(profile)
    all_dim_fields = [
        (f.get("standard_name") or f["label"])
        for f in (kv_sheet.get("selected_kv_fields", []) if kv_sheet else [])
    ]
    chosen_dims = [d for d in detail_header_fields if d] if detail_header_fields else all_dim_fields[:3]
    dg_map = downgraded_sheets or {}
    already_listed = skip_already_listed or set()
    added = 0

    def _insert_pos_after(ref_sheet_name: Optional[str]) -> Optional[int]:
        if not interleave_after_summary or not ref_sheet_name:
            return None
        target = ref_sheet_name.strip()
        for i, n in enumerate(wb.sheetnames):
            if n.strip() == target:
                return i + 1
        return None

    # 1. 项目基础信息清单
    pl_opt = detail_sheet_opts.get("__PROJECT_LIST__", {"enabled": False, "transposed": False})
    if pl_opt.get("enabled", False):
        pos = _insert_pos_after(kv_sheet["sheet_name"] if kv_sheet else None)
        title = _unique_sheet_title(wb, "详细-项目清单")
        ws_info = wb.create_sheet(title, pos) if pos is not None else wb.create_sheet(title)
        if pl_opt.get("transposed", False):
            _write_transposed_project_list(ws_info, all_dim_fields if all_dim_fields else chosen_dims, primary_id_field, projects)
        else:
            _write_project_list_normal(ws_info, all_dim_fields if all_dim_fields else chosen_dims, projects)
        added += 1

    # 2. 各明细表独立详细页（每张紧跟在对应的汇总表下一张，按项目向下不汇总堆叠列示！）
    for s_cfg in profile.get("sheets", []):
        if s_cfg["sheet_type"] == "kv_form" or not s_cfg.get("enabled", True):
            continue
        sname = s_cfg["sheet_name"]
        # 同文件导出时若已由汇总阶段输出为罗列表，不再重复生成「详细-xxx」
        if sname.strip() in already_listed:
            continue
        default_det_enabled = (not bool(detail_sheet_opts))
        s_opt = detail_sheet_opts.get(sname, {"enabled": default_det_enabled, "transposed": False})
        if not s_opt.get("enabled", False):
            continue
        short_s = re.sub(r"【.*?】", "", sname).strip()
        pos = _insert_pos_after(sname)
        title = _unique_sheet_title(wb, f"详细-{short_s}")
        ws_list = wb.create_sheet(title, pos) if pos is not None else wb.create_sheet(title)
        if sname in dg_map:
            _write_inc_downgraded_listing_sheet(
                ws_list, s_cfg, chosen_dims, projects,
                downgrade_info=dg_map.get(sname),
                skip_empty_rows=skip_empty_detail_rows,
            )
        elif s_opt.get("transposed", False):
            _write_transposed_stacked_detail_sheet(ws_list, s_cfg, chosen_dims, projects, skip_empty_rows=skip_empty_detail_rows)
        else:
            layout = _write_stacked_detail_sheet(ws_list, s_cfg, chosen_dims, projects, skip_empty_rows=skip_empty_detail_rows)
            if detail_layout_out is not None and layout is not None:
                detail_layout_out[sname] = layout
        added += 1

    # 3. 全指标总详细页（长表堆叠，放最后）
    wide_opt = detail_sheet_opts.get("__WIDE_ALL__", {"enabled": False, "transposed": False})
    if wide_opt.get("enabled", False):
        ws_w = wb.create_sheet(_unique_sheet_title(wb, "详细-全指标总表"))
        _write_wide_stacked_detail_sheet(
            ws_w, profile, chosen_dims, projects,
            transposed=bool(wide_opt.get("transposed", False)),
            skip_empty_rows=skip_empty_detail_rows,
        )
        added += 1

    return added


def apply_sumifs_links_to_summary(
    wb: openpyxl.Workbook,
    leaf_tracker: Dict[str, List[Dict[str, Any]]],
    detail_layout: Dict[str, Dict[str, Any]],
) -> int:
    """
    将汇总表中的静态求和叶子单元格替换为动态 SUMIFS 公式，直接联动紧邻的详细表。
    若在 Excel 中修改详细表的数字，汇总表、比率公式与迷你图将自动联动重算。
    """
    linked_count = 0
    for sname, cells in leaf_tracker.items():
        dl = detail_layout.get(sname)
        if not dl or dl["data_end_row"] < dl["data_start_row"]:
            continue
        r1 = dl["data_start_row"]
        r2 = dl["data_end_row"]
        det_ref = "'" + dl["detail_sheet_title"].replace("'", "''") + "'"
        metric_col_map = dl["metric_col_map"]
        sub_let = get_column_letter(dl["subtable_col"]) if (dl["multi_t"] and dl["subtable_col"]) else None
        code_let = get_column_letter(dl["code_col"]) if dl["code_col"] else None
        name_let = get_column_letter(dl["name_col"])

        for lc in cells:
            actual_sname = lc["sheet_actual"]
            if actual_sname not in wb.sheetnames:
                continue
            det_val_col = metric_col_map.get(lc["c_path"])
            if not det_val_col:
                continue
            val_let = get_column_letter(det_val_col)
            sum_rng = f"{det_ref}!${val_let}${r1}:${val_let}${r2}"

            crit_parts: List[str] = []
            if sub_let:
                t_esc = str(lc["table_title"]).replace('"', '""')
                crit_parts.append(f'{det_ref}!${sub_let}${r1}:${sub_let}${r2},"{t_esc}"')
            if code_let and lc["r_code"]:
                c_esc = str(lc["r_code"]).replace('"', '""')
                crit_parts.append(f'{det_ref}!${code_let}${r1}:${code_let}${r2},"{c_esc}"')
            else:
                n_esc = str(lc["r_name"]).replace('"', '""')
                crit_parts.append(f'{det_ref}!${name_let}${r1}:${name_let}${r2},"{n_esc}"')

            ws = wb[actual_sname]
            cell = ws.cell(lc["row_idx"], lc["col_idx"])
            cell.value = f"=SUMIFS({sum_rng},{','.join(crit_parts)})"
            if not cell.number_format or cell.number_format == "General":
                cell.number_format = "#,##0.00"
            linked_count += 1

    return linked_count


def append_audit_sheet(
    wb: openpyxl.Workbook,
    scope_label: str,
    projects: List[Dict[str, Any]],
    group_items: List[Dict[str, Any]],
    filters: Optional[Dict[str, List[str]]],
    dim_fields: List[str],
    summary_mode_desc: str,
    skip_empty_detail_rows: bool,
) -> None:
    """在导出工作簿末尾附带一张「合并说明」留痕清单页，方便财务复核与对账溯源。"""
    title = _unique_sheet_title(wb, "合并说明")
    ws = wb.create_sheet(title)

    thin = Side(style="thin", color="CBD5E1")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    title_fill = PatternFill("solid", fgColor="1E3A8A")
    lbl_fill = PatternFill("solid", fgColor="F1F5F9")
    hdr_fill = PatternFill("solid", fgColor="2563EB")
    zebra_fill = PatternFill("solid", fgColor="F8FAFC")
    warn_fill = PatternFill("solid", fgColor="FEF3C7")

    title_font = Font(name="微软雅黑", size=12, bold=True, color="FFFFFF")
    lbl_font = Font(name="微软雅黑", size=10, bold=True, color="1E293B")
    hdr_font = Font(name="微软雅黑", size=10, bold=True, color="FFFFFF")
    body_font = Font(name="微软雅黑", size=10, color="1E293B")

    show_dims = list(dim_fields[:5]) if dim_fields else []
    table_headers = ["序号", "底稿文件名", "相对路径"] + show_dims + ["公式缓存状态"]
    n_cols = max(6, len(table_headers))

    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=n_cols)
    tcell = ws.cell(1, 1, f"预算合并留痕清单 — {scope_label}")
    tcell.fill = title_fill; tcell.font = title_font
    tcell.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[1].height = 30

    if filters:
        f_desc = " 且 ".join(f"{k} = {'、'.join(v)}" for k, v in filters.items() if v) or "全部底稿（未筛选）"
    else:
        f_desc = "全部底稿（未筛选）"

    meta_rows = [
        ("汇总口径名称", scope_label, "生成时间", datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S")),
        ("纳入底稿份数", f"{len(projects)} 份", "汇总计算方式", summary_mode_desc),
        ("筛选范围条件", f_desc, "明细表空行处理", "自动跳过全空/全0行" if skip_empty_detail_rows else "保留全部已勾行"),
    ]
    for idx, (k1, v1, k2, v2) in enumerate(meta_rows, 2):
        ws.row_dimensions[idx].height = 22
        ws.cell(idx, 1, k1).fill = lbl_fill
        ws.cell(idx, 1).font = lbl_font
        ws.merge_cells(start_row=idx, start_column=2, end_row=idx, end_column=3)
        ws.cell(idx, 2, v1).font = body_font
        ws.cell(idx, 4, k2).fill = lbl_fill
        ws.cell(idx, 4).font = lbl_font
        if n_cols > 5:
            ws.merge_cells(start_row=idx, start_column=5, end_row=idx, end_column=n_cols)
        ws.cell(idx, 5, v2).font = body_font
        for cc in range(1, n_cols + 1):
            cell = ws.cell(idx, cc)
            cell.border = border
            cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)

    # 明细底稿清单表头（第 6 行）
    hdr_row = 6
    ws.row_dimensions[hdr_row].height = 26
    for ci, h in enumerate(table_headers, 1):
        cell = ws.cell(hdr_row, ci, h)
        cell.fill = hdr_fill; cell.font = hdr_font; cell.border = border
        cell.alignment = Alignment(horizontal="center", vertical="center")

    item_by_fp = {it["file_path"]: it for it in group_items}
    for idx, p in enumerate(projects, 1):
        r = hdr_row + idx
        ws.row_dimensions[r].height = 20
        it_meta = item_by_fp.get(p["file_path"], {})
        uncached = p.get("uncached_formula_count") or it_meta.get("uncached_formula_count") or 0
        status_txt = f"警告：含 {uncached} 格未缓存公式" if uncached > 0 else "正常"

        row_vals = [
            idx,
            p["file_name"],
            it_meta.get("rel_path", p["file_name"]),
        ] + [p.get("dimensions", {}).get(d, "") for d in show_dims] + [status_txt]

        for ci, v in enumerate(row_vals, 1):
            cell = ws.cell(r, ci, v)
            cell.font = body_font; cell.border = border
            if uncached > 0 and ci == len(table_headers):
                cell.fill = warn_fill
            elif idx % 2 == 0:
                cell.fill = zebra_fill
            cell.alignment = Alignment(horizontal="center" if ci == 1 else "left", vertical="center")

    widths = [8, 34, 30] + [18] * len(show_dims) + [22]
    for ci, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(ci)].width = w
    ws.freeze_panes = f"A{hdr_row + 1}"
    ws.auto_filter.ref = f"A{hdr_row}:{get_column_letter(len(table_headers))}{hdr_row + len(projects)}"


# ------------------------- 主调度入口 -------------------------

def filter_projects(
    valid_files: List[Dict[str, Any]],
    filters: Dict[str, List[str]],
) -> List[Dict[str, Any]]:
    if not filters:
        return list(valid_files)
    result = []
    for vf in valid_files:
        dims = vf.get("dimensions", {})
        ok = True
        for field, allowed in filters.items():
            if not allowed:
                continue
            val = dims.get(field, "") or "（未填写）"
            if val not in allowed:
                ok = False
                break
        if ok:
            result.append(vf)
    return result


def execute_consolidation(
    profile: Dict[str, Any],
    valid_files: List[Dict[str, Any]],
    output_dir: str,
    filters: Optional[Dict[str, List[str]]] = None,
    split_by_dim: str = "",
    summary_sheet_opts: Optional[Dict[str, Dict[str, Any]]] = None,
    detail_sheet_opts: Optional[Dict[str, Dict[str, Any]]] = None,
    combine_in_one_workbook: bool = True,
    detail_header_fields: Optional[List[str]] = None,
    primary_id_field: str = "",
    excluded_metric_keys: Optional[List[str]] = None,
    custom_scope_name: str = "",
    skip_empty_detail_rows: bool = False,
    link_summary_formulas: bool = False,
    include_audit_sheet: bool = True,
    downgraded_sheets: Optional[Dict[str, Dict[str, Any]]] = None,
    progress_cb: Optional[Callable[[int, int, str], None]] = None,
) -> Dict[str, Any]:
    baseline_xlsx = profile.get("stored_template_path") or profile.get("source_sample_file")
    if not baseline_xlsx or not os.path.isfile(baseline_xlsx):
        raise FileNotFoundError(f"找不到基准底稿文件：{baseline_xlsx}")

    filtered = filter_projects(valid_files, filters or {})
    if not filtered:
        raise ValueError("当前汇总范围内没有符合条件的底稿文件！")

    s_opts = summary_sheet_opts or {}
    d_opts = detail_sheet_opts or {}
    has_any_summary = any(v.get("enabled", False) for v in s_opts.values()) if s_opts else True
    has_any_detail = any(v.get("enabled", False) for v in d_opts.values()) if d_opts else True
    if not has_any_summary and not has_any_detail:
        raise ValueError("请至少勾选 1 张「汇总 Sheet」或「详细 Sheet」用于导出！")

    chosen_dims = detail_header_fields or []
    if not primary_id_field:
        primary_id_field = chosen_dims[0] if chosen_dims else ""
    excl_set = set(excluded_metric_keys or [])

    groups: List[Tuple[str, List[Dict[str, Any]]]] = []
    if split_by_dim:
        bucket: Dict[str, List[Dict[str, Any]]] = {}
        for vf in filtered:
            gval = vf.get("dimensions", {}).get(split_by_dim, "") or "未填写"
            bucket.setdefault(gval, []).append(vf)
        for gval in sorted(bucket.keys()):
            groups.append((f"{split_by_dim}-{gval}", bucket[gval]))
    else:
        label = custom_scope_name.strip() or profile.get("profile_name", "全部汇总")
        groups.append((label, filtered))

    ts = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
    run_dir = os.path.join(output_dir, f"汇总结果_{ts}")
    os.makedirs(run_dir, exist_ok=True)

    total_steps = len(filtered) + len(groups) * 2
    step_done = 0
    if progress_cb:
        progress_cb(0, max(1, total_steps), f"准备加载 {len(filtered)} 份命中底稿...")

    loaded_cache: Dict[str, Dict[str, Any]] = {}
    if len(filtered) <= 1:
        for vf in filtered:
            loaded_cache[vf["file_path"]] = load_project_data(vf["file_path"], profile)
            step_done += 1
            if progress_cb:
                progress_cb(step_done, total_steps, f"已加载底稿 {step_done}/{len(filtered)}：{vf['file_name']}")
    else:
        max_workers = min(6, max(2, os.cpu_count() or 4), len(filtered))
        lock = threading.Lock()
        with concurrent.futures.ThreadPoolExecutor(max_workers=max_workers) as pool:
            fut_map = {pool.submit(load_project_data, vf["file_path"], profile): vf for vf in filtered}
            for fut in concurrent.futures.as_completed(fut_map):
                vf = fut_map[fut]
                loaded_cache[vf["file_path"]] = fut.result()
                with lock:
                    step_done += 1
                    cur = step_done
                if progress_cb:
                    progress_cb(cur, total_steps, f"已加载底稿 {cur}/{len(filtered)}：{vf['file_name']}")

    target_sheets = [s for s in profile.get("sheets", []) if s.get("enabled", True)]
    generated_files: List[Dict[str, Any]] = []
    use_sumifs = bool(link_summary_formulas and combine_in_one_workbook and has_any_summary and has_any_detail)
    mode_desc = "SUMIFS公式联动明细表（含比率公式与迷你图）" if use_sumifs else "静态加总（含比率公式与迷你图）"

    for scope_label, group_items in groups:
        projects = [loaded_cache[it["file_path"]] for it in group_items]
        sname_safe = safe_filename(scope_label)

        auto_dg, _ = _compute_inc_downgraded_and_notices(
            target_sheets,
            [{"file_name": p["file_name"], "sheet_meta": p.get("sheet_meta", {})} for p in projects],
        )
        eff_downgraded = dict(downgraded_sheets or {})
        eff_downgraded.update(auto_dg)

        if progress_cb:
            progress_cb(step_done, total_steps, f"正在生成「{scope_label}」工作簿...")

        if has_any_summary and has_any_detail and combine_in_one_workbook:
            leaf_tracker: Dict[str, List[Dict[str, Any]]] = {}
            detail_layout: Dict[str, Dict[str, Any]] = {}
            listed_names: set = set()
            wb_all, tr_names = build_same_template_workbook(
                baseline_xlsx, profile, projects, scope_label, s_opts,
                leaf_tracker=leaf_tracker if use_sumifs else None,
                downgraded_sheets=eff_downgraded,
                dim_fields=chosen_dims,
                skip_empty_detail_rows=skip_empty_detail_rows,
                listed_out=listed_names,
            )
            append_detail_sheets(
                wb_all, profile, projects, chosen_dims, primary_id_field, d_opts, excl_set,
                skip_empty_detail_rows=skip_empty_detail_rows,
                detail_layout_out=detail_layout if use_sumifs else None,
                downgraded_sheets=eff_downgraded,
                skip_already_listed=listed_names,
            )
            linked_cells = 0
            if use_sumifs:
                linked_cells = apply_sumifs_links_to_summary(wb_all, leaf_tracker, detail_layout)
            if include_audit_sheet:
                append_audit_sheet(
                    wb_all, scope_label, projects, group_items, filters,
                    chosen_dims, mode_desc, skip_empty_detail_rows,
                )
                _append_inc_downgrade_audit_notes(wb_all, eff_downgraded)
            step_done += 1
            if progress_cb:
                progress_cb(step_done, total_steps, f"正在保存「{scope_label}」并恢复迷你图...")
            out_name = f"【汇总+详细】{sname_safe}_{len(projects)}项.xlsx"
            out_path = os.path.join(run_dir, out_name)
            wb_all.save(out_path)
            preserve_sparklines(baseline_xlsx, out_path, skip_sheet_names=tr_names)
            step_done += 1
            generated_files.append({
                "type": "汇总 + 详细（公式联动）" if (use_sumifs and linked_cells > 0) else "汇总 + 详细（同文件）",
                "scope": scope_label,
                "project_count": len(projects),
                "path": out_path,
                "file_name": out_name,
                "sheet_count": len(wb_all.sheetnames),
                "linked_formulas": linked_cells,
            })
        else:
            if has_any_summary:
                wb_sum, tr_names = build_same_template_workbook(
                    baseline_xlsx, profile, projects, scope_label, s_opts,
                    downgraded_sheets=eff_downgraded,
                    dim_fields=chosen_dims,
                    skip_empty_detail_rows=skip_empty_detail_rows,
                )
                if include_audit_sheet:
                    append_audit_sheet(
                        wb_sum, scope_label, projects, group_items, filters,
                        chosen_dims, "静态加总（含比率公式与迷你图）", skip_empty_detail_rows,
                    )
                    _append_inc_downgrade_audit_notes(wb_sum, eff_downgraded)
                out_name = f"【汇总】{sname_safe}_{len(projects)}项.xlsx"
                out_path = os.path.join(run_dir, out_name)
                wb_sum.save(out_path)
                preserve_sparklines(baseline_xlsx, out_path, skip_sheet_names=tr_names)
                generated_files.append({
                    "type": "汇总工作簿",
                    "scope": scope_label,
                    "project_count": len(projects),
                    "path": out_path,
                    "file_name": out_name,
                    "sheet_count": len(wb_sum.sheetnames),
                })
            step_done += 1
            if has_any_detail:
                wb_det = openpyxl.Workbook()
                default_ws = wb_det.active
                added = append_detail_sheets(
                    wb_det, profile, projects, chosen_dims, primary_id_field, d_opts, excl_set,
                    skip_empty_detail_rows=skip_empty_detail_rows,
                    downgraded_sheets=eff_downgraded,
                )
                if added > 0 and len(wb_det.sheetnames) > 1:
                    wb_det.remove(default_ws)
                if include_audit_sheet:
                    append_audit_sheet(
                        wb_det, scope_label, projects, group_items, filters,
                        chosen_dims, "纯明细列示（不汇总）", skip_empty_detail_rows,
                    )
                    _append_inc_downgrade_audit_notes(wb_det, eff_downgraded)
                wb_det.calculation.calcMode = "auto"
                wb_det.calculation.fullCalcOnLoad = True
                out_name = f"【详细】{sname_safe}_{len(projects)}项.xlsx"
                out_path = os.path.join(run_dir, out_name)
                wb_det.save(out_path)
                generated_files.append({
                    "type": "详细列示工作簿",
                    "scope": scope_label,
                    "project_count": len(projects),
                    "path": out_path,
                    "file_name": out_name,
                    "sheet_count": len(wb_det.sheetnames),
                })
            step_done += 1

    if progress_cb:
        progress_cb(total_steps, total_steps, "导出完成")

    return {
        "output_dir": run_dir,
        "group_count": len(groups),
        "total_projects": len(filtered),
        "generated_files": generated_files,
    }


def build_detail_preview_data(
    profile: Dict[str, Any],
    matched_files: List[Dict[str, Any]],
    sheet_name: Optional[str] = None,
    max_projects: int = 15,
) -> Dict[str, Any]:
    """
    轻量读取前 max_projects 份命中底稿的真实数值，供前端「明细表效果预览」按项目向下堆叠展示（不汇总）。
    返回 {"values": {file_path: {"sheet||tid||r_key||c_path": formatted_str}}}
    """
    sample_files = matched_files[:max_projects]
    loaded = [load_project_data(vf["file_path"], profile) for vf in sample_files]

    target_sheets = [
        s for s in profile.get("sheets", [])
        if s.get("enabled", True) and s.get("sheet_type") != "kv_form"
        and (sheet_name is None or s["sheet_name"] == sheet_name)
    ]

    proj_values: Dict[str, Dict[str, str]] = {p["file_path"]: {} for p in loaded}

    for s_cfg in target_sheets:
        sname = s_cfg["sheet_name"]
        for bt in [t for t in s_cfg.get("tables", []) if t.get("enabled", True)]:
            tid = bt["table_id"]
            sel_cols = [
                c for c in bt.get("selected_columns", [])
                if c.get("role") == "metric" and "趋势" not in c.get("full_path", "")
            ]
            sel_rows = [
                r for r in bt.get("selected_rows", [])
                if not r.get("is_section_only")
            ]
            for rm in sel_rows:
                rk = rm["code"] if rm.get("code") else rm["row_key"]
                r_name = rm.get("standard_name") or rm.get("full_path") or rk
                r_is_ratio = is_ratio_label(r_name)
                for cm in sel_cols:
                    cp = cm["full_path"]
                    is_pct = (r_is_ratio or is_ratio_label(cp)) and ("现金系数" not in r_name)
                    cell_key = f"{sname}||{tid}||{rk}||{cp}"
                    for p in loaded:
                        raw = p["values"].get(sname, {}).get(tid, {}).get((rk, cp))
                        num = to_float(raw)
                        if num is not None:
                            proj_values[p["file_path"]][cell_key] = f"{num*100:.2f}%" if is_pct else f"{num:,.2f}"
                        elif raw not in ERROR_STRINGS and raw is not None and str(raw).strip() != "":
                            proj_values[p["file_path"]][cell_key] = str(raw).strip()

    return {
        "values": proj_values,
    }
