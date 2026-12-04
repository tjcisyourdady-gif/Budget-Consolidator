# -*- coding: utf-8 -*-
"""
满国板块预算模板专用引擎（独立于孵化板块逻辑）
核心能力：
1. 针对满国 2026/2027 项目预算模板（预算表、0-基础信息、人员配备、车辆配置、合同台账、1.1~1.6附表及隐藏集团表）精准建模。
2. 汇总前执行「通用防篡改格式验证」：
   - 校验必选工作表是否存在；
   - 逐格比对表头单元格（抓偷改列名、增删列、错列）；
   - 固定模板表逐行比对科目名称与行坐标（抓偷插行、偷删行、改科目名）；
   - 检查核心汇总/利润公式是否被单位偷偷覆盖成死数或出现公式错误（#REF!/#NAME?）；
   - 动态台账表（合同台账、油料费&维修费明细、贷款明细表、人工逐月明细）严格校验列头、允许各项目自由增减数据行；
   - 自动检测重复项目（按项目简称查重）与公式缓存为空提醒。
3. 通过验证后，固定表按精确 (row_idx, col_idx) 行列坐标匹配汇总（免疫局部重复序号与同名科目），动态台账自动去空行纵向追加合并。
4. 保留原模板样式、迷你图、表头筛选；智能处理跨表公式、归母净利润、税率/单价/规格参数列与比率重算公式；支持明细堆叠、跳过空行、单表转置、SUMIFS联动与合并说明留痕页。
"""

from __future__ import annotations

import concurrent.futures
import datetime
import os
import re
import threading
import warnings
from typing import Any, Callable, Dict, List, Optional, Set, Tuple

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from consolidator import (
    ERROR_STRINGS,
    _unique_sheet_title,
    _write_multi_level_header,
    _write_project_list_normal,
    _write_transposed_project_list,
    append_audit_sheet,
    apply_sumifs_links_to_summary,
    extract_kv_from_sheet,
    filter_projects,
    is_ratio_label,
    preserve_sparklines,
    safe_filename,
    to_float,
)
from header_detector import (
    SheetGrid,
    clean_text,
    detect_kv_form,
    detect_sheet,
    is_number,
)

warnings.filterwarnings("ignore", category=UserWarning, module="openpyxl")


# ------------------------- 常量与分类规则 -------------------------

MANGUO_REFERENCE_SHEETS = {"下拉菜单", "税率表", "目录"}

MANGUO_LEDGER_SHEETS = {
    "合同台账",
    "1.2.2.1油料费&维修费明细（运营）",
    "贷款明细表",
}

MANGUO_PARAM_COL_KEYWORDS = (
    "进项税率", "增值税税率", "所得税税率", "税率", "持股比例", "年利率", "年借款成本",
    "折旧年限", "月折旧率", "单价", "规格", "平均油耗", "平均电耗", "平均能耗",
    "人均工资", "单人月均费用",
)

MANGUO_TEXT_COL_KEYWORDS = (
    "说明", "备注", "原因", "标准", "描述", "车牌号", "产权单位", "所有权人",
    "型号/数量", "状态", "使用单位", "开始日", "到期日", "日期", "信贷主体",
    "融资类型", "区域名称", "记账公司", "城市公司", "项目部名称", "项目名称",
    "合同性质", "业务类型", "合同类型", "合同状态", "新增合同类型", "是否考核",
    "资产明细", "车辆、设备类型", "燃油车辆类型", "新能源车辆类型", "燃气车辆类型",
    "岗位明细", "月份", "项目分类",
)

MANGUO_FORCE_DIRECT_SUM_ROW_KEYWORDS = (
    "归属于母公司所有者的净利润",
    "归母净利润",
    "归碧服集团的净利润",
    "归母税前利润",
    "少数股东损益",
    "扣非归母净利润",
    "销项税额",
    "进项税额",
    "城市维护建设税",
    "教育费附加",
    "地方教育费附加",
)

MANGUO_LEDGER_SKIP_MARKERS = (
    "在此行之上", "该行不填", "填写说明", "说明：", "说明:",
)

MANGUO_FOOTER_STOP_MARKERS = (
    "填写说明", "说明：", "说明:", "与2026年9月账面金额差异原因", "增加贷款内容",
)

MANGUO_LEDGER_TOTAL_MARKERS = (
    "合计", "小计", "总计", "年度合计", "油费合计", "电费合计", "燃气费合计", "能源费合计", "每月维修费",
)

DOWNGRADE_REASON_TEXT = "由于明细中行数不一致，无法生成加总表，只能生成罗列表"


# ------------------------- 内存缓存 -------------------------

_MG_CACHE: Dict[Tuple[str, float, int, str], Dict[str, Any]] = {}
_MG_CACHE_LOCK = threading.Lock()
_MG_CACHE_MAX = 600


def _mg_profile_sig(profile: Dict[str, Any]) -> str:
    kv = profile.get("header_info_sheet")
    kv_p = kv["sheet_name"] if kv else ""
    sh_p = "|".join(
        s["sheet_name"] + "=" + str(s.get("merge_basis", "auto")) + ":" + ",".join(t["table_id"] for t in s.get("tables", []) if t.get("enabled", True))
        for s in profile.get("sheets", [])
        if s.get("enabled", True) and s.get("sheet_type") != "kv_form"
    )
    return f"MG||{kv_p}||{sh_p}"


def _mg_cache_key(fpath: str, profile: Dict[str, Any]) -> Optional[Tuple[str, float, int, str]]:
    try:
        st = os.stat(fpath)
        return (os.path.abspath(fpath), st.st_mtime, st.st_size, _mg_profile_sig(profile))
    except OSError:
        return None


def _mg_put_cache(key: Optional[Tuple[str, float, int, str]], data: Dict[str, Any]) -> None:
    if not key:
        return
    with _MG_CACHE_LOCK:
        if len(_MG_CACHE) >= _MG_CACHE_MAX:
            for old_k in list(_MG_CACHE.keys())[: _MG_CACHE_MAX // 4]:
                _MG_CACHE.pop(old_k, None)
        _MG_CACHE[key] = data


def _mg_get_cache(key: Optional[Tuple[str, float, int, str]]) -> Optional[Dict[str, Any]]:
    if not key:
        return None
    with _MG_CACHE_LOCK:
        return _MG_CACHE.get(key)


# ------------------------- 工具函数 -------------------------

def _is_placeholder_text(txt: str) -> bool:
    s = clean_text(txt)
    if not s:
        return True
    if re.fullmatch(r"[.。…·\-_/\\]+", s):
        return True
    if any(m in s for m in MANGUO_LEDGER_SKIP_MARKERS):
        return True
    return False


def _is_param_or_text_col(col_path: str) -> bool:
    return any(k in col_path for k in MANGUO_PARAM_COL_KEYWORDS) or any(k in col_path for k in MANGUO_TEXT_COL_KEYWORDS)


def _is_param_col(col_path: str) -> bool:
    return any(k in col_path for k in MANGUO_PARAM_COL_KEYWORDS)


def _col_levels_from_grid(grid: SheetGrid, hdr_start: int, hdr_end: int, col_idx: int, inherit_top_row: Optional[int] = None) -> List[str]:
    levels: List[str] = []
    if inherit_top_row is not None:
        v_top = clean_text(grid.merged_val(inherit_top_row, col_idx))
        if v_top:
            levels.append(v_top)
    for r in range(hdr_start, hdr_end + 1):
        v = clean_text(grid.merged_val(r, col_idx))
        if v and (not levels or v != levels[-1]):
            levels.append(v)
    return levels


def _extract_header_snapshot(ws_f, hdr_start: int, hdr_end: int, col_indices: List[int]) -> Dict[str, str]:
    """记录每个表头单元格的坐标与规范文本，用于防篡改格式校验。"""
    grid = SheetGrid(ws_f, ws_f)
    snap: Dict[str, str] = {}
    for c in col_indices:
        parts = []
        for r in range(hdr_start, hdr_end + 1):
            v = clean_text(grid.merged_val(r, c))
            if v and (not parts or v != parts[-1]):
                parts.append(v)
        snap[str(c)] = " > ".join(parts)
    return snap


def _build_fixed_table(
    ws_f,
    ws_v,
    grid: SheetGrid,
    sheet_name: str,
    table_id: str,
    title: str,
    hdr_start: int,
    hdr_end: int,
    data_start: int,
    data_end: int,
    col_start: int,
    col_end: int,
    label_cols: List[int],
    seq_cols: Optional[List[int]] = None,
    note_cols: Optional[List[int]] = None,
    inherit_hdr_rows: Optional[Tuple[int, int]] = None,
    carry_label_cols: Optional[List[int]] = None,
    section_row_markers: Optional[Tuple[str, ...]] = None,
    is_ledger: bool = False,
    allow_downgrade: bool = False,
    anchor_keyword: str = "",
    anchor_cols: Optional[Tuple[int, int]] = None,
    end_keyword: str = "",
) -> Dict[str, Any]:
    seq_set = set(seq_cols or [])
    note_set = set(note_cols or [])
    label_set = set(label_cols)
    carry_set = set(carry_label_cols or [])

    columns: List[Dict[str, Any]] = []
    col_indices: List[int] = []
    for c in range(col_start, col_end + 1):
        lvs = _col_levels_from_grid(grid, hdr_start, hdr_end, c)
        if not lvs and inherit_hdr_rows is not None:
            lvs = _col_levels_from_grid(grid, inherit_hdr_rows[0], inherit_hdr_rows[1], c)
        if not lvs:
            # 跳过完全无表头的空列（除非在 label_set 中）
            if c not in label_set:
                continue
            lvs = [f"列{get_column_letter(c)}"]
        fp = " > ".join(lvs)
        if c in label_set:
            role = "row_label"
        elif c in seq_set:
            role = "code"
        elif c in note_set or any(k in fp for k in ("备注", "说明", "产生原因", "计费标准", "规格", "进项税率", "折旧年限", "月折旧率", "单价")):
            role = "note"
        elif "趋势" in fp:
            role = "sparkline"
        else:
            role = "metric"

        col_indices.append(c)
        columns.append({
            "col_idx": c,
            "col_letter": get_column_letter(c),
            "levels": lvs,
            "full_path": fp,
            "role": role,
            "sample_values": [],
        })

    # 构建行清单（保留精确 row_idx + 层级拼接 full_path + 校验快照）
    rows: List[Dict[str, Any]] = []
    row_check_map: Dict[str, str] = {}
    formula_check_coords: List[Dict[str, Any]] = []
    last_carry: Dict[int, str] = {}
    cur_section = ""

    metric_cols = [c["col_idx"] for c in columns if c["role"] == "metric"]

    if not is_ledger:
        for r in range(data_start, data_end + 1):
            raw_parts: List[str] = []
            direct_parts: List[str] = []
            for lc in label_cols:
                txt = clean_text(grid.merged_val(r, lc))
                if txt:
                    direct_parts.append(txt)
                    if lc in carry_set:
                        last_carry[lc] = txt
                        # 当更高级分类变化时，清空更低级 carry
                        for sub_lc in carry_set:
                            if sub_lc > lc:
                                last_carry.pop(sub_lc, None)
                elif lc in carry_set and lc in last_carry:
                    txt = last_carry[lc]
                if txt and (not raw_parts or txt != raw_parts[-1]):
                    raw_parts.append(txt)

            # 遇到表底说明区立即截断
            joined_direct = " ".join(direct_parts)
            if joined_direct.startswith(("填写说明", "说明：", "说明:")):
                break

            # 检测“存量业务小计 / 新拓业务小计 / 其他业务小计”类区块标识行
            if section_row_markers:
                for mk in section_row_markers:
                    if mk in joined_direct:
                        cur_section = mk.replace("小计", "")
                        break

            # 检查该行是否有任何数据或公式
            has_any_cell = bool(direct_parts)
            if not has_any_cell:
                for mc in metric_cols[:12]:
                    if ws_f.cell(r, mc).value is not None:
                        has_any_cell = True
                        break
            if not has_any_cell:
                continue

            # 构造可读层级行名
            display_parts = list(raw_parts)
            if cur_section and section_row_markers and not any(mk in joined_direct for mk in section_row_markers):
                # 仅在属于子项时把区块名前置
                if not any(k in joined_direct for k in ("整体收入", "非经营性收入", "营业利润", "利润总额", "净利润", "成本费用总计")):
                    if cur_section not in " > ".join(display_parts):
                        display_parts.insert(0, cur_section)

            full_path = " > ".join(display_parts) if display_parts else f"第{r}行"
            seq_val = ""
            if seq_cols:
                seq_val = clean_text(grid.merged_val(r, seq_cols[0]))

            is_placeholder = _is_placeholder_text(joined_direct)
            # 纯分组标题行：没有公式且所有指标列均为空
            has_metric_content = False
            has_formula_in_row = False
            for mc in metric_cols:
                fv = ws_f.cell(r, mc).value
                if fv is not None and str(fv).strip() != "":
                    has_metric_content = True
                    if isinstance(fv, str) and fv.startswith("="):
                        has_formula_in_row = True
            is_section_only = (not has_metric_content) and bool(direct_parts)

            # 行坐标与原始直接文字用于严格防篡改比对
            row_key = f"R{r}"
            if direct_parts and not is_placeholder:
                row_check_map[str(r)] = " | ".join(direct_parts)

            # 记录核心小计/合计/利润公式行（供防篡改检查：抓出把汇总公式改成死数的单位！）
            if has_formula_in_row and any(k in full_path for k in ("合计", "小计", "总计", "营业利润", "利润总额", "净利润")):
                sample_f_cols = []
                for mc in metric_cols:
                    fv = ws_f.cell(r, mc).value
                    if isinstance(fv, str) and fv.startswith("=") and "!" not in fv and "/" not in fv:
                        sample_f_cols.append(mc)
                        if len(sample_f_cols) >= 3:
                            break
                if sample_f_cols:
                    formula_check_coords.append({
                        "row_idx": r,
                        "label": full_path,
                        "cols": sample_f_cols,
                    })

            row_col_vals: Dict[str, str] = {}
            for cm in columns:
                if cm["role"] != "metric" and cm["col_idx"] <= max(label_cols + (seq_cols or []) + [1]) + 1:
                    cv = clean_text(grid.merged_val(r, cm["col_idx"]))
                    if cv:
                        row_col_vals[cm["full_path"]] = cv

            rows.append({
                "row_idx": r,
                "code": f"R{r}" if not seq_val or seq_val.isdigit() else seq_val,
                "local_seq": seq_val,
                "levels": display_parts or [full_path],
                "full_path": full_path,
                "row_key": row_key,
                "col_vals": row_col_vals,
                "is_placeholder": is_placeholder,
                "is_section_only": is_section_only,
            })
    else:
        # 动态台账表：展示示例行，不按固定行对齐，汇总时动态纵向追加
        rows.append({
            "row_idx": data_start,
            "code": "台账",
            "local_seq": "",
            "levels": [f"动态台账（第 {data_start} 行起，各底稿按有效记录自动纵向追加）"],
            "full_path": f"动态台账（第 {data_start} 行起，自动去空行纵向合并）",
            "row_key": "__LEDGER_ALL__",
            "is_placeholder": False,
            "is_section_only": False,
        })

    hdr_snapshot = _extract_header_snapshot(ws_f, hdr_start, hdr_end, col_indices)

    return {
        "table_id": table_id,
        "title": title,
        "header_start_row": hdr_start,
        "header_end_row": hdr_end,
        "data_start_row": data_start,
        "data_end_row": data_end,
        "hdr_span": hdr_end - hdr_start,
        "data_offset": data_start - hdr_start,
        "is_ledger": is_ledger,
        "allow_downgrade": allow_downgrade,
        "anchor_keyword": anchor_keyword,
        "anchor_cols": list(anchor_cols) if anchor_cols else [1, 5],
        "end_keyword": end_keyword,
        "header_snapshot": hdr_snapshot,
        "row_check_map": row_check_map,
        "formula_check_coords": formula_check_coords,
        "columns": columns,
        "rows": rows,
    }


def _find_row_containing(ws, keyword: str, col_range: Tuple[int, int] = (1, 6), start_row: int = 1, end_row: Optional[int] = None) -> Optional[int]:
    max_r = min(ws.max_row, end_row or ws.max_row)
    for r in range(start_row, max_r + 1):
        for c in range(col_range[0], min(ws.max_column, col_range[1]) + 1):
            v = clean_text(ws.cell(r, c).value)
            if keyword in v:
                return r
    return None


def _analyze_manguo_sheet(ws_f, ws_v) -> Dict[str, Any]:
    sname = ws_f.title
    sstate = ws_f.sheet_state
    grid = SheetGrid(ws_f, ws_v)

    # 1. 基础信息表
    if "基础信息" in sname:
        kv_fields = detect_sheet(ws_f, ws_v).kv_fields
        return {
            "sheet_name": sname,
            "sheet_state": sstate,
            "sheet_type": "kv_form",
            "kv_fields": [
                {
                    "section": f.section, "label": f.label,
                    "label_coord": f.label_coord, "value_coord": f.value_coord,
                    "sample_value": f.sample_value, "is_custom_blank": f.is_custom_blank,
                }
                for f in kv_fields
            ],
            "tables": [],
        }

    # 2. 字典/码表/目录 -> reference（不参与合并）
    if sname.strip() in MANGUO_REFERENCE_SHEETS or "下拉" in sname or "税率表" in sname or "目录" in sname:
        return {
            "sheet_name": sname,
            "sheet_state": sstate,
            "sheet_type": "reference",
            "kv_fields": [],
            "tables": [],
        }

    # 3. 与孵化板块完全同源的隐藏集团上报页 -> 直接复用成熟 detect_sheet
    if any(k in sname for k in ("1-关键指标汇总", "3-资金计划明细表", "现金流量表")):
        det = detect_sheet(ws_f, ws_v)
        tables = []
        for t in det.tables:
            col_indices = [c.col_idx for c in t.columns]
            rcm = {}
            for r in t.rows:
                if not r.is_section_only and not r.is_placeholder:
                    rcm[str(r.row_idx)] = r.full_path
            tables.append({
                "table_id": t.table_id,
                "title": t.title,
                "header_start_row": t.header_start_row,
                "header_end_row": t.header_end_row,
                "data_start_row": t.data_start_row,
                "data_end_row": t.data_end_row,
                "is_ledger": False,
                "header_snapshot": _extract_header_snapshot(ws_f, t.header_start_row, t.header_end_row, col_indices),
                "row_check_map": rcm,
                "formula_check_coords": [],
                "columns": [
                    {
                        "col_idx": c.col_idx, "col_letter": c.col_letter,
                        "levels": c.levels, "full_path": c.full_path,
                        "role": c.role, "sample_values": [],
                    }
                    for c in t.columns
                ],
                "rows": [
                    {
                        "row_idx": r.row_idx, "code": r.code or f"R{r.row_idx}",
                        "local_seq": r.code,
                        "levels": list(r.group_labels) + ([r.label] if r.label else []), "full_path": r.full_path,
                        "row_key": f"R{r.row_idx}",
                        "is_placeholder": r.is_placeholder,
                        "is_section_only": r.is_section_only,
                    }
                    for r in t.rows
                ],
            })
        return {
            "sheet_name": sname,
            "sheet_state": sstate,
            "sheet_type": det.sheet_type,
            "kv_fields": [],
            "tables": tables,
        }

    # 4. 主表：预算表（收入区 + 成本费用利润区）
    if sname.strip() == "预算表":
        r_hdr1 = _find_row_containing(ws_f, "收入类型", (1, 6), 1, 15) or 4
        r_hdr2 = _find_row_containing(ws_f, "费用类型", (1, 6), r_hdr1 + 2, 60) or 35
        r_note = _find_row_containing(ws_f, "填写说明", (1, 4), r_hdr2 + 2, ws_f.max_row) or (ws_f.max_row + 1)

        t1 = _build_fixed_table(
            ws_f, ws_v, grid, sname, f"{sname}__T1", "收入部分",
            hdr_start=r_hdr1, hdr_end=r_hdr1 + 1,
            data_start=r_hdr1 + 2, data_end=r_hdr2 - 1,
            col_start=1, col_end=min(ws_f.max_column, 33),
            label_cols=[1, 2, 4], seq_cols=[3], note_cols=[33],
            carry_label_cols=[1],
            section_row_markers=("存量业务小计", "新拓业务小计", "其他业务小计（含撤管）"),
        )
        t2 = _build_fixed_table(
            ws_f, ws_v, grid, sname, f"{sname}__T2", "成本费用与利润部分",
            hdr_start=r_hdr2, hdr_end=r_hdr2 + 1,
            data_start=r_hdr2 + 2, data_end=r_note - 1,
            col_start=1, col_end=min(ws_f.max_column, 33),
            label_cols=[1, 2, 4], seq_cols=[3], note_cols=[33],
            inherit_hdr_rows=(r_hdr1, r_hdr1 + 1),
            carry_label_cols=[1, 2],
        )
        return {
            "sheet_name": sname, "sheet_state": sstate, "sheet_type": "multi_table",
            "kv_fields": [], "tables": [t1, t2],
        }

    # 5. 人员配备（含 ... 自由扩展行 -> 支持自动降级罗列）
    if "人员配备" in sname:
        r_hdr = _find_row_containing(ws_f, "岗位", (1, 3), 1, 10) or 2
        r_tot = _find_row_containing(ws_f, "合计", (1, 3), r_hdr + 2, ws_f.max_row) or ws_f.max_row
        t1 = _build_fixed_table(
            ws_f, ws_v, grid, sname, f"{sname}__T1", sname,
            hdr_start=r_hdr, hdr_end=r_hdr + 2,
            data_start=r_hdr + 3, data_end=r_tot,
            col_start=1, col_end=min(ws_f.max_column, 15),
            label_cols=[1],
            allow_downgrade=True, anchor_keyword="岗位", anchor_cols=(1, 3), end_keyword="合计",
        )
        return {"sheet_name": sname, "sheet_state": sstate, "sheet_type": "matrix", "kv_fields": [], "tables": [t1]}

    # 6. 车辆配置（含 ... 自由扩展行 -> 支持自动降级罗列）
    if "车辆配置" in sname:
        r_hdr = _find_row_containing(ws_f, "设备种类", (1, 3), 1, 10) or 1
        r_tot = _find_row_containing(ws_f, "合计", (1, 3), r_hdr + 2, ws_f.max_row) or ws_f.max_row
        t1 = _build_fixed_table(
            ws_f, ws_v, grid, sname, f"{sname}__T1", sname,
            hdr_start=r_hdr, hdr_end=r_hdr + 2,
            data_start=r_hdr + 3, data_end=r_tot,
            col_start=1, col_end=min(ws_f.max_column, 10),
            label_cols=[1], note_cols=[3, 5, 7, 9],
            allow_downgrade=True, anchor_keyword="设备种类", anchor_cols=(1, 3), end_keyword="合计",
        )
        return {"sheet_name": sname, "sheet_state": sstate, "sheet_type": "matrix", "kv_fields": [], "tables": [t1]}

    # 7. 合同台账（行数不固定，只生成罗列表）
    if "合同台账" in sname:
        r_hdr = _find_row_containing(ws_f, "区域名称", (1, 5), 1, 10) or 2
        r_tot = _find_row_containing(ws_f, "合计", (1, 4), r_hdr + 1, 15) or (r_hdr + 4)
        t1 = _build_fixed_table(
            ws_f, ws_v, grid, sname, f"{sname}__T1", "合同台账明细",
            hdr_start=r_hdr, hdr_end=r_tot - 1,
            data_start=r_tot + 1, data_end=ws_f.max_row,
            col_start=1, col_end=ws_f.max_column,
            label_cols=[2, 3, 4, 5, 6], seq_cols=[1],
            note_cols=[7, 8, 9, 10, 11, 12, 13, 14, 18, 19, 28, 29, 30, 55],
            is_ledger=True, anchor_keyword="区域名称", anchor_cols=(1, 5),
        )
        return {"sheet_name": sname, "sheet_state": sstate, "sheet_type": "ledger", "kv_fields": [], "tables": [t1]}

    # 8. 1.1营收回款（4 张固定子表）
    if "营收回款" in sname:
        r1 = _find_row_containing(ws_f, "应收权责年度", (1, 2), 1, 10) or 3
        r2 = _find_row_containing(ws_f, "应收权责年度", (1, 2), r1 + 3, 25) or 13
        r3 = _find_row_containing(ws_f, "坏账计提年度", (1, 2), r2 + 3, 35) or 23
        r4 = _find_row_containing(ws_f, "应收账款余额", (1, 2), r3 + 3, 45) or 32
        t1 = _build_fixed_table(ws_f, ws_v, grid, sname, f"{sname}__T1", "2026年实际回款", r1, r1 + 1, r1 + 2, r2 - 2, 1, 15, [1])
        t2 = _build_fixed_table(ws_f, ws_v, grid, sname, f"{sname}__T2", "2027年应收与预计回款", r2, r2 + 1, r2 + 2, r3 - 2, 1, min(ws_f.max_column, 41), [1])
        t3 = _build_fixed_table(ws_f, ws_v, grid, sname, f"{sname}__T3", "坏账计提", r3, r3, r3 + 1, r4 - 2, 1, 15, [1])
        t4 = _build_fixed_table(ws_f, ws_v, grid, sname, f"{sname}__T4", "应收账款余额", r4, r4, r4 + 1, ws_f.max_row, 1, 15, [1])
        return {"sheet_name": sname, "sheet_state": sstate, "sheet_type": "multi_table", "kv_fields": [], "tables": [t1, t2, t3, t4]}

    # 9. 1.2.1劳务成本-人工成本统计（上：半固定简表支持降级，下：动态逐月明细台账只罗列）
    if "人工成本统计" in sname:
        r1 = _find_row_containing(ws_f, "岗位", (1, 2), 1, 10) or 3
        r1_tot = _find_row_containing(ws_f, "合计", (1, 2), r1 + 2, 20) or 11
        r2 = _find_row_containing(ws_f, "岗位明细", (1, 5), r1_tot + 1, 25) or 13
        t1 = _build_fixed_table(
            ws_f, ws_v, grid, sname, f"{sname}__T1", "人工成本预算汇总简表",
            r1, r1 + 1, r1 + 2, r1_tot, 1, min(ws_f.max_column, 29), [1],
            allow_downgrade=True, anchor_keyword="岗位", anchor_cols=(1, 2), end_keyword="合计",
        )
        t2 = _build_fixed_table(
            ws_f, ws_v, grid, sname, f"{sname}__T2", "1-12月人工成本明细（动态台账）",
            r2, r2 + 2, r2 + 3, ws_f.max_row, 1, min(ws_f.max_column, 24),
            label_cols=[1, 2, 4], seq_cols=[3], is_ledger=True,
            anchor_keyword="岗位明细", anchor_cols=(1, 5),
        )
        return {"sheet_name": sname, "sheet_state": sstate, "sheet_type": "multi_table", "kv_fields": [], "tables": [t1, t2]}

    # 10. 1.2.2劳务成本-设备设施成本统计（上：项目专属设备明细支持降级，下：2027/2026月度表锚点定位）
    if "设备设施成本统计" in sname:
        r1 = _find_row_containing(ws_f, "车辆、设备类型", (1, 5), 1, 10) or 3
        r1_tot = _find_row_containing(ws_f, "小计", (1, 4), r1 + 2, 30) or 17
        r2 = _find_row_containing(ws_f, "2027年", (2, 4), r1_tot + 1, 50) or 25
        r2_tot = _find_row_containing(ws_f, "年度合计", (2, 4), r2 + 2, 65) or 39
        r3 = _find_row_containing(ws_f, "2026年", (2, 4), r2_tot + 1, ws_f.max_row) or 42
        r3_tot = _find_row_containing(ws_f, "年度合计", (2, 4), r3 + 2, ws_f.max_row) or ws_f.max_row
        t1 = _build_fixed_table(
            ws_f, ws_v, grid, sname, f"{sname}__T1", "设备设施标准成本",
            r1, r1 + 1, r1 + 2, r1_tot, 1, min(ws_f.max_column, 17),
            label_cols=[1, 2, 4], seq_cols=[3], note_cols=[5, 6, 15, 16, 17], carry_label_cols=[1, 2],
            allow_downgrade=True, anchor_keyword="车辆、设备类型", anchor_cols=(1, 5), end_keyword="小计",
        )
        t2 = _build_fixed_table(
            ws_f, ws_v, grid, sname, f"{sname}__T2", "2027年月度设备成本",
            r2, r2 + 1, r2 + 2, r2_tot, 3, 14, [3],
            allow_downgrade=True, anchor_keyword="2027年", anchor_cols=(2, 4), end_keyword="年度合计",
        )
        t3 = _build_fixed_table(
            ws_f, ws_v, grid, sname, f"{sname}__T3", "2026年月度设备成本",
            r3, r3 + 1, r3 + 2, r3_tot, 3, 14, [3],
            allow_downgrade=True, anchor_keyword="2026年", anchor_cols=(2, 4), end_keyword="年度合计",
        )
        return {"sheet_name": sname, "sheet_state": sstate, "sheet_type": "multi_table", "kv_fields": [], "tables": [t1, t2, t3]}

    # 11. 1.2.2.1油料费&维修费明细（运营）（3 张动态车辆台账，只生成罗列表，支持锚点定位）
    if "油料费" in sname or "维修费明细" in sname:
        r1 = _find_row_containing(ws_f, "燃油车辆类型", (1, 4), 1, 10) or 2
        r2 = _find_row_containing(ws_f, "新能源车辆类型", (1, 4), r1 + 5, ws_f.max_row)
        r3 = _find_row_containing(ws_f, "燃气车辆类型", (1, 4), (r2 or r1) + 5, ws_f.max_row)
        tables = []
        bounds = [
            ("燃油车辆明细", "燃油车辆类型", r1, (r2 - 1) if r2 else ws_f.max_row),
        ]
        if r2:
            bounds.append(("新能源车辆明细", "新能源车辆类型", r2, (r3 - 1) if r3 else ws_f.max_row))
        if r3:
            bounds.append(("燃气车辆明细", "燃气车辆类型", r3, ws_f.max_row))
        for idx, (ttl, kw, rs, re_r) in enumerate(bounds, 1):
            tables.append(_build_fixed_table(
                ws_f, ws_v, grid, sname, f"{sname}__T{idx}", ttl,
                hdr_start=rs, hdr_end=rs + 1, data_start=rs + 2, data_end=re_r,
                col_start=1, col_end=ws_f.max_column,
                label_cols=[2, 3], seq_cols=[1], note_cols=[4, 19, 32],
                is_ledger=True, anchor_keyword=kw, anchor_cols=(1, 4),
            ))
        return {"sheet_name": sname, "sheet_state": sstate, "sheet_type": "ledger", "kv_fields": [], "tables": tables}

    # 12. 1.2.3劳务成本-其他成本统计
    if "其他成本统计" in sname:
        r_hdr = _find_row_containing(ws_f, "项目明细", (1, 4), 1, 10) or 3
        r_note = _find_row_containing(ws_f, "填写说明", (1, 4), r_hdr + 2, ws_f.max_row) or (ws_f.max_row + 1)
        t1 = _build_fixed_table(
            ws_f, ws_v, grid, sname, f"{sname}__T1", sname,
            hdr_start=r_hdr, hdr_end=r_hdr, data_start=r_hdr + 1, data_end=r_note - 1,
            col_start=1, col_end=min(ws_f.max_column, 23),
            label_cols=[1, 3], seq_cols=[2], note_cols=[9, 23], carry_label_cols=[1],
        )
        return {"sheet_name": sname, "sheet_state": sstate, "sheet_type": "matrix", "kv_fields": [], "tables": [t1]}

    # 13. 1.3管理费用（含 …. 扩展行 -> 3 张子表锚点定位并支持自动降级罗列）
    if "管理费用" in sname:
        r1 = _find_row_containing(ws_f, "岗位明细", (1, 4), 1, 10) or 3
        r2 = _find_row_containing(ws_f, "车辆、设备类型", (1, 4), r1 + 5, 65) or 40
        r3 = _find_row_containing(ws_f, "项目明细", (1, 4), r2 + 5, 95) or 71
        t1 = _build_fixed_table(
            ws_f, ws_v, grid, sname, f"{sname}__T1", "管理人工成本",
            r1, r1 + 2, r1 + 3, r2 - 2, 1, 17, [1, 2, 3], carry_label_cols=[1, 2],
            allow_downgrade=True, anchor_keyword="岗位明细", anchor_cols=(1, 4),
        )
        t2 = _build_fixed_table(
            ws_f, ws_v, grid, sname, f"{sname}__T2", "管理设备设施成本",
            r2, r2 + 1, r2 + 2, r3 - 2, 1, 17, [1, 2, 3], note_cols=[4, 5, 6, 17], carry_label_cols=[1, 2],
            allow_downgrade=True, anchor_keyword="车辆、设备类型", anchor_cols=(1, 4),
        )
        t3 = _build_fixed_table(
            ws_f, ws_v, grid, sname, f"{sname}__T3", "其他管理费用",
            r3, r3 + 1, r3 + 2, ws_f.max_row, 1, min(ws_f.max_column, 33), [1, 3], seq_cols=[2],
            note_cols=[31, 32, 33], carry_label_cols=[1],
            allow_downgrade=True, anchor_keyword="项目明细", anchor_cols=(1, 4),
        )
        return {"sheet_name": sname, "sheet_state": sstate, "sheet_type": "multi_table", "kv_fields": [], "tables": [t1, t2, t3]}

    # 14. 1.4销售费用、财务费用
    if "销售费用" in sname or "财务费用" in sname:
        r_hdr = _find_row_containing(ws_f, "项目内容", (1, 5), 1, 10) or 3
        r_end = _find_row_containing(ws_f, "增加贷款内容", (1, 5), r_hdr + 2, ws_f.max_row) or (ws_f.max_row + 1)
        t1 = _build_fixed_table(
            ws_f, ws_v, grid, sname, f"{sname}__T1", sname,
            hdr_start=max(1, r_hdr - 1), hdr_end=r_hdr, data_start=r_hdr + 1, data_end=r_end - 1,
            col_start=1, col_end=min(ws_f.max_column, 33),
            label_cols=[1, 2, 4], seq_cols=[3], note_cols=[5, 33], carry_label_cols=[1, 2],
        )
        return {"sheet_name": sname, "sheet_state": sstate, "sheet_type": "matrix", "kv_fields": [], "tables": [t1]}

    # 15. 贷款明细表（动态台账，只生成罗列表）
    if "贷款明细" in sname:
        r_hdr = _find_row_containing(ws_f, "信贷主体", (1, 4), 1, 10) or 3
        t1 = _build_fixed_table(
            ws_f, ws_v, grid, sname, f"{sname}__T1", "贷款明细台账",
            hdr_start=r_hdr, hdr_end=r_hdr, data_start=r_hdr + 1, data_end=ws_f.max_row,
            col_start=1, col_end=ws_f.max_column,
            label_cols=[2, 3], seq_cols=[1], note_cols=[5, 7, 8, 9, 11, 13],
            is_ledger=True, anchor_keyword="信贷主体", anchor_cols=(1, 4),
        )
        return {"sheet_name": sname, "sheet_state": sstate, "sheet_type": "ledger", "kv_fields": [], "tables": [t1]}

    # 16. 1.5增值税及附加
    if "增值税" in sname:
        r_hdr = _find_row_containing(ws_f, "费用类别", (1, 4), 1, 15) or 9
        t1 = _build_fixed_table(
            ws_f, ws_v, grid, sname, f"{sname}__T1", sname,
            hdr_start=r_hdr, hdr_end=r_hdr, data_start=r_hdr + 1, data_end=ws_f.max_row,
            col_start=1, col_end=min(ws_f.max_column, 16),
            label_cols=[1, 2], note_cols=[16],
        )
        return {"sheet_name": sname, "sheet_state": sstate, "sheet_type": "matrix", "kv_fields": [], "tables": [t1]}

    # 17. 1.6资本支出计划（上：含 4 处插入明细行提示支持降级，下：折旧/摊销汇总锚点定位）
    if "资本支出" in sname:
        r1 = _find_row_containing(ws_f, "资产明细", (1, 4), 1, 10) or 3
        r2 = _find_row_containing(ws_f, "期初资产月折旧额", (1, 4), r1 + 5, ws_f.max_row) or 44
        r_note = _find_row_containing(ws_f, "说明：", (1, 4), r2 + 1, ws_f.max_row) or (ws_f.max_row + 1)
        t1 = _build_fixed_table(
            ws_f, ws_v, grid, sname, f"{sname}__T1", "资产增减变动表",
            hdr_start=r1, hdr_end=r1 + 1, data_start=r1 + 2, data_end=r2 - 2,
            col_start=1, col_end=min(ws_f.max_column, 20),
            label_cols=[1, 2], note_cols=[3, 18, 19, 20],
            allow_downgrade=True, anchor_keyword="资产明细", anchor_cols=(1, 4),
        )
        t2 = _build_fixed_table(
            ws_f, ws_v, grid, sname, f"{sname}__T2", "资产折旧/摊销汇总表",
            hdr_start=r2, hdr_end=r2 + 1, data_start=r2 + 2, data_end=r_note - 1,
            col_start=1, col_end=min(ws_f.max_column, 19),
            label_cols=[1], note_cols=[18, 19],
            allow_downgrade=True, anchor_keyword="期初资产月折旧额", anchor_cols=(1, 4), end_keyword="说明：",
        )
        return {"sheet_name": sname, "sheet_state": sstate, "sheet_type": "multi_table", "kv_fields": [], "tables": [t1, t2]}

    # 18. 隐藏：资产负债表
    if "资产负债表" in sname:
        r_hdr = _find_row_containing(ws_f, "科目", (1, 5), 1, 10) or 3
        t1 = _build_fixed_table(
            ws_f, ws_v, grid, sname, f"{sname}__T1", sname,
            hdr_start=r_hdr, hdr_end=r_hdr, data_start=r_hdr + 1, data_end=ws_f.max_row,
            col_start=3, col_end=5, label_cols=[3],
        )
        return {"sheet_name": sname, "sheet_state": sstate, "sheet_type": "matrix", "kv_fields": [], "tables": [t1]}

    # 19. 隐藏：利润表（修复：不再被误判成 kv_form！）
    if sname.strip() == "利润表":
        r_hdr = _find_row_containing(ws_f, "2027年预计", (1, 8), 1, 10) or 2
        t1 = _build_fixed_table(
            ws_f, ws_v, grid, sname, f"{sname}__T1", sname,
            hdr_start=r_hdr, hdr_end=r_hdr, data_start=r_hdr + 2, data_end=ws_f.max_row,
            col_start=2, col_end=6, label_cols=[2, 3],
        )
        return {"sheet_name": sname, "sheet_state": sstate, "sheet_type": "matrix", "kv_fields": [], "tables": [t1]}

    # 20. 其他未预置自定义表 -> 回退通用识别
    det = detect_sheet(ws_f, ws_v)
    tables = []
    for t in det.tables:
        col_indices = [c.col_idx for c in t.columns]
        rcm = {str(r.row_idx): r.full_path for r in t.rows if not r.is_section_only and not r.is_placeholder}
        tables.append({
            "table_id": t.table_id, "title": t.title,
            "header_start_row": t.header_start_row, "header_end_row": t.header_end_row,
            "data_start_row": t.data_start_row, "data_end_row": t.data_end_row,
            "is_ledger": False,
            "header_snapshot": _extract_header_snapshot(ws_f, t.header_start_row, t.header_end_row, col_indices),
            "row_check_map": rcm,
            "formula_check_coords": [],
            "columns": [
                {"col_idx": c.col_idx, "col_letter": c.col_letter, "levels": c.levels, "full_path": c.full_path, "role": c.role, "sample_values": []}
                for c in t.columns
            ],
            "rows": [
                {"row_idx": r.row_idx, "code": r.code or f"R{r.row_idx}", "local_seq": r.code, "levels": list(r.group_labels) + ([r.label] if r.label else []), "full_path": r.full_path, "row_key": f"R{r.row_idx}", "is_placeholder": r.is_placeholder, "is_section_only": r.is_section_only}
                for r in t.rows
            ],
        })
    return {
        "sheet_name": sname, "sheet_state": sstate, "sheet_type": det.sheet_type,
        "kv_fields": [
            {"section": f.section, "label": f.label, "label_coord": f.label_coord, "value_coord": f.value_coord, "sample_value": f.sample_value, "is_custom_blank": f.is_custom_blank}
            for f in det.kv_fields
        ],
        "tables": tables,
    }


def analyze_manguo_workbook(xlsx_path: str) -> Dict[str, Any]:
    wb_f = openpyxl.load_workbook(xlsx_path, data_only=False)
    wb_v = openpyxl.load_workbook(xlsx_path, data_only=True)
    try:
        sheets = []
        for sn in wb_f.sheetnames:
            sheets.append(_analyze_manguo_sheet(wb_f[sn], wb_v[sn]))
        return {
            "file_path": os.path.abspath(xlsx_path),
            "file_name": os.path.basename(xlsx_path),
            "template_mode": "manguo",
            "col_fingerprint": "manguo_v1",
            "full_fingerprint": "manguo_v1",
            "sheets": sheets,
        }
    finally:
        wb_f.close()
        wb_v.close()


# ------------------------- 通用防篡改格式验证 + 锚点定位 + 一次读盘提取 -------------------------

def _resolve_sheet_table_bounds(ws_f, base_tables: List[Dict[str, Any]]) -> List[Dict[str, int]]:
    """
    为工作表内每张子表解析在当前底稿中的实际坐标区间：
    - 对动态台账 (is_ledger) 或允许降级表 (allow_downgrade)，按锚点关键字顺序定位，
      避免上方插行导致下方子表（如 1.2.2 月度表、1.6 折旧表、1.2.2.1 车辆分段、1.3 第2/3表）错位误报。
    - 对严格固定表，直接使用基准坐标。
    """
    n = len(base_tables)
    hdr_starts: List[int] = []
    search_from = 1
    for bt in base_tables:
        base_hs = bt["header_start_row"]
        if bt.get("is_ledger") or bt.get("allow_downgrade"):
            kw = bt.get("anchor_keyword", "")
            acols = bt.get("anchor_cols") or [1, 5]
            c1, c2 = int(acols[0]), int(acols[1])
            found = _find_row_containing(ws_f, kw, (c1, c2), search_from, ws_f.max_row) if kw else None
            hs = found if found is not None else base_hs
        else:
            hs = base_hs
        hdr_starts.append(hs)
        hdr_span = bt.get("hdr_span", bt["header_end_row"] - bt["header_start_row"])
        search_from = max(search_from + 1, hs + hdr_span + 1)

    bounds: List[Dict[str, int]] = []
    for i, bt in enumerate(base_tables):
        hs = hdr_starts[i]
        hdr_span = bt.get("hdr_span", bt["header_end_row"] - bt["header_start_row"])
        data_offset = bt.get("data_offset", bt["data_start_row"] - bt["header_start_row"])
        he = hs + hdr_span
        ds = hs + data_offset
        if bt.get("is_ledger") or bt.get("allow_downgrade"):
            upper_limit = (hdr_starts[i + 1] - 1) if (i + 1 < n and hdr_starts[i + 1] > ds) else ws_f.max_row
            end_kw = bt.get("end_keyword", "")
            if end_kw:
                acols = bt.get("anchor_cols") or [1, 5]
                found_end = _find_row_containing(ws_f, end_kw, (1, max(4, int(acols[1]))), ds, upper_limit)
                if found_end is not None:
                    de = (found_end - 1) if end_kw in ("说明：", "说明:", "填写说明") else found_end
                else:
                    de = upper_limit
            else:
                de = upper_limit
        else:
            de = min(ws_f.max_row, bt.get("data_end_row", ws_f.max_row))
        bounds.append({
            "hdr_start": hs,
            "hdr_end": he,
            "data_start": ds,
            "data_end": max(ds - 1, de),
            "row_offset": hs - bt["header_start_row"],
        })
    return bounds


def _extract_dynamic_rows(
    ws_f,
    ws_v,
    bt: Dict[str, Any],
    d_start: int,
    d_end: int,
    is_semi_fixed: bool = False,
) -> List[Dict[int, Any]]:
    """提取动态台账或降级表中所有真实非空业务行（跳过空行、占位行、在此行之上、小计/合计行）。"""
    all_cols = bt.get("all_columns", bt.get("selected_columns", []))
    col_indices = [c["col_idx"] for c in all_cols]
    label_cols = [c["col_idx"] for c in all_cols if c.get("role") == "row_label"]
    metric_cols = [c["col_idx"] for c in all_cols if c.get("role") == "metric"]
    note_cols = [c["col_idx"] for c in all_cols if c.get("role") == "note"]

    grid_v = SheetGrid(ws_v, ws_v)
    grid_f = SheetGrid(ws_f, ws_f)
    records: List[Dict[int, Any]] = []
    last_cat: Dict[int, Any] = {}
    is_capex_t1 = ("资产增减变动" in bt.get("title", ""))

    for r in range(d_start, min(ws_f.max_row, d_end) + 1):
        # 检查前几列是否到达表底说明区或跳过/小计行
        head_cols = col_indices[:6]
        first_txts = []
        for c in head_cols:
            v_cell = ws_v.cell(r, c).value
            if v_cell is None:
                vf_cell = ws_f.cell(r, c).value
                if isinstance(vf_cell, str) and not vf_cell.startswith("="):
                    v_cell = vf_cell
            first_txts.append(clean_text(v_cell))
        joined_head = " ".join(x for x in first_txts if x)
        if any(joined_head.startswith(mk) or mk in joined_head for mk in MANGUO_FOOTER_STOP_MARKERS):
            break
        if any(mk in joined_head for mk in MANGUO_LEDGER_SKIP_MARKERS):
            continue

        # 跳过合计/小计行（罗列表只列真实明细行，不重复列小计）
        is_total_row = False
        check_t_cols = list(dict.fromkeys(label_cols + head_cols[:4]))
        for tc in check_t_cols:
            tv = clean_text(ws_v.cell(r, tc).value)
            if not tv:
                vf_t = ws_f.cell(r, tc).value
                if isinstance(vf_t, str) and not vf_t.startswith("="):
                    tv = clean_text(vf_t)
            if tv and (tv in MANGUO_LEDGER_TOTAL_MARKERS or tv.endswith(("合计", "小计", "总计"))):
                is_total_row = True
                break
        if is_total_row:
            continue

        # 更新大类 carry（例如 1.2.2 办公设备、家具 / 1.3 其他管理费用）
        for lc in label_cols[:-1]:
            lv = clean_text(grid_v.merged_val(r, lc))
            if not lv:
                lv_f = grid_f.merged_val(r, lc)
                if isinstance(lv_f, str) and not lv_f.startswith("="):
                    lv = clean_text(lv_f)
            if lv and not _is_placeholder_text(lv):
                last_cat[lc] = lv

        has_direct_label = False
        for lc in label_cols:
            raw_v = ws_v.cell(r, lc).value
            if raw_v is None:
                vf_l = ws_f.cell(r, lc).value
                if isinstance(vf_l, str) and not vf_l.startswith("="):
                    raw_v = vf_l
            raw_l = clean_text(raw_v)
            if raw_l and not _is_placeholder_text(raw_l):
                has_direct_label = True
                break

        has_nonzero_metric = False
        for mc in metric_cols:
            num = to_float(ws_v.cell(r, mc).value)
            if num is None:
                vf = ws_f.cell(r, mc).value
                if is_number(vf):
                    num = float(vf)
            if num is not None and abs(num) > 1e-9:
                has_nonzero_metric = True
                break

        has_extra_note = False
        for nc in note_cols:
            nv = clean_text(ws_v.cell(r, nc).value)
            if nv and not _is_placeholder_text(nv) and nv not in ("？辆", "?辆"):
                has_extra_note = True
                break

        if is_capex_t1:
            # 1.6 资产增减变动表：过滤掉只有预设大类名称但无明细名称且金额全为0的模板空槽
            detail_name = clean_text(ws_v.cell(r, 2).value)
            if not detail_name:
                vf2 = ws_f.cell(r, 2).value
                if isinstance(vf2, str) and not vf2.startswith("="):
                    detail_name = clean_text(vf2)
            if (not detail_name or _is_placeholder_text(detail_name)) and not has_nonzero_metric:
                continue
        elif is_semi_fixed:
            if not has_direct_label and not has_nonzero_metric and not has_extra_note:
                continue
        else:
            if not has_direct_label:
                continue

        rec: Dict[int, Any] = {}
        for c in col_indices:
            v = ws_v.cell(r, c).value
            if v is None:
                vf = ws_f.cell(r, c).value
                if is_number(vf):
                    v = vf
                elif isinstance(vf, str) and not vf.startswith("="):
                    v = vf
                elif c in label_cols:
                    mv = grid_v.merged_val(r, c)
                    if mv is None:
                        mv_f = grid_f.merged_val(r, c)
                        if isinstance(mv_f, str) and not mv_f.startswith("="):
                            mv = mv_f
                    v = mv if mv is not None else last_cat.get(c)
            rec[c] = v
        records.append(rec)

    return records


def _extract_ledger_rows(ws_f, ws_v, bt: Dict[str, Any], d_start: Optional[int] = None, d_end: Optional[int] = None) -> List[Dict[int, Any]]:
    ds = d_start if d_start is not None else bt["data_start_row"]
    de = d_end if d_end is not None else min(ws_f.max_row, bt.get("data_end_row", ws_f.max_row))
    return _extract_dynamic_rows(ws_f, ws_v, bt, ds, de, is_semi_fixed=False)


def _extract_row_signature(
    ws_f,
    ws_v,
    bt: Dict[str, Any],
    d_start: int,
    d_end: int,
) -> Tuple[int, Tuple[Tuple[int, str], ...]]:
    """
    提取半固定子表的有效行签名 (数据区总跨度行数, 非占位行(相对偏移, 规范行标签)元组)。
    用于跨底稿自动识别各单位明细行是否一致（含增删行、在 ... 处填写不同自定义明细项）。
    """
    all_cols = bt.get("all_columns", bt.get("selected_columns", []))
    label_cols = [c["col_idx"] for c in all_cols if c.get("role") == "row_label"]
    sig_items: List[Tuple[int, str]] = []
    eff_end = d_start - 1

    for r in range(d_start, min(ws_f.max_row, d_end) + 1):
        parts: List[str] = []
        for lc in label_cols:
            v = ws_v.cell(r, lc).value
            if v is None:
                vf = ws_f.cell(r, lc).value
                if isinstance(vf, str) and not vf.startswith("="):
                    v = vf
            txt = clean_text(v)
            if txt:
                parts.append(txt)
        joined = " | ".join(parts)
        if any(joined.startswith(mk) or mk in joined for mk in MANGUO_FOOTER_STOP_MARKERS):
            break
        if any(mk in joined for mk in MANGUO_LEDGER_SKIP_MARKERS):
            continue
        eff_end = r
        if not joined or _is_placeholder_text(joined):
            continue
        sig_items.append((r - d_start, joined))

    span = max(0, eff_end - d_start + 1)
    return span, tuple(sig_items)


def _compute_downgraded_and_notices(
    target_sheets: List[Dict[str, Any]],
    file_metas: List[Dict[str, Any]],
) -> Tuple[Dict[str, Dict[str, Any]], List[Dict[str, Any]]]:
    """
    跨全部通过校验的底稿汇总明细行一致性，识别需要固定仅罗列或自动降级为罗列表的 Sheet。
    file_metas 每项形如: {"file_name": str, "sheet_row_meta": {sname: {tid: {...}}}}
    """
    downgraded_sheets: Dict[str, Dict[str, Any]] = {}
    notices: List[Dict[str, Any]] = []

    for s_cfg in target_sheets:
        if s_cfg.get("sheet_type") in ("kv_form", "reference"):
            continue
        sname = s_cfg["sheet_name"]
        base_tables = [t for t in s_cfg.get("tables", []) if t.get("enabled", True)]
        if not base_tables:
            continue
        merge_basis = s_cfg.get("merge_basis", "auto") or "auto"

        # 0. 手动指定为「仅生成罗列表」
        if merge_basis == "list_only":
            total_recs = 0
            for fm in file_metas:
                smeta = fm.get("sheet_row_meta", {}).get(sname, {})
                total_recs += sum(int(smeta.get(t["table_id"], {}).get("record_count", 0)) for t in base_tables)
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

        # 手动指定了按坐标/指定列/行标题对齐 -> 尊重手选，不自动降级
        if merge_basis != "auto":
            continue

        # 1. 纯动态台账表（如合同台账、油料费明细、贷款明细表）-> 固定仅生成罗列表
        if s_cfg.get("sheet_type") == "ledger":
            counts = []
            total_recs = 0
            for fm in file_metas:
                smeta = fm.get("sheet_row_meta", {}).get(sname, {})
                cnt = sum(int(smeta.get(t["table_id"], {}).get("record_count", 0)) for t in base_tables)
                counts.append((fm["file_name"], cnt))
                total_recs += cnt
            if counts:
                c_min = min(c for _, c in counts)
                c_max = max(c for _, c in counts)
                detail = f"行数不固定，已提取 {len(counts)} 份底稿共 {total_recs} 条有效明细（各底稿 {c_min}~{c_max} 条）"
            else:
                detail = "行数不固定，按各底稿有效明细自动纵向罗列"
            info = {
                "sheet_name": sname,
                "kind": "ledger",
                "mode_label": "固定仅罗列",
                "reason": DOWNGRADE_REASON_TEXT,
                "detail": detail,
            }
            downgraded_sheets[sname] = info
            notices.append(info)
            continue

        # 2. 半固定 / 混合表：检查各子表是否存在与基准行结构不一致、或单位间明细行/自定义行不一致
        has_any_downgrade_table = any(t.get("allow_downgrade") for t in base_tables)
        has_any_ledger_subtable = any(t.get("is_ledger") for t in base_tables)
        if not has_any_downgrade_table and not has_any_ledger_subtable:
            continue

        inconsistent_reasons: List[str] = []
        for bt in base_tables:
            tid = bt["table_id"]
            if bt.get("is_ledger"):
                continue
            if not bt.get("allow_downgrade"):
                continue
            mismatch_files: List[str] = []
            sig_to_files: Dict[Any, List[str]] = {}
            span_pairs: List[Tuple[str, int]] = []
            for fm in file_metas:
                tmeta = fm.get("sheet_row_meta", {}).get(sname, {}).get(tid, {})
                if tmeta.get("row_mismatch"):
                    mismatch_files.append(fm["file_name"])
                sig = tmeta.get("row_sig")
                span = int(tmeta.get("row_span", 0))
                span_pairs.append((fm["file_name"], span))
                if sig is not None:
                    sig_to_files.setdefault(sig, []).append(fm["file_name"])

            sub_ttl = bt["title"] if len(base_tables) > 1 else sname
            if mismatch_files:
                sample = "、".join(mismatch_files[:3]) + (f" 等{len(mismatch_files)}份" if len(mismatch_files) > 3 else "")
                inconsistent_reasons.append(f"「{sub_ttl}」存在增删行或行项变动（{sample}）")
            elif len(sig_to_files) > 1:
                spans = [sp for _, sp in span_pairs]
                if spans and min(spans) != max(spans):
                    inconsistent_reasons.append(f"「{sub_ttl}」各单位行数不一致（{min(spans)}~{max(spans)}行）")
                else:
                    inconsistent_reasons.append(f"「{sub_ttl}」各单位自定义明细项名称不一致（共 {len(sig_to_files)} 种行结构）")

        if inconsistent_reasons:
            detail = "；".join(inconsistent_reasons)
            info = {
                "sheet_name": sname,
                "kind": "downgraded",
                "mode_label": "自动降级为罗列表",
                "reason": DOWNGRADE_REASON_TEXT,
                "detail": detail,
            }
            downgraded_sheets[sname] = info
            notices.append(info)
        elif has_any_ledger_subtable:
            # 混合表（如 1.2.1）：上方汇总简表完全一致可加总，下方逐月明细为动态台账仅罗列
            led_tbs = [t for t in base_tables if t.get("is_ledger")]
            total_recs = 0
            for fm in file_metas:
                smeta = fm.get("sheet_row_meta", {}).get(sname, {})
                total_recs += sum(int(smeta.get(t["table_id"], {}).get("record_count", 0)) for t in led_tbs)
            notices.append({
                "sheet_name": sname,
                "kind": "hybrid_ledger",
                "mode_label": "简表加总+明细罗列",
                "reason": "上方汇总简表行一致可正常加总；下方动态明细由于行数不一致，只能生成罗列表",
                "detail": f"下方明细已提取 {total_recs} 条有效记录，将在该表下方及明细页中罗列展示",
            })

    return downgraded_sheets, notices


def _validate_single_manguo_file(
    fpath: str,
    folder_path: str,
    profile: Dict[str, Any],
    target_sheets: List[Dict[str, Any]],
    kv_sheet_cfg: Optional[Dict[str, Any]],
) -> Tuple[bool, Dict[str, Any]]:
    fname = os.path.basename(fpath)
    rel_path = os.path.relpath(fpath, folder_path)
    reasons: List[str] = []
    error_type = "格式被改动"
    dimensions: Dict[str, str] = {}
    fixed_values: Dict[str, Dict[str, Dict[Tuple[int, int], Any]]] = {}
    ledger_rows: Dict[str, Dict[str, List[Dict[int, Any]]]] = {}
    dynamic_rows: Dict[str, Dict[str, List[Dict[int, Any]]]] = {}
    sheet_row_meta: Dict[str, Dict[str, Dict[str, Any]]] = {}
    uncached_formula_count = 0
    tampered_formulas: List[str] = []

    wb_f = None
    wb_v = None
    try:
        wb_f = openpyxl.load_workbook(fpath, data_only=False)
        wb_v = openpyxl.load_workbook(fpath, data_only=True)
    except Exception as e:
        return False, {
            "file_path": fpath, "file_name": fname, "rel_path": rel_path,
            "error_type": "识别出错", "reasons": [f"文件读取或解析失败：{e}"],
        }

    try:
        # 1. 校验基础信息表头坐标（防止偷改基础信息行）
        if kv_sheet_cfg:
            kv_name = kv_sheet_cfg["sheet_name"]
            actual_kv = kv_name if kv_name in wb_f.sheetnames else next((n for n in wb_f.sheetnames if n.strip() == kv_name.strip()), None)
            if not actual_kv:
                reasons.append(f"缺少基础信息表「{kv_name}」")
            else:
                ws_kv = wb_v[actual_kv]
                kv_fields = kv_sheet_cfg.get("selected_kv_fields", [])
                for f in kv_fields:
                    exp_lbl = clean_text(f["label"])
                    act_lbl = clean_text(ws_kv[f["label_coord"]].value)
                    if exp_lbl and act_lbl != exp_lbl:
                        reasons.append(f"「{kv_name}」{f['label_coord']} 字段名被修改：基准为「{exp_lbl}」，当前为「{act_lbl or '空'}」")
                dimensions = extract_kv_from_sheet(ws_kv, kv_fields)

        # 2. 对每张参与合并的 Sheet 执行通用防篡改格式校验 + 锚点定位 + 坐标提取
        for s_cfg in target_sheets:
            if s_cfg["sheet_type"] in ("kv_form", "reference"):
                continue
            sname = s_cfg["sheet_name"]
            actual_sname = sname if sname in wb_f.sheetnames else next((n for n in wb_f.sheetnames if n.strip() == sname.strip()), None)
            if not actual_sname:
                reasons.append(f"缺少工作表「{sname}」")
                continue

            ws_f = wb_f[actual_sname]
            ws_v = wb_v[actual_sname]
            merge_basis = s_cfg.get("merge_basis", "auto") or "auto"
            base_tables = [t for t in s_cfg.get("tables", []) if t.get("enabled", True)]
            fixed_values[sname] = {}
            ledger_rows[sname] = {}
            dynamic_rows[sname] = {}
            sheet_row_meta[sname] = {}

            resolved_bounds = _resolve_sheet_table_bounds(ws_f, base_tables)

            for bt, bnd in zip(base_tables, resolved_bounds):
                tid = bt["table_id"]
                t_label = f"「{sname}」" if len(base_tables) == 1 else f"「{sname} - {bt['title']}」"
                all_cols = bt.get("all_columns", bt.get("selected_columns", []))
                col_indices = [c["col_idx"] for c in all_cols]
                act_hs = bnd["hdr_start"]
                act_he = bnd["hdr_end"]
                act_ds = bnd["data_start"]
                act_de = bnd["data_end"]
                r_off = bnd["row_offset"]

                # 2a. 逐列校验表头是否被篡改/插删列（始终严格阻断！）
                hdr_snap = bt.get("header_snapshot") or {}
                if hdr_snap and merge_basis != "list_only":
                    actual_snap = _extract_header_snapshot(ws_f, act_hs, act_he, col_indices)
                    col_diffs = []
                    for c_str, exp_txt in hdr_snap.items():
                        act_txt = actual_snap.get(c_str, "")
                        if exp_txt and act_txt != exp_txt:
                            c_let = get_column_letter(int(c_str))
                            col_diffs.append(f"{c_let}列(基准「{exp_txt}」≠当前「{act_txt or '空'}」)")
                            if len(col_diffs) >= 4:
                                break
                    if col_diffs:
                        reasons.append(f"{t_label}表头不一致（疑似偷改列名或增删列）：{'；'.join(col_diffs)}")
                        continue

                # 2b. 纯动态台账表 或 手选「仅生成罗列表」：按动态区间提取有效业务行
                if bt.get("is_ledger", False) or merge_basis == "list_only":
                    recs = _extract_dynamic_rows(ws_f, ws_v, bt, act_ds, act_de, is_semi_fixed=(not bt.get("is_ledger", False)))
                    ledger_rows[sname][tid] = recs
                    dynamic_rows[sname][tid] = recs
                    sheet_row_meta[sname][tid] = {
                        "is_ledger": True,
                        "record_count": len(recs),
                        "row_mismatch": False,
                    }
                    continue

                # 2b-custom. 用户手动指定了合并依据（coord / label / col:<列名>）
                if merge_basis != "auto":
                    metric_cols = [c["col_idx"] for c in all_cols if c.get("role") == "metric"]
                    all_rows_meta = bt.get("all_rows", bt.get("selected_rows", []))
                    tbl_vals: Dict[Tuple[int, int], Any] = {}
                    if merge_basis == "coord":
                        for rm in all_rows_meta:
                            if rm.get("is_section_only"):
                                continue
                            r_base = rm["row_idx"]
                            r_act = r_base + r_off
                            for c_i in metric_cols:
                                vv = ws_v.cell(r_act, c_i).value
                                if vv is None:
                                    vf = ws_f.cell(r_act, c_i).value
                                    if is_number(vf):
                                        vv = vf
                                    elif isinstance(vf, str) and vf.startswith("="):
                                        uncached_formula_count += 1
                                tbl_vals[(r_base, c_i)] = vv
                    else:
                        # label 或 col:<path>：按行文本/指定列文本匹配到基准 r_base
                        grid_f = SheetGrid(ws_f, ws_f)
                        grid_v = SheetGrid(ws_v, ws_v)
                        target_col_idx = None
                        if merge_basis.startswith("col:"):
                            tpath = merge_basis[4:]
                            target_col_idx = next((c["col_idx"] for c in all_cols if c["full_path"] == tpath), None)
                        label_col_idxs = [c["col_idx"] for c in all_cols if c.get("role") == "row_label"]

                        base_key_counts: Dict[str, int] = {}
                        base_items: List[Tuple[str, int]] = []
                        for rm in all_rows_meta:
                            if rm.get("is_section_only") or rm.get("is_placeholder"):
                                continue
                            if merge_basis.startswith("col:"):
                                bk = clean_text((rm.get("col_vals") or {}).get(merge_basis[4:], ""))
                            else:
                                bk = clean_text(rm.get("full_path", ""))
                            if not bk or _is_placeholder_text(bk):
                                continue
                            base_items.append((bk, rm["row_idx"]))
                            base_key_counts[bk] = base_key_counts.get(bk, 0) + 1

                        has_dups = any(cnt > 1 for cnt in base_key_counts.values())
                        base_map: Dict[str, int] = {}
                        occ_b: Dict[str, int] = {}
                        for bk, rb in base_items:
                            if has_dups:
                                occ_b[bk] = occ_b.get(bk, 0) + 1
                                base_map[f"{bk}#{occ_b[bk]}"] = rb
                            else:
                                base_map[bk] = rb

                        occ_d: Dict[str, int] = {}
                        for r_act in range(act_ds, min(ws_f.max_row, act_de) + 1):
                            if target_col_idx is not None:
                                dv = clean_text(grid_v.merged_val(r_act, target_col_idx)) or clean_text(grid_f.merged_val(r_act, target_col_idx))
                            else:
                                parts = [clean_text(grid_v.merged_val(r_act, lc)) or clean_text(grid_f.merged_val(r_act, lc)) for lc in label_col_idxs]
                                parts = [p for p in parts if p]
                                dv = " > ".join(dict.fromkeys(parts))
                            if not dv or _is_placeholder_text(dv):
                                continue
                            if has_dups:
                                occ_d[dv] = occ_d.get(dv, 0) + 1
                                r_base = base_map.get(f"{dv}#{occ_d[dv]}")
                            else:
                                r_base = base_map.get(dv)
                            if r_base is None:
                                continue
                            for c_i in metric_cols:
                                vv = ws_v.cell(r_act, c_i).value
                                if vv is None:
                                    vf = ws_f.cell(r_act, c_i).value
                                    if is_number(vf):
                                        vv = vf
                                    elif isinstance(vf, str) and vf.startswith("="):
                                        uncached_formula_count += 1
                                if (r_base, c_i) in tbl_vals:
                                    old_n, new_n = to_float(tbl_vals[(r_base, c_i)]), to_float(vv)
                                    if old_n is not None and new_n is not None:
                                        tbl_vals[(r_base, c_i)] = round(old_n + new_n, 6)
                                        continue
                                tbl_vals[(r_base, c_i)] = vv
                    fixed_values[sname][tid] = tbl_vals
                    continue

                # 2c. 固定/半固定模板表：逐行校验科目坐标
                row_check_map = bt.get("row_check_map") or {}
                allow_dg = bool(bt.get("allow_downgrade", False))
                row_diffs: List[str] = []
                if row_check_map:
                    grid_f = SheetGrid(ws_f, ws_f)
                    label_col_idxs = [c["col_idx"] for c in all_cols if c.get("role") == "row_label"]
                    for r_str, exp_txt in row_check_map.items():
                        r_base = int(r_str)
                        r_act = r_base + (r_off if allow_dg else 0)
                        if r_act > ws_f.max_row or r_act < 1:
                            row_diffs.append(f"第{r_base}行缺失(基准「{exp_txt}」)")
                        else:
                            act_parts = [clean_text(grid_f.merged_val(r_act, lc)) for lc in label_col_idxs]
                            act_parts = [p for p in act_parts if p]
                            act_txt = " | ".join(act_parts)
                            if clean_text(act_txt) != clean_text(exp_txt) and clean_text(exp_txt) not in clean_text(act_txt):
                                row_diffs.append(f"第{r_act}行错位或改名(基准「{exp_txt}」≠当前「{act_txt or '空'}」)")
                        if len(row_diffs) >= 4:
                            break

                # 若是允许降级的半固定表：记录行签名并提取动态明细行，行结构不一致时不报错，改为自动降级罗列！
                if allow_dg:
                    row_span, row_sig = _extract_row_signature(ws_f, ws_v, bt, act_ds, act_de)
                    dyn_recs = _extract_dynamic_rows(ws_f, ws_v, bt, act_ds, act_de, is_semi_fixed=True)
                    dynamic_rows[sname][tid] = dyn_recs
                    sheet_row_meta[sname][tid] = {
                        "is_ledger": False,
                        "allow_downgrade": True,
                        "row_mismatch": bool(row_diffs),
                        "row_diffs": row_diffs,
                        "row_span": row_span,
                        "row_sig": row_sig,
                        "record_count": len(dyn_recs),
                        "row_offset": r_off,
                    }
                    if row_diffs:
                        # 存在增删行/改名行 -> 不阻断文件，保留 dynamic_rows 供降级罗列使用
                        continue
                elif row_diffs:
                    # 严格固定表（预算表/1.1/1.2.3/1.4/1.5等）-> 严格阻断报错！
                    reasons.append(f"{t_label}行结构不一致（疑似偷偷插行/删行或修改科目）：{'；'.join(row_diffs)}")
                    continue

                # 2d. 核心小计/合计/利润公式防篡改告警（不阻断，但明确报出谁把公式改成了死数！）
                for fc in bt.get("formula_check_coords", []):
                    r_i = fc["row_idx"] + (r_off if allow_dg else 0)
                    for c_i in fc["cols"]:
                        fv = ws_f.cell(r_i, c_i).value
                        coord = f"{get_column_letter(c_i)}{r_i}"
                        if fv is None or not (isinstance(fv, str) and fv.startswith("=")):
                            if is_number(fv) and abs(float(fv)) > 1e-9:
                                tampered_formulas.append(f"{sname}!{coord}({fc['label']})原汇总公式被改为死数 {fv}")
                                break
                        elif any(err in fv for err in ("#REF!", "#NAME?", "#VALUE!")):
                            tampered_formulas.append(f"{sname}!{coord}({fc['label']})公式出错：{fv}")
                            break

                # 2e. 校验通过 -> 按精确 (基准row_idx, col_idx) 提取指标格数值（支持锚点偏移映射）
                tbl_vals: Dict[Tuple[int, int], Any] = {}
                metric_cols = [c["col_idx"] for c in all_cols if c.get("role") == "metric"]
                for rm in bt.get("all_rows", bt.get("selected_rows", [])):
                    if rm.get("is_section_only"):
                        continue
                    r_base = rm["row_idx"]
                    r_act = r_base + (r_off if allow_dg else 0)
                    for c_i in metric_cols:
                        vv = ws_v.cell(r_act, c_i).value
                        if vv is None:
                            vf = ws_f.cell(r_act, c_i).value
                            if is_number(vf):
                                vv = vf
                            elif isinstance(vf, str) and vf.startswith("="):
                                uncached_formula_count += 1
                        tbl_vals[(r_base, c_i)] = vv
                fixed_values[sname][tid] = tbl_vals
    except Exception as e:
        error_type = "识别出错"
        reasons.append(f"校验解析异常：{e}")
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
            "file_path": fpath, "file_name": fname, "rel_path": rel_path,
            "error_type": error_type, "reasons": reasons,
        }

    ckey = _mg_cache_key(fpath, profile)
    _mg_put_cache(ckey, {
        "file_path": fpath,
        "file_name": fname,
        "rel_path": rel_path,
        "dimensions": dimensions,
        "fixed_values": fixed_values,
        "ledger_rows": ledger_rows,
        "dynamic_rows": dynamic_rows,
        "sheet_row_meta": sheet_row_meta,
        "uncached_formula_count": uncached_formula_count,
        "tampered_formulas": tampered_formulas,
    })

    # 给前端返回轻量级 payload（不包含大体积 fixed_values，仅带基础维度、告警和轻量行状态）
    return True, {
        "file_path": fpath,
        "file_name": fname,
        "rel_path": rel_path,
        "dimensions": dimensions,
        "uncached_formula_count": uncached_formula_count,
        "tampered_formulas": tampered_formulas[:10],
        "is_duplicate": False,
        "duplicate_group": "",
        "_sheet_row_meta": sheet_row_meta,
    }


def validate_manguo_folder(
    folder_path: str,
    profile: Dict[str, Any],
    progress_cb: Optional[Callable[[int, int, str], None]] = None,
) -> Dict[str, Any]:
    target_sheets = [s for s in profile.get("sheets", []) if s.get("enabled", True)]
    kv_sheet_cfg = profile.get("header_info_sheet")

    valid_files: List[Dict[str, Any]] = []
    error_files: List[Dict[str, Any]] = []
    file_metas_for_downgrade: List[Dict[str, Any]] = []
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
        progress_cb(0, max(1, total), f"扫描到 {total} 份满国底稿，正在进行格式防篡改核对...")

    results_ordered: List[Optional[Tuple[bool, Dict[str, Any]]]] = [None] * total
    if total <= 1:
        for idx, fpath in enumerate(excel_files):
            results_ordered[idx] = _validate_single_manguo_file(fpath, folder_path, profile, target_sheets, kv_sheet_cfg)
            if progress_cb:
                progress_cb(idx + 1, max(1, total), f"已核对 {idx + 1}/{total}：{os.path.basename(fpath)}")
    else:
        max_workers = min(6, max(2, os.cpu_count() or 4), total)
        done_cnt = 0
        lock = threading.Lock()
        with concurrent.futures.ThreadPoolExecutor(max_workers=max_workers) as pool:
            futs = {
                pool.submit(_validate_single_manguo_file, fp, folder_path, profile, target_sheets, kv_sheet_cfg): (i, fp)
                for i, fp in enumerate(excel_files)
            }
            for fut in concurrent.futures.as_completed(futs):
                i, fp = futs[fut]
                try:
                    results_ordered[i] = fut.result()
                except Exception as e:
                    results_ordered[i] = (False, {
                        "file_path": fp, "file_name": os.path.basename(fp),
                        "rel_path": os.path.relpath(fp, folder_path),
                        "error_type": "识别出错", "reasons": [f"并发解析异常：{e}"],
                    })
                with lock:
                    done_cnt += 1
                    cur = done_cnt
                if progress_cb:
                    progress_cb(cur, total, f"已核对 {cur}/{total}：{os.path.basename(fp)}")

    for item in results_ordered:
        if item is None:
            continue
        ok, payload = item
        if ok:
            smeta = payload.pop("_sheet_row_meta", {})
            file_metas_for_downgrade.append({
                "file_name": payload["file_name"],
                "sheet_row_meta": smeta,
            })
            for k, v in payload["dimensions"].items():
                dim_values_map.setdefault(k, set()).add(v if v else "（未填写）")
            valid_files.append(payload)
        else:
            error_files.append(payload)

    # 跨文件明细行一致性核查（自动识别纯罗列表 & 降级罗列表）
    downgraded_sheets, row_inconsistency_notices = _compute_downgraded_and_notices(
        target_sheets, file_metas_for_downgrade
    )

    # 重复项目预警（兼容 项目/门店简称（唯一） 与 项目/门店名称（唯一））
    primary_field = ""
    if kv_sheet_cfg:
        kv_names = [(f.get("standard_name") or f["label"]) for f in kv_sheet_cfg.get("selected_kv_fields", [])]
        primary_field = next(
            (n for n in kv_names if "项目/门店简称" in n or "项目/门店名称" in n),
            kv_names[0] if kv_names else "",
        )

    duplicate_warnings: List[Dict[str, Any]] = []
    if primary_field:
        by_name: Dict[str, List[Dict[str, Any]]] = {}
        for vf in valid_files:
            pname = clean_text(vf.get("dimensions", {}).get(primary_field, ""))
            if pname:
                by_name.setdefault(pname, []).append(vf)
        for pname, grp in by_name.items():
            if len(grp) >= 2:
                for vf in grp:
                    vf["is_duplicate"] = True
                    vf["duplicate_group"] = pname
                duplicate_warnings.append({
                    "project_name": pname,
                    "field": primary_field,
                    "count": len(grp),
                    "files": [{"file_name": x["file_name"], "rel_path": x["rel_path"], "file_path": x["file_path"]} for x in grp],
                })

    formula_warnings = [
        {"file_name": vf["file_name"], "rel_path": vf["rel_path"], "file_path": vf["file_path"], "count": vf["uncached_formula_count"]}
        for vf in valid_files if vf.get("uncached_formula_count", 0) > 0
    ]
    tamper_warnings = [
        {"file_name": vf["file_name"], "rel_path": vf["rel_path"], "file_path": vf["file_path"], "details": vf["tampered_formulas"]}
        for vf in valid_files if vf.get("tampered_formulas")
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
        "tamper_warnings": tamper_warnings,
        "downgraded_sheets": downgraded_sheets,
        "row_inconsistency_notices": row_inconsistency_notices,
        "primary_id_field": primary_field,
    }


def load_manguo_project(file_path: str, profile: Dict[str, Any]) -> Dict[str, Any]:
    ckey = _mg_cache_key(file_path, profile)
    cached = _mg_get_cache(ckey)
    if cached is not None:
        return cached
    target_sheets = [s for s in profile.get("sheets", []) if s.get("enabled", True)]
    kv_cfg = profile.get("header_info_sheet")
    ok, _ = _validate_single_manguo_file(file_path, os.path.dirname(file_path), profile, target_sheets, kv_cfg)
    cached2 = _mg_get_cache(ckey)
    if ok and cached2 is not None:
        return cached2
    # 若校验未通过也允许兜底直读
    wb_f = openpyxl.load_workbook(file_path, data_only=False)
    wb_v = openpyxl.load_workbook(file_path, data_only=True)
    try:
        dimensions = {}
        if kv_cfg:
            actual_kv = next((n for n in wb_f.sheetnames if n.strip() == kv_cfg["sheet_name"].strip()), None)
            if actual_kv:
                dimensions = extract_kv_from_sheet(wb_v[actual_kv], kv_cfg.get("selected_kv_fields", []))
        fixed_values: Dict[str, Dict[str, Dict[Tuple[int, int], Any]]] = {}
        ledger_rows: Dict[str, Dict[str, List[Dict[int, Any]]]] = {}
        dynamic_rows: Dict[str, Dict[str, List[Dict[int, Any]]]] = {}
        sheet_row_meta: Dict[str, Dict[str, Dict[str, Any]]] = {}
        for s_cfg in target_sheets:
            if s_cfg["sheet_type"] in ("kv_form", "reference"):
                continue
            sname = s_cfg["sheet_name"]
            actual_sn = next((n for n in wb_f.sheetnames if n.strip() == sname.strip()), None)
            if not actual_sn:
                continue
            ws_f, ws_v = wb_f[actual_sn], wb_v[actual_sn]
            fixed_values[sname] = {}
            ledger_rows[sname] = {}
            dynamic_rows[sname] = {}
            sheet_row_meta[sname] = {}
            base_tables = [t for t in s_cfg.get("tables", []) if t.get("enabled", True)]
            resolved_bounds = _resolve_sheet_table_bounds(ws_f, base_tables)
            for bt, bnd in zip(base_tables, resolved_bounds):
                tid = bt["table_id"]
                if bt.get("is_ledger", False):
                    recs = _extract_dynamic_rows(ws_f, ws_v, bt, bnd["data_start"], bnd["data_end"], is_semi_fixed=False)
                    ledger_rows[sname][tid] = recs
                    dynamic_rows[sname][tid] = recs
                    sheet_row_meta[sname][tid] = {"is_ledger": True, "record_count": len(recs), "row_mismatch": False}
                else:
                    if bt.get("allow_downgrade"):
                        dyn_recs = _extract_dynamic_rows(ws_f, ws_v, bt, bnd["data_start"], bnd["data_end"], is_semi_fixed=True)
                        row_span, row_sig = _extract_row_signature(ws_f, ws_v, bt, bnd["data_start"], bnd["data_end"])
                        dynamic_rows[sname][tid] = dyn_recs
                        sheet_row_meta[sname][tid] = {
                            "is_ledger": False, "allow_downgrade": True,
                            "row_mismatch": False, "row_span": row_span,
                            "row_sig": row_sig, "record_count": len(dyn_recs),
                        }
                    r_off = bnd["row_offset"] if bt.get("allow_downgrade") else 0
                    tbl_vals: Dict[Tuple[int, int], Any] = {}
                    m_cols = [c["col_idx"] for c in bt.get("all_columns", []) if c.get("role") == "metric"]
                    for rm in bt.get("all_rows", []):
                        if rm.get("is_section_only"):
                            continue
                        ri = rm["row_idx"]
                        r_act = ri + r_off
                        for ci in m_cols:
                            vv = ws_v.cell(r_act, ci).value
                            if vv is None:
                                vf = ws_f.cell(r_act, ci).value
                                if is_number(vf):
                                    vv = vf
                            tbl_vals[(ri, ci)] = vv
                    fixed_values[sname][tid] = tbl_vals
        data = {
            "file_path": file_path, "file_name": os.path.basename(file_path),
            "dimensions": dimensions, "fixed_values": fixed_values,
            "ledger_rows": ledger_rows, "dynamic_rows": dynamic_rows,
            "sheet_row_meta": sheet_row_meta,
            "uncached_formula_count": 0, "tampered_formulas": [],
        }
        _mg_put_cache(ckey, data)
        return data
    finally:
        wb_f.close()
        wb_v.close()


# ------------------------- 明细预览取数 -------------------------

def build_manguo_detail_preview(
    profile: Dict[str, Any],
    matched_files: List[Dict[str, Any]],
    sheet_name: Optional[str] = None,
    max_projects: int = 15,
) -> Dict[str, Any]:
    sample_files = matched_files[:max_projects]
    loaded = [load_manguo_project(vf["file_path"], profile) for vf in sample_files]

    target_sheets = [
        s for s in profile.get("sheets", [])
        if s.get("enabled", True) and s.get("sheet_type") not in ("kv_form", "reference")
        and (sheet_name is None or s["sheet_name"] == sheet_name)
    ]

    proj_values: Dict[str, Dict[str, str]] = {p["file_path"]: {} for p in loaded}
    for s_cfg in target_sheets:
        sname = s_cfg["sheet_name"]
        for bt in [t for t in s_cfg.get("tables", []) if t.get("enabled", True)]:
            tid = bt["table_id"]
            if bt.get("is_ledger", False):
                continue
            sel_cols = [c for c in bt.get("selected_columns", []) if c.get("role") == "metric" and "趋势" not in c.get("full_path", "")]
            sel_rows = [r for r in bt.get("selected_rows", []) if not r.get("is_section_only")]
            for rm in sel_rows:
                ri = rm["row_idx"]
                rk = rm.get("code") or rm["row_key"]
                r_name = rm.get("standard_name") or rm.get("full_path") or rk
                r_is_ratio = is_ratio_label(r_name)
                for cm in sel_cols:
                    ci = cm["col_idx"]
                    cp = cm["full_path"]
                    is_pct = (r_is_ratio or is_ratio_label(cp)) and ("现金系数" not in r_name)
                    cell_key = f"{sname}||{tid}||{rk}||{cp}"
                    for p in loaded:
                        raw = p["fixed_values"].get(sname, {}).get(tid, {}).get((ri, ci))
                        num = to_float(raw)
                        if num is not None:
                            proj_values[p["file_path"]][cell_key] = f"{num*100:.2f}%" if is_pct else f"{num:,.2f}"
                        elif raw not in ERROR_STRINGS and raw is not None and str(raw).strip() != "":
                            proj_values[p["file_path"]][cell_key] = str(raw).strip()

    return {"values": proj_values}


# ------------------------- 汇总与明细写入 -------------------------

def _write_downgrade_notice_banner(
    ws,
    total_cols: int,
    reason_text: str = DOWNGRADE_REASON_TEXT,
    detail_text: str = "",
    row_idx: int = 1,
) -> None:
    """在工作表首行（或指定行）写入醒目的降级/罗列原因说明横幅。"""
    n_cols = max(1, total_cols)
    txt = reason_text if reason_text.startswith("说明：") else f"说明：{reason_text}"
    if detail_text:
        txt = f"{txt}（{detail_text}）"
    ws.cell(row_idx, 1, txt)
    if n_cols > 1:
        ws.merge_cells(start_row=row_idx, start_column=1, end_row=row_idx, end_column=n_cols)
    fill = PatternFill("solid", fgColor="FEF3C7")
    font = Font(name="微软雅黑", size=10, bold=True, color="92400E")
    side = Side(style="thin", color="F59E0B")
    border = Border(left=side, right=side, top=side, bottom=side)
    align = Alignment(horizontal="left", vertical="center", wrap_text=True)
    for c in range(1, n_cols + 1):
        cell = ws.cell(row_idx, c)
        cell.fill = fill
        cell.font = font
        cell.border = border
        cell.alignment = align
    ws.row_dimensions[row_idx].height = 26


def _write_manguo_multi_level_header(
    ws,
    left_headers: List[str],
    right_cols: List[Dict[str, Any]],
    start_row: int = 1,
) -> int:
    """在指定起始行写入左侧维度列 + 右侧原表多级合并表头，返回表头末行行号（1-based）。"""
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
    end_row = start_row + max_depth - 1
    n_left = len(left_headers)

    for i, lh in enumerate(left_headers, 1):
        ws.cell(start_row, i, lh)
        if max_depth > 1:
            ws.merge_cells(start_row=start_row, start_column=i, end_row=end_row, end_column=i)
        for r in range(start_row, end_row + 1):
            cell = ws.cell(r, i)
            cell.fill = left_fill
            cell.font = h_font
            cell.border = border
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

    for d in range(max_depth):
        r = start_row + d
        ws.row_dimensions[r].height = 24 if max_depth > 1 else 30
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

    return end_row


def _write_listing_records(
    ws,
    start_row: int,
    projects: List[Dict[str, Any]],
    sname: str,
    tables: List[Dict[str, Any]],
    ref_cols: List[Dict[str, Any]],
    dim_fields: List[str],
    include_subtable_col: bool = False,
    skip_empty_rows: bool = False,
) -> int:
    """将多个项目在指定子表集合中的动态明细行依次纵向写入，返回下一可用行号。"""
    thin = Side(style="thin", color="CBD5E1")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    b_font = Font(name="微软雅黑", size=10)
    proj_alt_fill = PatternFill("solid", fgColor="F8FAFC")

    n_left = len(dim_fields) + (1 if include_subtable_col else 0)
    n_total = n_left + len(ref_cols)
    cur_r = start_row

    for p_idx, p in enumerate(projects):
        use_alt = (p_idx % 2 == 1)
        for bt in tables:
            tid = bt["table_id"]
            recs = p.get("dynamic_rows", {}).get(sname, {}).get(tid)
            if recs is None:
                recs = p.get("ledger_rows", {}).get(sname, {}).get(tid, [])
            for rec in recs:
                if skip_empty_rows:
                    has_nz = False
                    for cm in ref_cols:
                        if cm.get("role") != "metric":
                            continue
                        num_chk = to_float(rec.get(cm["col_idx"]))
                        if num_chk is not None and abs(num_chk) > 1e-9:
                            has_nz = True
                            break
                    if not has_nz:
                        continue

                c = 1
                for dname in dim_fields:
                    ws.cell(cur_r, c, p["dimensions"].get(dname, ""))
                    c += 1
                if include_subtable_col:
                    ws.cell(cur_r, c, bt["title"])
                    c += 1
                for cm in ref_cols:
                    val = rec.get(cm["col_idx"])
                    cell = ws.cell(cur_r, c)
                    num = to_float(val) if cm.get("role") == "metric" else None
                    if num is not None:
                        cell.value = num
                        is_pct = is_ratio_label(cm.get("full_path", ""))
                        cell.number_format = "0.00%" if is_pct else "#,##0.00"
                        cell.alignment = Alignment(horizontal="right", vertical="center")
                    else:
                        cell.value = "" if val in ERROR_STRINGS or val is None else val
                        cell.alignment = Alignment(horizontal="left", vertical="center")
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

    return cur_r


def _write_downgraded_listing_sheet(
    ws,
    s_cfg: Dict[str, Any],
    dim_fields: List[str],
    projects: List[Dict[str, Any]],
    downgrade_info: Optional[Dict[str, Any]] = None,
    skip_empty_rows: bool = False,
) -> None:
    """
    将纯罗列表（如合同台账、油料费明细、贷款明细表）或自动降级表（如明细行不一致的人员配备/车辆配置/1.3/1.2.1/1.2.2/1.6）
    输出为规范的「罗列表」，首行固定写明原因：
      说明：由于明细中行数不一致，无法生成加总表，只能生成罗列表
    """
    sname = s_cfg["sheet_name"]
    enabled_tables = [t for t in s_cfg.get("tables", []) if t.get("enabled", True)]
    if not enabled_tables:
        return

    reason_text = (downgrade_info or {}).get("reason") or DOWNGRADE_REASON_TEXT
    detail_text = (downgrade_info or {}).get("detail") or ""

    # 判断所有子表是否共用同一列结构（例如 1.2.2.1 燃油/新能源/燃气三段列结构一致 -> 合为一张大罗列表）
    same_schema = True
    if len(enabled_tables) > 1:
        sig0 = tuple(c["col_idx"] for c in enabled_tables[0].get("all_columns", []))
        for bt in enabled_tables[1:]:
            if tuple(c["col_idx"] for c in bt.get("all_columns", [])) != sig0:
                same_schema = False
                break

    if len(enabled_tables) == 1 or same_schema:
        multi_t = len(enabled_tables) > 1
        ref_cols = enabled_tables[0].get("all_columns", [])
        left_headers = list(dim_fields)
        if multi_t:
            left_headers.append("台账分类")
        n_left = len(left_headers)
        n_total = n_left + len(ref_cols)

        _write_downgrade_notice_banner(ws, n_total, reason_text=reason_text, detail_text=detail_text, row_idx=1)
        hdr_end_row = _write_manguo_multi_level_header(ws, left_headers, ref_cols, start_row=2)
        cur_r = _write_listing_records(
            ws, hdr_end_row + 1, projects, sname, enabled_tables, ref_cols, dim_fields,
            include_subtable_col=multi_t, skip_empty_rows=skip_empty_rows,
        )

        for ci in range(1, n_total + 1):
            ws.column_dimensions[get_column_letter(ci)].width = 18 if ci <= n_left else 16
        ws.freeze_panes = f"{get_column_letter(min(n_left + 1, n_total + 1))}{hdr_end_row + 1}"
        if n_total >= 1:
            ws.auto_filter.ref = f"A{hdr_end_row}:{get_column_letter(n_total)}{max(hdr_end_row, cur_r - 1)}"
    else:
        # 多子表且各子表列结构不同（如 1.3管理费用、1.2.1、1.2.2、1.6）：分段清晰罗列每张子表
        max_cols = max(len(dim_fields) + len(t.get("all_columns", [])) for t in enabled_tables)
        _write_downgrade_notice_banner(ws, max_cols, reason_text=reason_text, detail_text=detail_text, row_idx=1)

        sec_fill = PatternFill("solid", fgColor="E2E8F0")
        sec_font = Font(name="微软雅黑", size=10, bold=True, color="1E3A8A")
        thin = Side(style="thin", color="CBD5E1")
        sec_border = Border(left=thin, right=thin, top=thin, bottom=thin)

        cur_r = 2
        for bt in enabled_tables:
            ref_cols = bt.get("all_columns", [])
            n_total = len(dim_fields) + len(ref_cols)
            ws.cell(cur_r, 1, f"【子表】{bt['title']}")
            if n_total > 1:
                ws.merge_cells(start_row=cur_r, start_column=1, end_row=cur_r, end_column=n_total)
            for ci in range(1, n_total + 1):
                cell = ws.cell(cur_r, ci)
                cell.fill = sec_fill
                cell.font = sec_font
                cell.border = sec_border
                cell.alignment = Alignment(horizontal="left", vertical="center")
            ws.row_dimensions[cur_r].height = 22
            cur_r += 1

            hdr_end_row = _write_manguo_multi_level_header(ws, list(dim_fields), ref_cols, start_row=cur_r)
            cur_r = _write_listing_records(
                ws, hdr_end_row + 1, projects, sname, [bt], ref_cols, dim_fields,
                include_subtable_col=False, skip_empty_rows=skip_empty_rows,
            )
            cur_r += 1  # 子表之间空一行

        for ci in range(1, max_cols + 1):
            ws.column_dimensions[get_column_letter(ci)].width = 18 if ci <= len(dim_fields) else 16
        ws.freeze_panes = "A2"


def _write_consolidated_ledger_sheet(
    ws,
    s_cfg: Dict[str, Any],
    dim_fields: List[str],
    projects: List[Dict[str, Any]],
    downgrade_info: Optional[Dict[str, Any]] = None,
    skip_empty_rows: bool = False,
) -> None:
    """兼容旧调用入口：将动态台账表输出为带首行说明横幅的罗列表。"""
    _write_downgraded_listing_sheet(
        ws, s_cfg, dim_fields, projects,
        downgrade_info=downgrade_info, skip_empty_rows=skip_empty_rows,
    )


def _wrap_div_iferror(formula: str) -> str:
    """将裸除法公式（如 =E156/E6）包装为 =IFERROR(E156/E6,"") 防止零除 #DIV/0!。"""
    s = formula.strip()
    if not s.startswith("="):
        return s
    body = s[1:].strip()
    if body.upper().startswith("IFERROR(") or body.upper().startswith("IF("):
        return s
    if "/" in body:
        return f'=IFERROR({body},"")'
    return s


def _clear_rows_below(ws, keep_until_row: int) -> None:
    """安全解除 keep_until_row 下方的所有合并单元格并删除原模板示例行。"""
    for rng in list(ws.merged_cells.ranges):
        if rng.max_row > keep_until_row:
            try:
                ws.unmerge_cells(str(rng))
            except Exception:
                pass
    if ws.max_row > keep_until_row:
        ws.delete_rows(keep_until_row + 1, ws.max_row - keep_until_row)


def _append_downgrade_notes_to_audit(
    wb: openpyxl.Workbook,
    downgraded_sheets: Dict[str, Dict[str, Any]],
) -> None:
    """若工作簿包含「合并说明」留痕页且存在降级/罗列工作表，在底部追加完整留痕记录。"""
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

    ws.cell(cur_r, 1, "四、明细行不一致降级与只罗列工作表说明").font = Font(name="微软雅黑", size=11, bold=True, color="92400E")
    ws.row_dimensions[cur_r].height = 24
    cur_r += 1

    headers = ["工作表名称", "处理方式", "原因说明", "检测详情"]
    for ci, h in enumerate(headers, 1):
        c = ws.cell(cur_r, ci, h)
        c.fill = h_fill
        c.font = h_font
        c.border = border
        c.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[cur_r].height = 22
    cur_r += 1

    for sn, info in downgraded_sheets.items():
        vals = [
            sn,
            info.get("mode_label", "降级为罗列表"),
            info.get("reason", DOWNGRADE_REASON_TEXT),
            info.get("detail", ""),
        ]
        for ci, v in enumerate(vals, 1):
            c = ws.cell(cur_r, ci, v)
            c.font = b_font
            c.border = border
            c.fill = warn_fill
            c.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
        ws.row_dimensions[cur_r].height = 22
        cur_r += 1


def build_manguo_summary_workbook(
    baseline_xlsx: str,
    profile: Dict[str, Any],
    projects: List[Dict[str, Any]],
    scope_label: str,
    dim_fields: List[str],
    summary_sheet_opts: Optional[Dict[str, Dict[str, Any]]] = None,
    leaf_tracker: Optional[Dict[str, List[Dict[str, Any]]]] = None,
    downgraded_sheets: Optional[Dict[str, Dict[str, Any]]] = None,
    skip_empty_detail_rows: bool = False,
) -> Tuple[openpyxl.Workbook, set, set]:
    wb = openpyxl.load_workbook(baseline_xlsx, data_only=False)
    opts = summary_sheet_opts or {}
    dg_map = downgraded_sheets or {}

    all_profile_sheets = list(profile.get("sheets", []))
    kv_cfg = profile.get("header_info_sheet")
    if kv_cfg and not any(s["sheet_name"] == kv_cfg["sheet_name"] for s in all_profile_sheets):
        all_profile_sheets.insert(0, kv_cfg)

    keep_names = set()
    for s in all_profile_sheets:
        sn = s["sheet_name"]
        if sn in opts:
            if opts[sn].get("enabled", False):
                keep_names.add(sn.strip())
        elif s.get("enabled", True) and s.get("sheet_type") != "reference":
            keep_names.add(sn.strip())

    for existing in list(wb.sheetnames):
        if existing.strip() not in keep_names:
            del wb[existing]

    transposed_names: set = set()
    listing_written_sheets: set = set()

    for s_cfg in all_profile_sheets:
        sname = s_cfg["sheet_name"]
        if sname.strip() not in keep_names:
            continue
        actual_sname = sname if sname in wb.sheetnames else next((n for n in wb.sheetnames if n.strip() == sname.strip()), None)
        if not actual_sname:
            continue

        # 1. 基础信息表
        if s_cfg["sheet_type"] == "kv_form":
            ws = wb[actual_sname]
            for f in s_cfg.get("selected_kv_fields", []):
                key = f.get("standard_name") or f["label"]
                coord = f["value_coord"]
                vals = [p["dimensions"].get(key, "") for p in projects]
                non_empty = sorted(set(v for v in vals if v))
                if "项目/门店简称" in f["label"] or "项目/门店名称" in f["label"]:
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

        # 2. 纯动态台账表（如合同台账、油料费明细、贷款明细表）或自动降级表 -> 替换为带原因说明的罗列表
        if s_cfg["sheet_type"] == "ledger" or sname in dg_map:
            pos = wb.sheetnames.index(actual_sname)
            del wb[actual_sname]
            ws_led = wb.create_sheet(actual_sname, pos)
            _write_downgraded_listing_sheet(
                ws_led, s_cfg, dim_fields, projects,
                downgrade_info=dg_map.get(sname),
                skip_empty_rows=skip_empty_detail_rows,
            )
            transposed_names.add(actual_sname.strip())
            listing_written_sheets.add(actual_sname.strip())
            continue

        # 3. 固定模板表（按精确 row_idx / col_idx 匹配汇总！）
        ws = wb[actual_sname]
        base_tables = [t for t in s_cfg.get("tables", []) if t.get("enabled", True)]
        fixed_tbs = [t for t in base_tables if not t.get("is_ledger", False)]
        ledger_tbs = [t for t in base_tables if t.get("is_ledger", False)]

        for bt in fixed_tbs:
            tid = bt["table_id"]
            all_cols = bt.get("all_columns", bt.get("selected_columns", []))
            all_rows = bt.get("all_rows", bt.get("selected_rows", []))

            for r_meta in all_rows:
                if r_meta.get("is_section_only"):
                    continue
                r_idx = r_meta["row_idx"]
                r_name = r_meta.get("full_path", "")
                r_is_ratio = is_ratio_label(r_name)
                r_force_sum = any(k in r_name for k in MANGUO_FORCE_DIRECT_SUM_ROW_KEYWORDS)

                for c_meta in all_cols:
                    if c_meta.get("role") != "metric":
                        continue
                    c_idx = c_meta["col_idx"]
                    c_path = c_meta["full_path"]
                    c_is_ratio = is_ratio_label(c_path)
                    c_is_param = _is_param_col(c_path)

                    tmpl_cell = ws.cell(r_idx, c_idx)
                    tmpl_val = tmpl_cell.value
                    has_formula = isinstance(tmpl_val, str) and tmpl_val.startswith("=")
                    has_cross_sheet = has_formula and ("!" in tmpl_val)
                    has_broken_ref = has_formula and ("#REF!" in tmpl_val)
                    # 混合表跨子表聚合公式（如 1.2.1 简表 SUMIF 引用下方台账、1.6 折旧表 SUMPRODUCT 引用上方资产表）
                    has_external_subtable_ref = has_formula and any(
                        k in tmpl_val.upper() for k in ("SUMIF(", "SUMIFS(", "SUMPRODUCT(")
                    )

                    # 参数/税率/单价/人均工资列处理
                    if c_is_param:
                        if "人均工资" in c_path and c_idx >= 2:
                            cnt_let = get_column_letter(c_idx - 1)
                            tot_let = get_column_letter(c_idx + 1)
                            tmpl_cell.value = f'=IFERROR({tot_let}{r_idx}/{cnt_let}{r_idx},"")'
                        continue

                    # 比率行或比率列：保留同表公式并自动包 IFERROR 防零除
                    if r_is_ratio or c_is_ratio:
                        if has_formula and not has_broken_ref and not has_cross_sheet:
                            tmpl_cell.value = _wrap_div_iferror(tmpl_val)
                        elif has_formula and has_cross_sheet:
                            tmpl_cell.value = None
                        continue

                    should_direct_sum = (
                        r_force_sum
                        or has_cross_sheet
                        or has_broken_ref
                        or has_external_subtable_ref
                        or (not has_formula)
                    )
                    # 例外：强制加总行的横向年度合计 =SUM(F158:Q158) 仍保留公式
                    if r_force_sum and has_formula and (not has_cross_sheet) and ("SUM(" in tmpl_val.upper()) and (not has_external_subtable_ref):
                        should_direct_sum = False

                    if not should_direct_sum:
                        continue

                    total = 0.0
                    has_num = False
                    for p in projects:
                        raw = p["fixed_values"].get(sname, {}).get(tid, {}).get((r_idx, c_idx))
                        num = to_float(raw)
                        if num is not None:
                            total += num
                            has_num = True
                    if has_num:
                        tmpl_cell.value = round(total, 6)
                        if leaf_tracker is not None:
                            leaf_tracker.setdefault(sname, []).append({
                                "sheet_actual": actual_sname,
                                "row_idx": r_idx, "col_idx": c_idx,
                                "tid": tid, "table_title": bt["title"],
                                "r_key": r_meta["row_key"],
                                "r_code": r_meta.get("code", ""),
                                "r_name": r_meta.get("standard_name") or r_name,
                                "c_path": c_path,
                            })
                    elif tmpl_val != "/":
                        tmpl_cell.value = None

            # 规整数值对齐与非斜体
            for r_meta in all_rows:
                if r_meta.get("is_section_only"):
                    continue
                ri = r_meta["row_idx"]
                r_rat = is_ratio_label(r_meta.get("full_path", ""))
                for c_meta in all_cols:
                    if c_meta.get("role") != "metric":
                        continue
                    ci = c_meta["col_idx"]
                    cell = ws.cell(ri, ci)
                    val = cell.value
                    if val is None or val == "/":
                        continue
                    if is_number(val) or (isinstance(val, str) and val.startswith("=")):
                        fo = cell.font
                        if fo and fo.italic:
                            cell.font = Font(name=fo.name, size=fo.size, bold=fo.bold, italic=False, color=fo.color, underline=fo.underline)
                        ao = cell.alignment
                        cell.alignment = Alignment(horizontal="right", vertical="center", wrap_text=ao.wrap_text if ao else False)
                        if (not cell.number_format or cell.number_format == "General") and not r_rat and not is_ratio_label(c_meta.get("full_path", "")):
                            cell.number_format = "#,##0.00"

        # 混合表（如 1.2.1）：上方简表已按精确坐标加总，清除原模板下方示例台账行，并紧接追加「说明横幅 + 动态罗列表」
        if ledger_tbs and fixed_tbs:
            keep_until = max(t.get("data_end_row", 1) for t in fixed_tbs)
            _clear_rows_below(ws, keep_until)
            cur_r = keep_until + 2
            for lbt in ledger_tbs:
                lcols = lbt.get("all_columns", [])
                n_tot = len(dim_fields) + len(lcols)
                _write_downgrade_notice_banner(
                    ws, n_tot,
                    reason_text=f"下方「{lbt['title']}」{DOWNGRADE_REASON_TEXT}",
                    row_idx=cur_r,
                )
                cur_r += 1
                hdr_end_r = _write_manguo_multi_level_header(ws, list(dim_fields), lcols, start_row=cur_r)
                cur_r = _write_listing_records(
                    ws, hdr_end_r + 1, projects, sname, [lbt], lcols, dim_fields,
                    include_subtable_col=False, skip_empty_rows=skip_empty_detail_rows,
                )
                cur_r += 1

        # 汇总表开启表头筛选
        if fixed_tbs:
            ft = fixed_tbs[0]
            all_c = ft.get("all_columns", [])
            if all_c:
                c_min = min(c["col_idx"] for c in all_c)
                c_max = max(c["col_idx"] for c in all_c)
                h_end = ft.get("header_end_row", 1)
                d_end = ft.get("data_end_row", ws.max_row)
                if d_end >= h_end:
                    ws.auto_filter.ref = f"{get_column_letter(c_min)}{h_end}:{get_column_letter(c_max)}{d_end}"

    wb.calculation.calcMode = "auto"
    wb.calculation.fullCalcOnLoad = True
    return wb, transposed_names, listing_written_sheets


def _write_manguo_stacked_detail_sheet(
    ws,
    s_cfg: Dict[str, Any],
    dim_fields: List[str],
    projects: List[Dict[str, Any]],
    skip_empty_rows: bool = False,
    downgrade_info: Optional[Dict[str, Any]] = None,
) -> Optional[Dict[str, Any]]:
    sname = s_cfg["sheet_name"]
    if s_cfg["sheet_type"] == "ledger" or downgrade_info is not None:
        _write_downgraded_listing_sheet(
            ws, s_cfg, dim_fields, projects,
            downgrade_info=downgrade_info, skip_empty_rows=skip_empty_rows,
        )
        return None

    enabled_tables = [t for t in s_cfg.get("tables", []) if t.get("enabled", True) and not t.get("is_ledger", False)]
    if not enabled_tables:
        return None
    multi_t = len(enabled_tables) > 1

    union_cols: List[Dict[str, Any]] = []
    seen_cp = set()
    for bt in enabled_tables:
        for cm in bt.get("selected_columns", []):
            if cm.get("role") != "metric" or "趋势" in cm.get("full_path", ""):
                continue
            cp = cm["full_path"]
            if cp not in seen_cp:
                seen_cp.add(cp)
                union_cols.append(cm)
    if not union_cols:
        return None

    left_headers = list(dim_fields)
    subtable_col: Optional[int] = None
    if multi_t:
        left_headers.append("子表")
        subtable_col = len(left_headers)
    left_headers.append("行号")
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
            tbl_vals = p["fixed_values"].get(sname, {}).get(tid, {})
            col_by_path = {c["full_path"]: c["col_idx"] for c in bt.get("all_columns", [])}
            for rm in bt.get("selected_rows", []):
                if rm.get("is_section_only"):
                    continue
                ri = rm["row_idx"]
                r_code = rm.get("code") or f"R{ri}"
                r_name = rm.get("standard_name") or rm.get("full_path") or r_code
                r_is_ratio = is_ratio_label(r_name)

                if skip_empty_rows:
                    has_nz = False
                    for cm in union_cols:
                        ci_src = col_by_path.get(cm["full_path"])
                        if ci_src is None:
                            continue
                        raw_chk = tbl_vals.get((ri, ci_src))
                        num_chk = to_float(raw_chk)
                        if num_chk is not None:
                            if abs(num_chk) > 1e-9:
                                has_nz = True; break
                        elif raw_chk not in ERROR_STRINGS and raw_chk is not None and str(raw_chk).strip() not in ("", "/"):
                            has_nz = True; break
                    if not has_nz:
                        continue

                c = 1
                for dname in dim_fields:
                    ws.cell(cur_r, c, p["dimensions"].get(dname, "")); c += 1
                if multi_t:
                    ws.cell(cur_r, c, bt["title"]); c += 1
                ws.cell(cur_r, c, r_code); c += 1
                ws.cell(cur_r, c, r_name); c += 1

                for cm in union_cols:
                    ci_src = col_by_path.get(cm["full_path"])
                    raw = tbl_vals.get((ri, ci_src)) if ci_src is not None else None
                    num = to_float(raw)
                    cell = ws.cell(cur_r, c)
                    if num is not None:
                        cell.value = num
                        is_pct = (r_is_ratio or is_ratio_label(cm["full_path"])) and ("现金系数" not in r_name)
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
        hdr_txt = str(ws.cell(1, ci).value or "")
        ws.column_dimensions[get_column_letter(ci)].width = 34 if hdr_txt == "科目" else (10 if hdr_txt == "行号" else 18)
    for ci in range(n_left + 1, n_total + 1):
        ws.column_dimensions[get_column_letter(ci)].width = 16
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


def append_manguo_detail_sheets(
    wb: openpyxl.Workbook,
    profile: Dict[str, Any],
    projects: List[Dict[str, Any]],
    detail_header_fields: List[str],
    primary_id_field: str,
    detail_sheet_opts: Dict[str, Dict[str, Any]],
    interleave_after_summary: bool = True,
    skip_empty_detail_rows: bool = False,
    detail_layout_out: Optional[Dict[str, Dict[str, Any]]] = None,
    downgraded_sheets: Optional[Dict[str, Dict[str, Any]]] = None,
    skip_already_listed: Optional[set] = None,
) -> int:
    kv_sheet = profile.get("header_info_sheet")
    all_dim_fields = [
        (f.get("standard_name") or f["label"])
        for f in (kv_sheet.get("selected_kv_fields", []) if kv_sheet else [])
    ]
    chosen_dims = [d for d in detail_header_fields if d] if detail_header_fields else all_dim_fields[:3]
    dg_map = downgraded_sheets or {}
    already_listed = skip_already_listed or set()
    added = 0

    def _insert_pos_after(ref_name: Optional[str]) -> Optional[int]:
        if not interleave_after_summary or not ref_name:
            return None
        tgt = ref_name.strip()
        for i, n in enumerate(wb.sheetnames):
            if n.strip() == tgt:
                return i + 1
        return None

    pl_opt = detail_sheet_opts.get("__PROJECT_LIST__", {"enabled": False, "transposed": False})
    if pl_opt.get("enabled", False):
        pos = _insert_pos_after(kv_sheet["sheet_name"] if kv_sheet else None)
        title = _unique_sheet_title(wb, "详细-项目清单")
        ws_info = wb.create_sheet(title, pos) if pos is not None else wb.create_sheet(title)
        if pl_opt.get("transposed", False):
            _write_transposed_project_list(ws_info, all_dim_fields or chosen_dims, primary_id_field, projects)
        else:
            _write_project_list_normal(ws_info, all_dim_fields or chosen_dims, projects)
        added += 1

    for s_cfg in profile.get("sheets", []):
        if s_cfg["sheet_type"] in ("kv_form", "reference") or not s_cfg.get("enabled", True):
            continue
        sname = s_cfg["sheet_name"]
        # 同文件导出时，若该表已由汇总阶段生成为罗列表（如合同台账、降级后的人员配备），不再重复生成「详细-xxx」
        if sname.strip() in already_listed:
            continue
        s_opt = detail_sheet_opts.get(sname, {"enabled": (not bool(detail_sheet_opts)), "transposed": False})
        if not s_opt.get("enabled", False):
            continue
        short_s = re.sub(r"【.*?】", "", sname).strip()
        pos = _insert_pos_after(sname)
        title = _unique_sheet_title(wb, f"详细-{short_s}")
        ws_list = wb.create_sheet(title, pos) if pos is not None else wb.create_sheet(title)
        layout = _write_manguo_stacked_detail_sheet(
            ws_list, s_cfg, chosen_dims, projects,
            skip_empty_rows=skip_empty_detail_rows,
            downgrade_info=dg_map.get(sname),
        )
        if detail_layout_out is not None and layout is not None:
            detail_layout_out[sname] = layout
        added += 1

    return added


def execute_manguo_consolidation(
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

    groups: List[Tuple[str, List[Dict[str, Any]]]] = []
    if split_by_dim:
        bucket: Dict[str, List[Dict[str, Any]]] = {}
        for vf in filtered:
            gval = vf.get("dimensions", {}).get(split_by_dim, "") or "未填写"
            bucket.setdefault(gval, []).append(vf)
        for gval in sorted(bucket.keys()):
            groups.append((f"{split_by_dim}-{gval}", bucket[gval]))
    else:
        label = custom_scope_name.strip() or profile.get("profile_name", "满国汇总")
        groups.append((label, filtered))

    ts = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
    run_dir = os.path.join(output_dir, f"满国汇总结果_{ts}")
    os.makedirs(run_dir, exist_ok=True)

    total_steps = len(filtered) + len(groups) * 2
    step_done = 0
    if progress_cb:
        progress_cb(0, max(1, total_steps), f"准备加载 {len(filtered)} 份满国底稿...")

    loaded_cache: Dict[str, Dict[str, Any]] = {}
    if len(filtered) <= 1:
        for vf in filtered:
            loaded_cache[vf["file_path"]] = load_manguo_project(vf["file_path"], profile)
            step_done += 1
            if progress_cb:
                progress_cb(step_done, total_steps, f"已加载底稿 {step_done}/{len(filtered)}：{vf['file_name']}")
    else:
        max_workers = min(6, max(2, os.cpu_count() or 4), len(filtered))
        lock = threading.Lock()
        with concurrent.futures.ThreadPoolExecutor(max_workers=max_workers) as pool:
            fut_map = {pool.submit(load_manguo_project, vf["file_path"], profile): vf for vf in filtered}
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
    mode_desc = "满国行列匹配 + 自动降级罗列 + SUMIFS联动" if use_sumifs else "满国行列精准匹配 + 不一致行自动降级罗列"

    for scope_label, group_items in groups:
        projects = [loaded_cache[it["file_path"]] for it in group_items]
        sname_safe = safe_filename(scope_label)

        # 按当前分组实际参与的底稿重算（并与前端传入合并），确保筛选子集或直调 API 均精准识别降级表
        auto_dg, _ = _compute_downgraded_and_notices(
            target_sheets,
            [{"file_name": p["file_name"], "sheet_row_meta": p.get("sheet_row_meta", {})} for p in projects],
        )
        eff_downgraded = dict(downgraded_sheets or {})
        eff_downgraded.update(auto_dg)

        if has_any_summary and has_any_detail and combine_in_one_workbook:
            leaf_tracker: Dict[str, List[Dict[str, Any]]] = {}
            detail_layout: Dict[str, Dict[str, Any]] = {}
            wb_all, tr_names, listed_names = build_manguo_summary_workbook(
                baseline_xlsx, profile, projects, scope_label, chosen_dims, s_opts,
                leaf_tracker=leaf_tracker if use_sumifs else None,
                downgraded_sheets=eff_downgraded,
                skip_empty_detail_rows=skip_empty_detail_rows,
            )
            append_manguo_detail_sheets(
                wb_all, profile, projects, chosen_dims, primary_id_field, d_opts,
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
                _append_downgrade_notes_to_audit(wb_all, eff_downgraded)
            step_done += 1
            out_name = f"【汇总+详细】{sname_safe}_{len(projects)}项.xlsx"
            out_path = os.path.join(run_dir, out_name)
            wb_all.save(out_path)
            preserve_sparklines(baseline_xlsx, out_path, skip_sheet_names=tr_names)
            step_done += 1
            generated_files.append({
                "type": "满国汇总 + 详细（公式联动）" if (use_sumifs and linked_cells > 0) else "满国汇总 + 详细（同文件）",
                "scope": scope_label, "project_count": len(projects),
                "path": out_path, "file_name": out_name,
                "sheet_count": len(wb_all.sheetnames), "linked_formulas": linked_cells,
                "downgraded_count": len(eff_downgraded),
            })
        else:
            if has_any_summary:
                wb_sum, tr_names, _ = build_manguo_summary_workbook(
                    baseline_xlsx, profile, projects, scope_label, chosen_dims, s_opts,
                    downgraded_sheets=eff_downgraded,
                    skip_empty_detail_rows=skip_empty_detail_rows,
                )
                if include_audit_sheet:
                    append_audit_sheet(wb_sum, scope_label, projects, group_items, filters, chosen_dims, mode_desc, skip_empty_detail_rows)
                    _append_downgrade_notes_to_audit(wb_sum, eff_downgraded)
                out_name = f"【汇总】{sname_safe}_{len(projects)}项.xlsx"
                out_path = os.path.join(run_dir, out_name)
                wb_sum.save(out_path)
                preserve_sparklines(baseline_xlsx, out_path, skip_sheet_names=tr_names)
                generated_files.append({
                    "type": "满国汇总工作簿", "scope": scope_label, "project_count": len(projects),
                    "path": out_path, "file_name": out_name, "sheet_count": len(wb_sum.sheetnames),
                    "downgraded_count": len(eff_downgraded),
                })
            step_done += 1
            if has_any_detail:
                wb_det = openpyxl.Workbook()
                default_ws = wb_det.active
                added = append_manguo_detail_sheets(
                    wb_det, profile, projects, chosen_dims, primary_id_field, d_opts,
                    skip_empty_detail_rows=skip_empty_detail_rows,
                    downgraded_sheets=eff_downgraded,
                )
                if added > 0 and len(wb_det.sheetnames) > 1:
                    wb_det.remove(default_ws)
                if include_audit_sheet:
                    append_audit_sheet(wb_det, scope_label, projects, group_items, filters, chosen_dims, "满国纯明细列示", skip_empty_detail_rows)
                    _append_downgrade_notes_to_audit(wb_det, eff_downgraded)
                wb_det.calculation.calcMode = "auto"
                wb_det.calculation.fullCalcOnLoad = True
                out_name = f"【详细】{sname_safe}_{len(projects)}项.xlsx"
                out_path = os.path.join(run_dir, out_name)
                wb_det.save(out_path)
                generated_files.append({
                    "type": "满国详细工作簿", "scope": scope_label, "project_count": len(projects),
                    "path": out_path, "file_name": out_name, "sheet_count": len(wb_det.sheetnames),
                })
            step_done += 1

    if progress_cb:
        progress_cb(total_steps, total_steps, "导出完成")

    return {
        "output_dir": run_dir,
        "group_count": len(groups),
        "total_projects": len(filtered),
        "generated_files": generated_files,
        "downgraded_sheets": eff_downgraded if groups else (downgraded_sheets or {}),
    }
