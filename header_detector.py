# -*- coding: utf-8 -*-
"""
孵化业务板块年度预算表 - 自动表头识别引擎 (Phase 1)
支持：
1. 键值对表单识别（如 0-项目基础信息表）
2. 单表多级合并表头矩阵识别（如 1-关键指标汇总、2-损益明细表、3-资金计划明细表、5-人力成本预算）
3. 单 Sheet 多子表自动切分与独立表头识别（如 4-应收回款与减值明细）
4. 自动过滤数字索引辅助行（如 R5: 1..30）与公式提示行（如 R11: A, B, C=B-A）
5. 纵向行标题/科目层级识别与重名消歧（结合科目序号与左侧合并组织层级）
6. 模板结构指纹计算与多文件自动按单位/模板聚类
7. 支持人工指定表头起止行号后重新解析
"""

from __future__ import annotations

import hashlib
import json
import os
import re
import warnings
from dataclasses import dataclass, field, asdict
from typing import Any, Dict, List, Optional, Tuple

import openpyxl
from openpyxl.utils import get_column_letter

warnings.filterwarnings("ignore", category=UserWarning, module="openpyxl")


# ------------------------- 正则与关键词配置 -------------------------

HEADER_KEYWORDS = (
    "科目", "指标", "项目", "序号", "名称", "组织", "层级", "预算", "实际",
    "预估", "预测", "合计", "同比", "占收比", "月度", "季度", "Q1", "Q2",
    "账龄", "回款", "欠费", "说明", "金额", "增幅", "增长", "趋势",
    "2025", "2026", "2027", "2028", "考核", "军令状", "全量", "常态",
    "计提", "比例", "余额", "单位", "编号", "负责人",
)

CODE_COL_KEYWORDS = ("序号", "索引", "编码", "编号")
LABEL_COL_KEYWORDS = ("科目", "重点指标", "指标名称", "组织层级", "应收账龄区间", "项目/门店名称")
NOTE_COL_KEYWORDS = ("说明", "同比分析", "趋势", "check", "是否考核", "备注", "核对", "校验")
AUX_CHECK_LEAVES = {"check", "核对", "校验", "检查"}
INVALID_CODE_TOKENS = {"/", "\\", "-", "—", "——", "--", "无", "n/a", "N/A", "..."}

SECTION_TITLE_RE = re.compile(
    r"^\s*([一二三四五六七八九十]+、|（[一二三四五六七八九十\d]+）|\([一二三四五六七八九十\d]+\)|\d+[\.、])"
)
MAJOR_SECTION_RE = re.compile(r"^\s*[一二三四五六七八九十]+、")
SUBJECT_CODE_RE = re.compile(r"^\s*\d+-\d{3,4}(?:-\d{1,3})*\s*$")
FORMULA_HINT_RE = re.compile(r"^\s*[A-Z]\s*(?:=\s*[A-Z0-9+\-*/() ]+)?\s*$")
PLACEHOLDER_RE = re.compile(r"(自定义拓展|可增行|自行扩充)")
ERROR_VALUES = {"#DIV/0!", "#REF!", "#VALUE!", "#NAME?", "#N/A", "#NUM!"}


# ------------------------- 数据结构 -------------------------

@dataclass
class KVField:
    section: str
    label: str
    label_coord: str
    value_coord: str
    sample_value: Any = None
    is_custom_blank: bool = False


@dataclass
class ColumnHeader:
    col_idx: int
    col_letter: str
    levels: List[str]
    full_path: str
    role: str  # 'code' | 'row_label' | 'metric' | 'note'
    standard_name: str = ""  # 供用户手动映射到统一标准列名
    selected: bool = True


@dataclass
class RowHeader:
    row_idx: int
    code: str
    group_labels: List[str]
    label: str
    full_path: str
    row_key: str  # 唯一键（优先 code，否则 hierarchy path）
    col_vals: Dict[str, str] = field(default_factory=dict)  # 左侧各非指标列原始文本，供「手选合并依据」精准匹配
    is_placeholder: bool = False
    is_section_only: bool = False
    selected: bool = True


@dataclass
class TableBlock:
    table_id: str
    title: str
    header_start_row: int
    header_end_row: int
    data_start_row: int
    data_end_row: int
    col_start: int
    col_end: int
    hint_rows: List[int] = field(default_factory=list)
    columns: List[ColumnHeader] = field(default_factory=list)
    rows: List[RowHeader] = field(default_factory=list)
    is_running_seq: bool = False  # 序号列仅为普通流水号（1,2,3...），非结构化财务科目编码（如 2-0001）
    confidence: float = 0.9
    notes: List[str] = field(default_factory=list)


@dataclass
class SheetSchema:
    sheet_name: str
    sheet_state: str
    max_row: int
    max_col: int
    sheet_type: str  # 'toc' | 'kv_form' | 'flat_table' | 'matrix' | 'multi_table' | 'empty'
    kv_fields: List[KVField] = field(default_factory=list)
    tables: List[TableBlock] = field(default_factory=list)
    preview_rows: List[Dict[str, Any]] = field(default_factory=list)
    col_fingerprint: str = ""
    full_fingerprint: str = ""
    notes: List[str] = field(default_factory=list)


@dataclass
class WorkbookSchema:
    file_path: str
    file_name: str
    col_fingerprint: str
    full_fingerprint: str
    sheets: List[SheetSchema] = field(default_factory=list)


# ------------------------- 工具函数 -------------------------

def clean_text(val: Any) -> str:
    if val is None:
        return ""
    s = str(val)
    s = re.sub(r"[\r\n]+", " ", s)
    s = re.sub(r"\s+", " ", s).strip()
    return s


def _clean_code_val(val: Any) -> str:
    """清洗科目编号/序号：把 '/'、'—'、'-'、'无' 等占位符归空，避免误判为重复科目编号。"""
    s = clean_text(val)
    if not s or s in INVALID_CODE_TOKENS:
        return ""
    if re.fullmatch(r"[./\\\-—…·]+", s):
        return ""
    return s


def is_number(val: Any) -> bool:
    return isinstance(val, (int, float)) and not isinstance(val, bool)


def cell_has_border(cell) -> bool:
    b = cell.border
    if not b:
        return False
    return any([
        b.top and b.top.style,
        b.bottom and b.bottom.style,
        b.left and b.left.style,
        b.right and b.right.style,
    ])


def cell_fill_rgb(cell) -> Optional[str]:
    f = cell.fill
    if not f or f.fill_type in (None, "none"):
        return None
    color = f.start_color
    if not color:
        return None
    if color.type == "rgb" and isinstance(color.rgb, str):
        return color.rgb.upper()
    if color.type == "theme":
        return f"THEME_{color.theme}_{round(color.tint or 0, 2)}"
    if color.type == "indexed":
        return f"IDX_{color.indexed}"
    return "FILLED"


def cell_has_visible_fill(cell) -> bool:
    rgb = cell_fill_rgb(cell)
    if rgb is None:
        return False
    if rgb in ("00000000", "FFFFFFFF"):
        return False
    return True


class SheetGrid:
    """封装单个 Worksheet 的单元格读取与合并单元格解析。"""

    def __init__(self, ws_formula, ws_value):
        self.ws_f = ws_formula
        self.ws_v = ws_value
        self.max_row = ws_formula.max_row or 0
        self.max_col = ws_formula.max_column or 0
        self.merge_map: Dict[Tuple[int, int], Tuple[int, int, int, int]] = {}
        self.h_merges_by_row: Dict[int, List[Tuple[int, int, int, int]]] = {}
        self.v_merges_by_row: Dict[int, List[Tuple[int, int, int, int]]] = {}

        for rng in ws_formula.merged_cells.ranges:
            box = (rng.min_row, rng.max_row, rng.min_col, rng.max_col)
            for r in range(rng.min_row, rng.max_row + 1):
                if rng.max_col > rng.min_col:
                    self.h_merges_by_row.setdefault(r, []).append(box)
                if rng.max_row > rng.min_row:
                    self.v_merges_by_row.setdefault(r, []).append(box)
                for c in range(rng.min_col, rng.max_col + 1):
                    self.merge_map[(r, c)] = box

        # 额外支持 Excel 的「跨列居中 (centerContinuous)」虚拟横向合并
        for r in range(1, self.max_row + 1):
            c = 1
            while c <= self.max_col:
                cell = ws_formula.cell(r, c)
                align_h = cell.alignment.horizontal if cell.alignment else None
                if align_h == "centerContinuous" and self.raw_val(r, c) is not None and (r, c) not in self.merge_map:
                    end_c = c
                    while end_c + 1 <= self.max_col:
                        nxt = ws_formula.cell(r, end_c + 1)
                        nxt_h = nxt.alignment.horizontal if nxt.alignment else None
                        if nxt_h == "centerContinuous" and self.raw_val(r, end_c + 1) is None and (r, end_c + 1) not in self.merge_map:
                            end_c += 1
                        else:
                            break
                    if end_c > c:
                        box = (r, r, c, end_c)
                        self.h_merges_by_row.setdefault(r, []).append(box)
                        for cc in range(c, end_c + 1):
                            self.merge_map[(r, cc)] = box
                    c = end_c + 1
                else:
                    c += 1

    def raw_val(self, r: int, c: int) -> Any:
        vf = self.ws_f.cell(r, c).value
        vv = self.ws_v.cell(r, c).value
        if vv is not None:
            return vv
        if isinstance(vf, str) and vf.startswith("="):
            # 如 CELL("filename",...) 等无缓存公式，避免直接当作普通文本表头
            if 'CELL("filename"' in vf.upper():
                return self.ws_f.title
            return vf
        return vf

    def merged_val(self, r: int, c: int) -> Any:
        box = self.merge_map.get((r, c))
        if box:
            return self.raw_val(box[0], box[2])
        return self.raw_val(r, c)

    def raw_formula(self, r: int, c: int) -> Any:
        return self.ws_f.cell(r, c).value

    def cell(self, r: int, c: int):
        return self.ws_f.cell(r, c)


# ------------------------- 行特征分析 -------------------------

def analyze_row_features(grid: SheetGrid, r: int) -> Dict[str, Any]:
    nonempty_cols = []
    str_vals = []
    num_vals = []
    formula_cnt = 0
    error_cnt = 0
    bold_cnt = 0
    fill_cnt = 0
    border_cnt = 0
    kw_hits = 0
    code_like_left = False

    for c in range(1, grid.max_col + 1):
        cell = grid.cell(r, c)
        v = grid.raw_val(r, c)
        vf = grid.raw_formula(r, c)
        if cell.font and cell.font.bold:
            bold_cnt += 1
        if cell_has_visible_fill(cell):
            fill_cnt += 1
        if cell_has_border(cell):
            border_cnt += 1
        if isinstance(vf, str) and vf.startswith("="):
            formula_cnt += 1
        if v is not None and str(v).strip() != "":
            nonempty_cols.append(c)
            if is_number(v):
                num_vals.append((c, v))
            else:
                s = clean_text(v)
                if s in ERROR_VALUES:
                    error_cnt += 1
                else:
                    str_vals.append((c, s))
                    if any(k in s for k in HEADER_KEYWORDS):
                        kw_hits += 1
                    if c <= 3 and SUBJECT_CODE_RE.match(s):
                        code_like_left = True

    # 合并单元格统计（只统计跨度 < 80% 表宽的合理列头横向合并，排除整行大标题/说明）
    h_merges = grid.h_merges_by_row.get(r, [])
    v_merges = grid.v_merges_by_row.get(r, [])
    useful_h_merges = [
        b for b in h_merges
        if b[0] == r and (b[3] - b[2] + 1) < max(grid.max_col - 1, 6)
    ]
    full_width_merge = any(
        (b[3] - b[2] + 1) >= max(grid.max_col - 2, 8) for b in h_merges
    )

    # 检测数字索引辅助行（如 1,2,3..30 或 VLOOKUP 列序号 5,6,12,14..29）
    is_seq_index_row = False
    if len(num_vals) >= 5 and len(str_vals) == 0 and formula_cnt == 0 and border_cnt == 0 and fill_cnt == 0:
        nums = [int(v) for _, v in num_vals if float(v).is_integer()]
        if len(nums) == len(num_vals) and all(1 <= x <= 100 for x in nums):
            # 递增或基本递增的列索引
            inc = sum(1 for i in range(len(nums) - 1) if nums[i + 1] >= nums[i])
            if inc >= len(nums) * 0.7:
                is_seq_index_row = True

    # 检测公式提示行（如 A, B, C=B-A, D=(B-A)/A）
    is_formula_hint_row = False
    if len(str_vals) >= 2 and len(num_vals) == 0 and formula_cnt == 0:
        if all(FORMULA_HINT_RE.match(s) for _, s in str_vals):
            is_formula_hint_row = True

    # 检测月份子表头行（连续 1..12 或 1月..12月）
    is_month_subrow = False
    int_seq = [int(v) for _, v in num_vals if float(v).is_integer() and 1 <= int(v) <= 12]
    if len(int_seq) >= 12:
        for i in range(len(int_seq) - 11):
            if int_seq[i:i + 12] == list(range(1, 13)):
                is_month_subrow = True
                break
    if not is_month_subrow:
        month_strs = [s for _, s in str_vals if re.match(r"^(?:1[0-2]|[1-9])月$", s)]
        if len(month_strs) >= 10:
            is_month_subrow = True

    # 检测章节标题行（例如 "一、核心指标"、"三、2027年应收欠费回款计划"、"四、2027年减值计算"、"（1）减值金额汇总"）
    is_section_title_row = False
    if len(str_vals) == 1 and len(num_vals) == 0 and formula_cnt == 0:
        txt = str_vals[0][1]
        if MAJOR_SECTION_RE.match(txt) and len(txt) <= 40:
            is_section_title_row = True
        elif len(nonempty_cols) == 1 and not full_width_merge:
            if SECTION_TITLE_RE.match(txt) or (len(txt) <= 30 and border_cnt == 0 and bold_cnt >= 1):
                is_section_title_row = True

    # 检测整行长说明行（如表5第8行 "请单位补充以下预算说明..."）
    is_banner_note_row = False
    if full_width_merge and len(str_vals) == 1 and len(str_vals[0][1]) > 25:
        is_banner_note_row = True
    if len(nonempty_cols) <= 2 and border_cnt == 0 and len(str_vals) >= 1:
        joined = " ".join(s for _, s in str_vals)
        if any(k in joined for k in ("Back to", "预算年度", "单位：", "统计单位", "编制单位", "编制人", "编  制  人")):
            is_banner_note_row = True

    # 检测典型数据行（含科目编码，或含多公式/错误值/数值且不是月份子表头）
    is_data_like_row = False
    if code_like_left:
        is_data_like_row = True
    elif (formula_cnt >= 2 or error_cnt >= 1) and not is_month_subrow:
        is_data_like_row = True
    elif len(num_vals) >= 2 and not is_month_subrow and not is_seq_index_row and len(useful_h_merges) == 0:
        # 检查是否大多是非年份的普通数值（如 0）
        non_year_nums = [v for _, v in num_vals if not (2020 <= v <= 2035)]
        if len(non_year_nums) >= 2 and kw_hits == 0:
            is_data_like_row = True

    return {
        "row": r,
        "nonempty_cols": nonempty_cols,
        "n_nonempty": len(nonempty_cols),
        "str_vals": str_vals,
        "num_vals": num_vals,
        "n_str": len(str_vals),
        "n_num": len(num_vals),
        "formula_cnt": formula_cnt,
        "error_cnt": error_cnt,
        "bold_cnt": bold_cnt,
        "fill_cnt": fill_cnt,
        "border_cnt": border_cnt,
        "kw_hits": kw_hits,
        "useful_h_merges": useful_h_merges,
        "v_merges": v_merges,
        "code_like_left": code_like_left,
        "is_seq_index_row": is_seq_index_row,
        "is_formula_hint_row": is_formula_hint_row,
        "is_month_subrow": is_month_subrow,
        "is_section_title_row": is_section_title_row,
        "is_banner_note_row": is_banner_note_row,
        "is_data_like_row": is_data_like_row,
    }


def is_header_candidate(feat: Dict[str, Any]) -> bool:
    if (
        feat["is_seq_index_row"]
        or feat["is_formula_hint_row"]
        or feat["is_section_title_row"]
        or feat["is_banner_note_row"]
        or feat["is_data_like_row"]
    ):
        return False

    if feat["n_nonempty"] == 0:
        return False

    # 月份子表头行且具备边框/底色/加粗
    if feat["is_month_subrow"] and (feat["border_cnt"] >= 3 or feat["fill_cnt"] >= 3 or feat["bold_cnt"] >= 3):
        return True

    # 常规表头行：至少 3 列文本，或存在横向列组联合并，且具备样式或表头关键词
    has_style = (feat["border_cnt"] >= 3) or (feat["fill_cnt"] >= 3) or (feat["bold_cnt"] >= 3)
    if feat["n_str"] >= 3 and (has_style or feat["kw_hits"] >= 2):
        # 避免把纯文本说明行当成表头（表头单元格通常较短）
        avg_len = sum(len(s) for _, s in feat["str_vals"]) / feat["n_str"]
        if avg_len <= 35:
            return True

    if len(feat["useful_h_merges"]) >= 1 and feat["n_str"] >= 2 and has_style:
        return True

    return False


# ------------------------- KV 表单识别 -------------------------

def detect_kv_form(grid: SheetGrid, feats: List[Dict[str, Any]]) -> Optional[List[KVField]]:
    """
    识别类似 `0-项目基础信息表` 的键值表单：
    特征：不含月度序列或科目编码矩阵，存在多行“带底色/边框标签格 + 右侧输入值格”成对布局。
    """
    # 若存在明显的月份子表头行或科目编码列，则属于明细矩阵表，不是 KV 表单
    if any(f["is_month_subrow"] or f["code_like_left"] for f in feats):
        return None
    # 若存在 7 列以上的宽横向表头行（如转置格式基础信息表），也不是 KV 表单
    for f in feats:
        if is_header_candidate(f) and f["n_str"] >= 7:
            return None

    kv_fields: List[KVField] = []
    current_section = ""
    pair_rows = 0

    for r in range(1, grid.max_row + 1):
        # 检查是否是分组标题行（如 "一、单位及项目基本信息"）
        row_texts = [(c, clean_text(grid.raw_val(r, c))) for c in range(1, grid.max_col + 1)]
        row_texts = [(c, t) for c, t in row_texts if t]

        if len(row_texts) == 1 and cell_has_border(grid.cell(r, row_texts[0][0])):
            txt = row_texts[0][1]
            if SECTION_TITLE_RE.match(txt) or cell_has_visible_fill(grid.cell(r, row_texts[0][0])):
                # 排除本身就是单个字段的情况：右侧紧邻单元格是否为空且无同色填充？
                c0 = row_texts[0][0]
                fill0 = cell_fill_rgb(grid.cell(r, c0))
                fill1 = cell_fill_rgb(grid.cell(r, c0 + 1)) if c0 + 1 <= grid.max_col else None
                if SECTION_TITLE_RE.match(txt) or (fill0 == fill1 and fill0 is not None):
                    current_section = txt
                    continue

        # 查找 (标签格, 值格) 对：标签格带浅色填充+边框，右侧格带边框且底色不同（通常白色）
        row_found = False
        c = 1
        while c < grid.max_col:
            cell_l = grid.cell(r, c)
            cell_v = grid.cell(r, c + 1)
            if cell_has_border(cell_l) and cell_has_border(cell_v):
                fl = cell_fill_rgb(cell_l)
                fv = cell_fill_rgb(cell_v)
                if cell_has_visible_fill(cell_l) and fl != fv:
                    label_txt = clean_text(grid.raw_val(r, c))
                    val = grid.raw_val(r, c + 1)
                    if label_txt:
                        kv_fields.append(KVField(
                            section=current_section,
                            label=label_txt,
                            label_coord=f"{get_column_letter(c)}{r}",
                            value_coord=f"{get_column_letter(c + 1)}{r}",
                            sample_value=val,
                            is_custom_blank=False,
                        ))
                        row_found = True
                    elif current_section and "自定义" in current_section:
                        kv_fields.append(KVField(
                            section=current_section,
                            label=f"（自定义预留字段 {get_column_letter(c)}{r}）",
                            label_coord=f"{get_column_letter(c)}{r}",
                            value_coord=f"{get_column_letter(c + 1)}{r}",
                            sample_value=val,
                            is_custom_blank=True,
                        ))
                    c += 2
                    continue
            c += 1
        if row_found:
            pair_rows += 1

    if pair_rows >= 4 and len(kv_fields) >= 6:
        return kv_fields
    return None


# ------------------------- 表格列头与行头解析 -------------------------

def classify_column_role(
    grid: SheetGrid,
    col_idx: int,
    full_path: str,
    data_start: int,
    data_end: int,
    is_left_zone: bool,
) -> str:
    leaf = full_path.split(" > ")[-1] if full_path else ""
    leaf_low = leaf.lower().strip()

    # 最右侧核对/辅助列（如 check / 核对 / 校验）始终归为 note，绝不误判为主键 code 列
    if leaf_low in AUX_CHECK_LEAVES or (not is_left_zone and any(k in leaf_low for k in ("check", "核对", "校验"))):
        return "note"

    # 检查数据区是否匹配科目编码或公式列
    sample_vals = []
    formula_hits = 0
    for r in range(data_start, min(data_end + 1, data_start + 25)):
        vf = grid.raw_formula(r, col_idx)
        if isinstance(vf, str) and vf.startswith("="):
            formula_hits += 1
        v = grid.raw_val(r, col_idx)
        if v is not None and str(v).strip() != "":
            sample_vals.append(v)

    code_hits = sum(1 for v in sample_vals if isinstance(v, str) and SUBJECT_CODE_RE.match(v))
    if code_hits >= 3 or (is_left_zone and any(k in leaf for k in CODE_COL_KEYWORDS) and "项目编号" not in leaf):
        return "code"

    if any(k in leaf_low for k in ("check",)) or any(k in leaf for k in NOTE_COL_KEYWORDS):
        return "note"

    if is_left_zone and any(k in leaf for k in LABEL_COL_KEYWORDS):
        return "row_label"

    # 若数据区包含公式（如 =SUM(...) / =C21），必为指标数值列而非行标签列
    if formula_hits >= 1:
        return "metric"

    # 若数据区全是较长非错误非公式文本，且位于左侧区域，则判定为行标签列
    if is_left_zone and sample_vals:
        non_err_str = [
            v for v in sample_vals
            if isinstance(v, str)
            and not v.startswith("=")
            and clean_text(v) not in ERROR_VALUES
            and clean_text(v) != "/"
        ]
        if len(non_err_str) >= len(sample_vals) * 0.7:
            return "row_label"

    return "metric"


def infer_parent_level(label: str) -> int:
    """根据中文财务科目常见编号风格粗略推断层级（值越小层级越高）。"""
    s = label.strip()
    if re.match(r"^[一二三四五六七八九十]+、", s):
        return 1
    if re.match(r"^（[一二三四五六七八九十]+）|^\([一二三四五六七八九十]+\)", s):
        return 2
    if re.match(r"^\d+、", s):
        return 3
    if re.match(r"^\d+\.\d+[、\.]?", s):
        return 4
    if re.match(r"^\d+\.", s):
        return 3
    if re.match(r"^（\d+）|^\(\d+\)", s):
        return 5
    if re.match(r"^[①②③④⑤⑥⑦⑧⑨⑩]", s):
        return 6
    return 5


def parse_table_block(
    grid: SheetGrid,
    table_id: str,
    title: str,
    header_start: int,
    header_end: int,
    data_start: int,
    data_end: int,
    hint_rows: Optional[List[int]] = None,
    notes: Optional[List[str]] = None,
) -> TableBlock:
    """给定表头起止行和数据起止行，解析多级合并列标题与纵向行科目。"""
    hint_rows = hint_rows or []
    notes = list(notes or [])

    # 1. 确定有效列范围 [col_start, col_end]
    active_cols = set()
    for r in range(header_start, header_end + 1):
        for c in range(1, grid.max_col + 1):
            v = grid.merged_val(r, c)
            if v is not None and clean_text(v) != "":
                active_cols.add(c)
    if not active_cols:
        col_start, col_end = 1, grid.max_col
    else:
        col_start, col_end = min(active_cols), max(active_cols)

    # 2. 解析每一列的多级表头路径
    columns: List[ColumnHeader] = []
    seen_metric = False
    for c in range(col_start, col_end + 1):
        levels: List[str] = []
        for r in range(header_start, header_end + 1):
            txt = clean_text(grid.merged_val(r, c))
            if txt and (not levels or levels[-1] != txt):
                levels.append(txt)
        if not levels:
            # 跳过表头全空且数据区也全空的空白间隔列
            has_data = any(
                grid.raw_val(rr, c) is not None
                for rr in range(data_start, min(data_end + 1, data_start + 30))
            )
            if not has_data:
                continue
            levels = [f"未命名列_{get_column_letter(c)}"]

        # 若最末级是纯数字 1..12 且上级含“月”，美化显示（保留原值同时清晰可读）
        full_path = " > ".join(levels)
        role = classify_column_role(
            grid, c, full_path, data_start, data_end, is_left_zone=(not seen_metric and c <= col_start + 4)
        )
        if role == "metric":
            seen_metric = True

        columns.append(ColumnHeader(
            col_idx=c,
            col_letter=get_column_letter(c),
            levels=levels,
            full_path=full_path,
            role=role,
            standard_name=full_path,
            selected=(role == "metric"),
        ))

    # 3. 解析行标题（纵向科目/指标）
    code_col_objs = [col for col in columns if col.role == "code"]
    # 当存在多个科目编码列（如中鸿同时含「孵化科目序号」与「科目序号」）时，择优选择唯一性最高的主键列，其余降级为 note
    primary_code_col_obj: Optional[ColumnHeader] = None
    if len(code_col_objs) == 1:
        primary_code_col_obj = code_col_objs[0]
    elif len(code_col_objs) > 1:
        def _score_code_col(col_obj: ColumnHeader) -> Tuple[int, int, int, int, int]:
            vals = []
            for rr in range(data_start, data_end + 1):
                cv = _clean_code_val(grid.raw_val(rr, col_obj.col_idx))
                if cv:
                    vals.append(cv)
            uniq = set(vals)
            dup_cnt = len(vals) - len(uniq)
            struct_uniq = sum(1 for v in uniq if SUBJECT_CODE_RE.match(v))
            hdr_txt = col_obj.full_path
            is_aux_pen = 1 if (any(k in hdr_txt for k in ("孵化", "映射", "对应", "原", "旧")) and "科目序号" in hdr_txt) else 0
            return (dup_cnt, -struct_uniq, is_aux_pen, -len(uniq), col_obj.col_idx)

        code_col_objs.sort(key=_score_code_col)
        primary_code_col_obj = code_col_objs[0]
        for other_col in code_col_objs[1:]:
            other_col.role = "note"
            other_col.selected = False

    code_col = primary_code_col_obj.col_idx if primary_code_col_obj else None
    label_cols = [col.col_idx for col in columns if col.role == "row_label"]
    metric_cols = [col.col_idx for col in columns if col.role == "metric"]
    first_metric_idx = min(metric_cols) if metric_cols else (col_end + 1)
    key_cand_cols = [
        col for col in columns
        if col.role != "metric" and col.col_idx < first_metric_idx
    ][:6]

    # 兜底：若没有识别到 row_label（如全为横向明细表的 0-项目基础信息表（转置格式）），无需强拆行科目
    rows: List[RowHeader] = []
    if label_cols and data_start <= data_end:
        primary_label_col = label_cols[-1]
        group_label_cols = label_cols[:-1]

        # 用于记录层级上下文（处理重名如 "（1）工资"）
        code_to_label: Dict[str, str] = {}
        level_stack: List[Tuple[int, str]] = []
        used_keys: Dict[str, int] = {}

        for r in range(data_start, data_end + 1):
            code = _clean_code_val(grid.raw_val(r, code_col)) if code_col else ""
            # 左侧分组列需要解析纵向合并单元格（如表5的组织层级）
            g_labels = [clean_text(grid.merged_val(r, gc)) for gc in group_label_cols]
            g_labels = [g for g in g_labels if g]
            label = clean_text(grid.raw_val(r, primary_label_col))
            # 若最右侧标签列为空但左侧分组列有“合计：/小计”等标题（如表6 R10），补位为主标签
            if not label and g_labels:
                label = g_labels[-1]
                g_labels = g_labels[:-1]

            if not code and not label:
                continue

            # 合计/小计/总计行的序号列常为 =COUNTA(...)（如表6 R10 合计行序号=29），不能当作科目编号！
            if code and re.fullmatch(r"\d+", code):
                lbl_chk = (label or "").rstrip("：:").strip()
                if lbl_chk in ("合计", "小计", "总计", "汇总") or lbl_chk.endswith(("合计", "小计", "总计")):
                    code = ""

            if code and label:
                code_to_label[code] = label

            # 判断是否是仅作分组展示、没有任何数值/公式的行
            has_metric_val = any(
                grid.raw_val(r, mc) is not None or (isinstance(grid.raw_formula(r, mc), str) and grid.raw_formula(r, mc).startswith("="))
                for mc in metric_cols
            )
            is_section_only = (not has_metric_val) and (not code) and bool(SECTION_TITLE_RE.match(label))
            if (not code) and (not has_metric_val) and bool(MAJOR_SECTION_RE.match(label)):
                is_section_only = True
            is_placeholder = bool(PLACEHOLDER_RE.search(label)) or (label.upper() in ("XX", "XXX"))

            # 构建层级路径
            path_parts = list(g_labels)
            if code and "-" in code:
                # 类似 2-0015-01 -> 查找父编码 2-0015
                parent_code = code.rsplit("-", 1)[0]
                if parent_code in code_to_label and code_to_label[parent_code] != label:
                    path_parts.append(code_to_label[parent_code])
                path_parts.append(label)
            else:
                # 若无科目编码，用编号缩进栈消歧（同时在 group_labels 切换时重置栈）
                lvl = infer_parent_level(label)
                # 若左侧组织层级切换，清空栈
                if g_labels and level_stack and level_stack[0][0] == 0 and level_stack[0][1] != g_labels[0]:
                    level_stack = []
                if g_labels and (not level_stack or level_stack[0][0] != 0):
                    level_stack = [(0, g_labels[0])]
                while level_stack and level_stack[-1][0] >= lvl:
                    level_stack.pop()
                parent_names = [name for lv, name in level_stack if lv > 0]
                if parent_names and lvl >= 4:
                    path_parts.append(parent_names[-1])
                path_parts.append(label)
                level_stack.append((lvl, label))

            full_path = " > ".join(path_parts)
            base_key = code if code else full_path
            if base_key in used_keys:
                used_keys[base_key] += 1
                row_key = f"{base_key}#{used_keys[base_key]}"
            else:
                used_keys[base_key] = 1
                row_key = base_key

            row_col_vals: Dict[str, str] = {}
            for kc in key_cand_cols:
                kv = clean_text(grid.merged_val(r, kc.col_idx))
                if kv:
                    row_col_vals[kc.full_path] = kv

            rows.append(RowHeader(
                row_idx=r,
                code=code,
                group_labels=g_labels,
                label=label,
                full_path=full_path,
                row_key=row_key,
                col_vals=row_col_vals,
                is_placeholder=is_placeholder,
                is_section_only=is_section_only,
                selected=(not is_placeholder and not is_section_only),
            ))

    # 判断该表的序号列是否仅为普通流水号（1, 2, 3...，而非 2-0001 类结构化财务编码）
    is_running_seq = False
    nonempty_codes = [rm.code for rm in rows if rm.code]
    if nonempty_codes:
        struct_cnt = sum(1 for cd in nonempty_codes if SUBJECT_CODE_RE.match(cd))
        int_cnt = sum(1 for cd in nonempty_codes if re.fullmatch(r"\d+", cd))
        if struct_cnt == 0 and int_cnt >= len(nonempty_codes) * 0.7:
            is_running_seq = True

    confidence = 0.95
    if header_end - header_start > 3:
        confidence = 0.75
        notes.append("表头跨行较多，建议人工核对起止行号")
    if not columns:
        confidence = 0.4
        notes.append("未识别到有效列头")

    return TableBlock(
        table_id=table_id,
        title=title,
        header_start_row=header_start,
        header_end_row=header_end,
        data_start_row=data_start,
        data_end_row=data_end,
        col_start=col_start,
        col_end=col_end,
        hint_rows=hint_rows,
        columns=columns,
        rows=rows,
        is_running_seq=is_running_seq,
        confidence=confidence,
        notes=notes,
    )


# ------------------------- 单 Sheet 自动识别主流程 -------------------------

def build_sheet_preview(grid: SheetGrid, max_rows: int = 25, max_cols: int = 20) -> List[Dict[str, Any]]:
    """生成前 N 行网格预览，方便前端高亮展示与人工微调表头行号。"""
    preview = []
    r_lim = min(grid.max_row, max_rows)
    c_lim = min(grid.max_col, max_cols)
    for r in range(1, r_lim + 1):
        cells = []
        has_any = False
        for c in range(1, c_lim + 1):
            v = grid.raw_val(r, c)
            s = clean_text(v)
            if len(s) > 24:
                s = s[:21] + "..."
            if s:
                has_any = True
            cells.append({
                "col": get_column_letter(c),
                "val": s,
                "bold": bool(grid.cell(r, c).font and grid.cell(r, c).font.bold),
                "fill": cell_has_visible_fill(grid.cell(r, c)),
            })
        preview.append({"row": r, "has_any": has_any, "cells": cells})
    return preview


def detect_sheet(ws_formula, ws_value) -> SheetSchema:
    name = ws_formula.title
    grid = SheetGrid(ws_formula, ws_value)

    if grid.max_row == 0 or grid.max_col == 0:
        return SheetSchema(
            sheet_name=name,
            sheet_state=ws_formula.sheet_state,
            max_row=grid.max_row,
            max_col=grid.max_col,
            sheet_type="empty",
        )

    # 1. 目录/封面/说明页判定
    if any(k in name for k in ("目录", "封面", "填报说明", "修正说明", "说明页", "版本说明", "更新说明")):
        return SheetSchema(
            sheet_name=name,
            sheet_state=ws_formula.sheet_state,
            max_row=grid.max_row,
            max_col=grid.max_col,
            sheet_type="toc",
            preview_rows=build_sheet_preview(grid, 18, 10),
            notes=["识别为目录/说明页，默认不作为明细数据汇总"],
        )

    feats = [analyze_row_features(grid, r) for r in range(1, grid.max_row + 1)]
    feat_map = {f["row"]: f for f in feats}

    # 2. KV 表单检测（如 0-项目基础信息表）
    kv_fields = detect_kv_form(grid, feats)
    if kv_fields is not None:
        fp_src = json.dumps([f.label for f in kv_fields if not f.is_custom_blank], ensure_ascii=False)
        fp = hashlib.sha256(fp_src.encode("utf-8")).hexdigest()[:12]
        return SheetSchema(
            sheet_name=name,
            sheet_state=ws_formula.sheet_state,
            max_row=grid.max_row,
            max_col=grid.max_col,
            sheet_type="kv_form",
            kv_fields=kv_fields,
            preview_rows=build_sheet_preview(grid, 26, 8),
            col_fingerprint=fp,
            full_fingerprint=fp,
            notes=[f"识别为键值对基础信息表单，共 {len(kv_fields)} 个字段（含自定义预留格）"],
        )

    # 3. 候选表头行识别 + 合并成 Header Bands
    cand_rows = [f["row"] for f in feats if is_header_candidate(f)]

    # 若纵向合并跨越了相邻行（如 B6:B7），确保两行都在候选集合中
    expanded_cands = set(cand_rows)
    for r in list(cand_rows):
        for box in feat_map[r]["v_merges"]:
            # 只扩展高度 <= 4 的表头纵向合并（排除表5中 B12:B43 这种32行的数据分组纵向合并！）
            if (box[1] - box[0] + 1) <= 4:
                for rr in range(box[0], box[1] + 1):
                    if not feat_map[rr]["is_data_like_row"] and not feat_map[rr]["is_formula_hint_row"]:
                        expanded_cands.add(rr)
    cand_rows = sorted(expanded_cands)

    # 合并连续的候选表头行为一个个 Header Band
    bands: List[Tuple[int, int]] = []
    for r in cand_rows:
        if not bands or r > bands[-1][1] + 1:
            bands.append((r, r))
        else:
            bands[-1] = (bands[-1][0], r)

    # 过滤孤立误判的伪表头带（如果它紧挨着没有数据行且只有很弱特征）
    valid_bands: List[Tuple[int, int]] = []
    for b_start, b_end in bands:
        # 检查该表头带是否真的在横向有足够覆盖，或属于独立子表
        max_nonempty = max(feat_map[r]["n_nonempty"] for r in range(b_start, b_end + 1))
        if max_nonempty >= 3:
            valid_bands.append((b_start, b_end))

    # 4. 为每个 Header Band 确定表名、辅助行与数据范围
    tables: List[TableBlock] = []
    for idx, (h_start, h_end) in enumerate(valid_bands):
        hint_rows: List[int] = []
        notes: List[str] = []

        # 检查上方是否有数字索引辅助行（如 R5）
        if h_start > 1 and feat_map[h_start - 1]["is_seq_index_row"]:
            hint_rows.append(h_start - 1)
            notes.append(f"已自动跳过第 {h_start - 1} 行数字列索引辅助行")

        # 检查下方是否有公式提示行（如表5 R11: A, B, C=B-A）
        data_start = h_end + 1
        while data_start <= grid.max_row and feat_map[data_start]["is_formula_hint_row"]:
            hint_rows.append(data_start)
            notes.append(f"已自动跳过第 {data_start} 行公式标识行")
            data_start += 1

        # 确定数据结束行：下一个表头带（及其上方章节标题/辅助行）之前
        if idx + 1 < len(valid_bands):
            next_h_start = valid_bands[idx + 1][0]
            data_end = next_h_start - 1
            # 向上回退，剥离属于下一个子表的空行、辅助行、章节标题行
            while data_end >= data_start:
                f_end = feat_map[data_end]
                if (
                    f_end["n_nonempty"] == 0
                    or f_end["is_section_title_row"]
                    or f_end["is_seq_index_row"]
                    or f_end["is_banner_note_row"]
                ):
                    data_end -= 1
                else:
                    break
        else:
            data_end = grid.max_row
            while data_end >= data_start and feat_map[data_end]["n_nonempty"] == 0:
                data_end -= 1
            # 剔除尾部单独的"自行扩充"占位章节标题
            while data_end >= data_start and feat_map[data_end]["is_section_title_row"]:
                data_end -= 1

        # 查找子表标题（向上回溯 1~3 行，忽略空行和数字辅助行）
        table_title = name
        search_r = h_start - 1
        steps = 0
        found_titles = []
        while search_r >= 1 and steps < 4:
            fr = feat_map[search_r]
            if fr["is_seq_index_row"]:
                search_r -= 1
                continue
            if fr["is_section_title_row"]:
                found_titles.insert(0, fr["str_vals"][0][1])
                search_r -= 1
                steps += 1
                continue
            if fr["n_nonempty"] == 0:
                search_r -= 1
                steps += 1
                continue
            break
        if found_titles:
            table_title = " / ".join(found_titles)

        tb = parse_table_block(
            grid=grid,
            table_id=f"{name}__T{idx + 1}",
            title=table_title,
            header_start=h_start,
            header_end=h_end,
            data_start=data_start,
            data_end=data_end,
            hint_rows=hint_rows,
            notes=notes,
        )
        tables.append(tb)

    # 5. 判断 Sheet 类型
    if len(tables) == 0:
        sheet_type = "empty"
    elif len(tables) > 1:
        sheet_type = "multi_table"
    else:
        # 若表头下无行数据或无 row_label 列（如转置格式横向表），标为 flat_table
        if len(tables[0].rows) == 0:
            sheet_type = "flat_table"
        else:
            sheet_type = "matrix"

    # 6. 计算单 Sheet 指纹（列结构指纹 + 完整结构指纹）
    col_sig = [
        {
            "title": t.title,
            "cols": [c.full_path for c in t.columns],
        }
        for t in tables
    ]
    full_sig = [
        {
            "title": t.title,
            "cols": [c.full_path for c in t.columns],
            "rows": [r.row_key for r in t.rows if not r.is_placeholder],
        }
        for t in tables
    ]
    col_fp = hashlib.sha256(json.dumps(col_sig, ensure_ascii=False).encode("utf-8")).hexdigest()[:12]
    full_fp = hashlib.sha256(json.dumps(full_sig, ensure_ascii=False).encode("utf-8")).hexdigest()[:12]

    preview_limit = 50 if sheet_type == "multi_table" else 20
    return SheetSchema(
        sheet_name=name,
        sheet_state=ws_formula.sheet_state,
        max_row=grid.max_row,
        max_col=grid.max_col,
        sheet_type=sheet_type,
        tables=tables,
        preview_rows=build_sheet_preview(grid, preview_limit, 22),
        col_fingerprint=col_fp,
        full_fingerprint=full_fp,
    )


# ------------------------- 工作簿入口与人工重解析接口 -------------------------

def analyze_workbook(xlsx_path: str) -> WorkbookSchema:
    wb_f = openpyxl.load_workbook(xlsx_path, data_only=False)
    wb_v = openpyxl.load_workbook(xlsx_path, data_only=True)

    sheets: List[SheetSchema] = []
    for name in wb_f.sheetnames:
        sheets.append(detect_sheet(wb_f[name], wb_v[name]))

    # 聚合可见数据 Sheet 的指纹
    col_fp_src = [
        (s.sheet_name.strip(), s.sheet_type, s.col_fingerprint)
        for s in sheets if s.sheet_type not in ("toc", "empty") and s.sheet_state == "visible"
    ]
    full_fp_src = [
        (s.sheet_name.strip(), s.sheet_type, s.full_fingerprint)
        for s in sheets if s.sheet_type not in ("toc", "empty") and s.sheet_state == "visible"
    ]
    wb_col_fp = hashlib.sha256(json.dumps(col_fp_src, ensure_ascii=False).encode("utf-8")).hexdigest()[:16]
    wb_full_fp = hashlib.sha256(json.dumps(full_fp_src, ensure_ascii=False).encode("utf-8")).hexdigest()[:16]

    return WorkbookSchema(
        file_path=os.path.abspath(xlsx_path),
        file_name=os.path.basename(xlsx_path),
        col_fingerprint=wb_col_fp,
        full_fingerprint=wb_full_fp,
        sheets=sheets,
    )


def redetect_table_manual(
    xlsx_path: str,
    sheet_name: str,
    table_id: str,
    title: str,
    header_start: int,
    header_end: int,
    data_start: int,
    data_end: int,
) -> TableBlock:
    """用户手动修改表头/数据起止行号后，实时重新解析该子表的列头与行头。"""
    wb_f = openpyxl.load_workbook(xlsx_path, data_only=False)
    wb_v = openpyxl.load_workbook(xlsx_path, data_only=True)
    grid = SheetGrid(wb_f[sheet_name], wb_v[sheet_name])
    return parse_table_block(
        grid=grid,
        table_id=table_id,
        title=title,
        header_start=header_start,
        header_end=header_end,
        data_start=data_start,
        data_end=data_end,
        notes=[f"已按人工指定的行范围（表头 R{header_start}~R{header_end}，数据 R{data_start}~R{data_end}）重新识别"],
    )


def scan_folder_and_cluster(folder_path: str) -> Dict[str, Any]:
    """
    批量扫描文件夹下所有 .xlsx 文件，按【列结构指纹】自动聚类。
    同一单位内部表头一致的文件会自动归为同一组，只需手动选择一次表头！
    """
    clusters: Dict[str, Dict[str, Any]] = {}
    errors: List[Dict[str, str]] = []

    for root, _, files in os.walk(folder_path):
        for fn in sorted(files):
            if not fn.lower().endswith(".xlsx") or fn.startswith("~$"):
                continue
            full_path = os.path.join(root, fn)
            try:
                schema = analyze_workbook(full_path)
                fp = schema.col_fingerprint
                if fp not in clusters:
                    clusters[fp] = {
                        "col_fingerprint": fp,
                        "sample_file": full_path,
                        "sample_name": fn,
                        "files": [],
                        "full_fingerprints": set(),
                        "sheet_summary": [
                            {
                                "sheet_name": s.sheet_name,
                                "sheet_type": s.sheet_type,
                                "tables": len(s.tables),
                                "kv_fields": len(s.kv_fields),
                                "col_fingerprint": s.col_fingerprint,
                            }
                            for s in schema.sheets if s.sheet_state == "visible" and s.sheet_type != "toc"
                        ],
                    }
                clusters[fp]["files"].append({
                    "file_path": full_path,
                    "file_name": fn,
                    "full_fingerprint": schema.full_fingerprint,
                })
                clusters[fp]["full_fingerprints"].add(schema.full_fingerprint)
            except Exception as e:
                errors.append({"file_path": full_path, "error": str(e)})

    result_clusters = []
    for idx, (fp, info) in enumerate(clusters.items(), 1):
        info["cluster_name"] = f"模板组 #{idx}"
        info["file_count"] = len(info["files"])
        info["has_custom_row_variants"] = len(info["full_fingerprints"]) > 1
        del info["full_fingerprints"]
        result_clusters.append(info)

    return {
        "folder": os.path.abspath(folder_path),
        "total_files": sum(c["file_count"] for c in result_clusters),
        "cluster_count": len(result_clusters),
        "clusters": result_clusters,
        "errors": errors,
    }


def schema_to_dict(schema: WorkbookSchema) -> Dict[str, Any]:
    return asdict(schema)


# ------------------------- CLI 快速测试入口 -------------------------

def print_summary(schema: WorkbookSchema) -> None:
    print(f"文件: {schema.file_name}")
    print(f"列结构指纹 (col_fingerprint):  {schema.col_fingerprint}")
    print(f"完整结构指纹 (full_fingerprint): {schema.full_fingerprint}")
    print("=" * 80)
    for s in schema.sheets:
        vis = "" if s.sheet_state == "visible" else " [隐藏]"
        print(f"\n[Sheet] {s.sheet_name}{vis} | 类型: {s.sheet_type} | 维度: {s.max_row}行 x {s.max_col}列 | 列指纹: {s.col_fingerprint}")
        for note in s.notes:
            print(f"   说明: {note}")
        if s.sheet_type == "kv_form":
            non_blank = [f for f in s.kv_fields if not f.is_custom_blank]
            print(f"   识别字段 ({len(non_blank)} 个有效 + {len(s.kv_fields) - len(non_blank)} 个自定义预留):")
            for f in non_blank[:10]:
                print(f"     - [{f.section}] {f.label} ({f.label_coord} -> {f.value_coord})")
            if len(non_blank) > 10:
                print(f"     ... 其余 {len(non_blank) - 10} 个字段省略")
        for t in s.tables:
            print(f"   [子表] {t.title} | 表头: R{t.header_start_row}~R{t.header_end_row} | 数据: R{t.data_start_row}~R{t.data_end_row} | 辅助跳过行: {t.hint_rows}")
            for note in t.notes:
                print(f"     提示: {note}")
            print(f"     列标题 ({len(t.columns)} 列):")
            for col in t.columns:
                print(f"       {col.col_letter:>2} [{col.role:^9}] {col.full_path}")
            real_rows = [r for r in t.rows if not r.is_placeholder and not r.is_section_only]
            ph_rows = [r for r in t.rows if r.is_placeholder]
            print(f"     行科目/指标: 共 {len(t.rows)} 行（有效 {len(real_rows)}，自定义占位 {len(ph_rows)}）")
            for r in real_rows[:5]:
                print(f"       R{r.row_idx:03d} key={r.row_key!r} -> {r.full_path}")
            if len(real_rows) > 5:
                print(f"       ... 其余 {len(real_rows) - 5} 行省略")


if __name__ == "__main__":
    import io
    import sys

    sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding="utf-8")
    if len(sys.argv) < 2:
        print("用法: py header_detector.py <Excel文件路径或文件夹路径>")
        sys.exit(1)

    target = sys.argv[1]
    if os.path.isdir(target):
        res = scan_folder_and_cluster(target)
        print(json.dumps(res, ensure_ascii=False, indent=2))
    else:
        sc = analyze_workbook(target)
        print_summary(sc)
