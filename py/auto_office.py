#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Domain-agnostic automatic generation for simple .xlsx templates.

Scope: clean (no chart/drawing/media/VBA/external link/pivot) single-sheet workbooks
within configurable structural limits (default <=60 rows, <=20 columns, <=8 merged
ranges, <=40 formulas), found recursively under --source-root (any folders/domains).

Each inferred template gets an LLM-generated domain profile (domain, field semantics,
scenario, business rules, declarative constraints, review focus) before data generation.

Usage:
    python auto_office.py --plan-only       # infer layouts only, no LLM calls
    python auto_office.py --limit 5         # build the first 5 inferred templates
    python auto_office.py --jobs 4          # parallel LLM generation
    python auto_office.py --refresh-llm     # re-analyze domains and regenerate records

Output root: ROOT/自动生成/<relative-parent-dir>/<slug>/
    template.xlsx, domain_profile.json, records.json, mapping.json, data.xlsx, output/, report.json
Summary: ROOT/自动生成/index.json
"""
from __future__ import annotations

import argparse
import concurrent.futures
import hashlib
import json
import os
import re
import shutil
import sys
import threading
import time
import zipfile
from datetime import date, datetime, time as dt_time
from pathlib import Path

import openpyxl
from openpyxl.formula.translate import Translator
from openpyxl.utils import column_index_from_string, get_column_letter

import generate
import llm_data
from office_templates import OFFICE_SOURCE_ROOT, OFFICE_TEMPLATES, _date, _num

BASE_DIR = Path(__file__).resolve().parent
ROOT = Path(os.environ.get("ATF_TEMPLATE_OUTPUT_ROOT") or BASE_DIR).resolve()
SOURCE_ROOT = Path(
    os.environ.get("ATF_TEMPLATE_SOURCE_ROOT") or (BASE_DIR.parent / "文件库模板")
).resolve()
AUTO_DIR_NAME = "自动生成"
AUTO_ROOT = ROOT / AUTO_DIR_NAME
MAX_ROWS = 60
MAX_COLS = 20
MAX_MERGES = 8
MAX_FORMULAS = 40
MAX_RECORDS = 12
FORM_RECORDS = 2
PLAN_VERSION = "atf.auto-plan/v1"
_FORBIDDEN = re.compile(r'[<>:"/\\|?*\x00-\x1f]')
_CN_NAME = re.compile(r"^[\u4e00-\u9fa5]{2,4}$")
_FORM_LABEL_RE = re.compile(
    r"(姓名|名称|标题|主题|性别|年龄|学历|专业|民族|籍贯|身份证|证件|住址|"
    r"日期|时间|期限|有效期|年月|周期|期间|起止|起始|结束|截止|"
    r"部门|处室|科室|单位|公司|客户|供应商|学校|地址|地点|"
    r"职务|岗位|职位|职称|"
    r"编号|工号|学号|证号|单号|文号|"
    r"电话|手机|邮箱|联系方式|联系人|"
    r"原因|事由|内容|说明|备注|摘要|意见|建议|经过|情况|结果|总结|评价|"
    r"计划|目标|任务|职责|要求|安排|记录|鉴定|考核|检查|导师|年限|"
    r"申请人|请假人|出差人|加班人|值班人|负责人|经办人|审核人|批准人|审批人|"
    r"签收人|记录人|主持人|出席人员|参加人|列席人|缺席人|承办人|销毁人|"
    r"签字|签章|签名|盖章|"
    r"人数|数量|金额|费用|预算|标准|单价|合计|天数|次数|年收入|月薪|薪资|"
    r"类型|方式|类别|状态|是否|等级|成绩|分数|得分|科目|课程|班级|年级|学期|"
    r"批次|数量|单位|规格|型号|品牌|产地|目的地|起点|终点|航班|车次|运单|订单|"
    r"科室|病历|诊断|处方|药品|样本|检验|检查|设备|项目|指标|温度|压力|"
    r"请购|采购|领用|借用|归还|车牌|驾驶员|同行|交通|值班|补贴|^公司$)")

_PRINT_LOCK = threading.Lock()


def _log(msg: str):
    with _PRINT_LOCK:
        print(msg, flush=True)


def _is_formula_value(value) -> bool:
    return (isinstance(value, str) and value.startswith("=")) or type(value).__name__ in (
        "ArrayFormula", "DataTableFormula")


def _formula_text(value) -> str:
    return getattr(value, "text", value)


def _sanitize_stem(stem: str) -> str:
    text = _FORBIDDEN.sub("_", stem)
    text = re.sub(r"\s+", " ", text).strip(" .")
    if len(text) > 60:
        text = text[:60].rstrip(" .")
    return text or "template"


def _clean_label(value) -> str:
    if not isinstance(value, str):
        return ""
    text = re.sub(r"\s+", "", value).strip(":：")
    return text


def _has_border_or_fill(cell) -> bool:
    border = cell.border
    if border and any(getattr(border, side).style for side in ("left", "right", "top", "bottom")):
        return True
    fill = cell.fill
    if fill:
        pattern = getattr(fill, "fill_type", None) or getattr(fill, "patternType", None)
        if pattern:
            return True
    return False


def _merge_index(ws):
    by_cell = {}
    for rng in ws.merged_cells.ranges:
        for r in range(rng.min_row, rng.max_row + 1):
            for c in range(rng.min_col, rng.max_col + 1):
                by_cell[(r, c)] = rng
    return by_cell


CANDIDATE_CACHE = AUTO_ROOT / "_candidates.json"


def _sample_text(value, limit: int = 80) -> str:
    if isinstance(value, (datetime, date)):
        text = value.isoformat()
    elif isinstance(value, dt_time):
        text = value.isoformat()
    else:
        text = str(value)
    text = " ".join(text.split())
    return text if len(text) <= limit else text[: limit - 1] + "…"


def _corpus_candidates(use_cache: bool = True):
    """Return simple clean single-sheet .xlsx candidates recursively under SOURCE_ROOT."""
    if use_cache and CANDIDATE_CACHE.is_file():
        try:
            cached = json.loads(CANDIDATE_CACHE.read_text(encoding="utf-8"))
            entries = cached.get("files") or []
            ok = (cached.get("source_root") == str(SOURCE_ROOT)
                  and cached.get("limits") == {
                      "max_rows": MAX_ROWS, "max_cols": MAX_COLS,
                      "max_merges": MAX_MERGES, "max_formulas": MAX_FORMULAS,
                  })
            out = []
            if ok:
                for e in entries:
                    p = SOURCE_ROOT / e["rel"]
                    st = p.stat()
                    if st.st_mtime_ns != e["mtime_ns"] or st.st_size != e["size"]:
                        ok = False
                        break
                    out.append({"folder": e["folder"], "path": p, "rel": e["rel"],
                                "name": e["name"], "stem": _sanitize_stem(p.stem)})
            if ok:
                return out
        except Exception:  # noqa: BLE001
            pass
    candidates = []
    cache_entries = []
    if not SOURCE_ROOT.is_dir():
        return []
    for dp, dirnames, filenames in os.walk(SOURCE_ROOT):
        dirnames[:] = sorted(
            d for d in dirnames
            if not d.startswith(".") and d not in ("__pycache__", "node_modules"))
        for name in sorted(filenames):
            if not name.lower().endswith(".xlsx") or name.startswith("~$"):
                continue
            path = Path(dp) / name
            rel = path.relative_to(SOURCE_ROOT).as_posix()
            parent = Path(rel).parent.as_posix()
            folder = parent if parent not in (".", "") else "_root"
            try:
                with zipfile.ZipFile(path) as z:
                    parts = z.namelist()
                if any(any(k in n for k in ("chart", "drawing", "media", "vbaProject",
                                           "externalLink", "pivot")) for n in parts):
                    continue
                wb = openpyxl.load_workbook(path, data_only=False)
                sheets = [ws for ws in wb.worksheets if ws.max_row > 1 or ws.max_column > 1]
                if len(sheets) != 1:
                    wb.close()
                    continue
                ws = sheets[0]
                if (ws.max_row > MAX_ROWS or ws.max_column > MAX_COLS
                        or len(ws.merged_cells.ranges) > MAX_MERGES):
                    wb.close()
                    continue
                formulas = sum(
                    1 for row in ws.iter_rows() for cell in row
                    if _is_formula_value(cell.value))
                if formulas > MAX_FORMULAS:
                    wb.close()
                    continue
                wb.close()
                st = path.stat()
                candidates.append({
                    "folder": folder, "path": path, "rel": rel,
                    "name": name, "stem": _sanitize_stem(path.stem),
                })
                cache_entries.append({
                    "folder": folder, "rel": rel, "name": name,
                    "mtime_ns": st.st_mtime_ns, "size": st.st_size,
                })
            except Exception:  # noqa: BLE001 - skip corrupt/non-readable files
                continue
    try:
        AUTO_ROOT.mkdir(parents=True, exist_ok=True)
        CANDIDATE_CACHE.write_text(
            json.dumps({
                "schema": "atf.auto-candidates/v1",
                "source_root": str(SOURCE_ROOT),
                "limits": {
                    "max_rows": MAX_ROWS, "max_cols": MAX_COLS,
                    "max_merges": MAX_MERGES, "max_formulas": MAX_FORMULAS,
                },
                "files": cache_entries,
            }, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
    except Exception:  # noqa: BLE001
        pass
    return candidates


def _configured_sources() -> set[str]:
    configured = set()
    for spec in generate.ALL_TEMPLATES:
        root = SOURCE_ROOT / spec.get("source_root", "") if spec.get("source_root") else SOURCE_ROOT
        p = root / spec["source"]
        try:
            configured.add(p.resolve().as_posix())
        except OSError:
            pass
    return configured


def _hint_for_label(label: str, samples=()) -> str:
    s = _clean_label(label)
    low = s.lower()
    if s in ("序号", "序号NO", "No", "NO", "no") or re.fullmatch(r"no\.?", low):
        return "整数序号，从 1 开始按记录顺序递增"
    if "性别" in s:
        return "只能是 男 或 女"
    if any(k in s for k in ("金额", "单价", "工资", "应发", "实发", "税前", "税后", "费用",
                            "价格", "成本", "预算", "合计", "余额", "报销", "补助", "津贴",
                            "奖励", "罚款", "押金", "薪", "保险", "公积金", "缴纳", "扣款",
                            "提成", "奖金", "收入", "支出", "赔偿", "补偿")):
        return "非负数字（元），保留两位小数以内，与行内其他字段逻辑一致"
    if any(k in s for k in ("数量", "人数", "次数", "天数", "年龄", "年限", "页数", "份数",
                            "库存", "工龄", "完成度", "已完成%")):
        return "合理的非负整数"
    if "手机" in s or "电话" in s or "联系方式" in s:
        return "11 位虚构手机号（1[3-9] 开头，号码自然分散，不要用 **** 脱敏或 0001 连续编号）"
    if any(k in s for k in ("日期", "时间", "年月")):
        if "时间" in s and "日期" not in s:
            return "时间，格式 HH:MM 或 YYYY-MM-DD HH:MM"
        if "出生" in s:
            return "出生日期，格式 YYYY-MM-DD，取值 1975-01-01 至 2003-12-31，与年龄/学历/入职时间匹配"
        if any(k in s for k in ("入职", "签订", "签约", "开始", "起始", "生效")):
            return "日期，格式 YYYY-MM-DD，取值 2015-01-01 至 2026-12-17，应早于或等于对应结束/离职日期"
        if any(k in s for k in ("离职", "结束", "截止", "到期")):
            return "日期，格式 YYYY-MM-DD，取值 2026-01-01 至 2026-12-17，应晚于或等于对应开始/入职日期"
        return "日期，格式 YYYY-MM-DD（或 YYYY-MM-DD HH:MM），取值 2026-11-01 至 2026-12-17"
    if "学历" in s:
        return "学历，取 高中/大专/本科/硕士 之一"
    if "身份证" in s:
        return "18 位虚构身份证号（校验位合法但与真实人员无关，避免真实可查）"
    if any(k in s for k in ("职务", "岗位", "职位", "职称")):
        return "简短中文岗位/职务名称，如 行政专员、会计、销售代表、软件工程师"
    if any(k in s for k in ("姓名", "员工", "申请人", "负责人", "经办人", "经手人", "审核人",
                            "批准人", "审批人", "签收人", "主持人", "记录人", "承办人",
                            "联系人", "领用人", "借用人", "签字", "销售", "商务", "采购人",
                            "仓管员", "财务")):
        return "2~4 个汉字的虚构中文姓名"
    if "部门" in s:
        return "中文部门名称，如 行政部、人事部、财务部、销售部、市场部"
    if any(k in s for k in ("公司", "单位", "供应商", "客户", "厂商", "学校", "医院", "机构",
                            "地址", "地点", "仓库", "库房")):
        return "虚构中文单位/地点名称（2~20 个汉字）"
    if any(k in s for k in ("备注", "说明", "原因", "内容", "摘要", "事项", "事由", "描述",
                            "意见", "情况")):
        return "简短自然的中文说明（2~40 个汉字）"
    if any(k in s for k in ("成绩", "分数", "得分", "满分", "及格")):
        return "按表头含义填写合理分数值（通常 0~100 或规则允许范围）"
    if any(k in s for k in ("科目", "课程", "班级", "年级", "学期", "专业")):
        return "与表头含义一致的中文名称或编号"
    if any(k in s for k in ("状态", "结果", "类型", "方式", "类别", "是否", "等级", "级别")):
        return "简短中文值，与表头含义及行内其他字段一致"
    if any(k in s for k in ("编号", "编码", "单号", "工号", "学号", "证号", "文号", "批号")):
        return "符合表头含义的编号/代码，同一模板内不重复"
    if any(k in s for k in ("规格", "型号")):
        return "简短中文/字母数字规格，如 A4、500ml、标准型"
    samples = [v for v in samples if v is not None]
    if samples and all(isinstance(v, (int, float)) and not isinstance(v, bool) for v in samples):
        return "非负数字，按表头含义填写合理数值"
    if samples and all(isinstance(v, (datetime, date)) for v in samples):
        return "日期，格式 YYYY-MM-DD，取值 2026-11-01 至 2026-12-17"
    if samples and all(isinstance(v, dt_time) for v in samples):
        return "时间，格式 HH:MM"
    return f"{s or label}，按表头含义填写简洁合理的中文或数字，不要留空"


def _infer_table(ws, title: str, sheet_name: str):
    merges = _merge_index(ws)
    max_row, max_col = ws.max_row, ws.max_column
    candidates = []
    for r in range(1, min(max_row, 15) + 1):
        cells = []
        for c in range(1, max_col + 1):
            cell = ws.cell(r, c)
            key = (r, c)
            if key in merges and (merges[key].min_row != r or merges[key].min_col != c):
                continue
            v = cell.value
            if not isinstance(v, str) or _is_formula_value(v):
                continue
            s = re.sub(r"\s+", "", v)
            if not (1 <= len(s) <= 30):
                continue
            if re.match(r"^[\d.\-/年月日]+$", s):
                continue
            cells.append((c, _clean_label(s)))
        # find all contiguous runs of header labels
        runs = []
        current = []
        last_c = None
        for c, label in cells:
            if label:
                if current and c == last_c + 1:
                    current.append((c, label))
                else:
                    if len(current) >= 2:
                        runs.append(current)
                    current = [(c, label)]
                last_c = c
        if len(current) >= 2:
            runs.append(current)
        for run in runs:
            if len(run) >= 2:
                candidates.append((r, run))

    best = None
    for header_row, cols in candidates:
        if header_row >= max_row:
            continue
        col_indices = {c for c, _ in cols}
        data_rows = []
        r = header_row + 1
        consecutive_empty = 0
        while r <= max_row:
            # stop on footer/section markers
            row_vals = []
            for c in range(1, max_col + 1):
                v = ws.cell(r, c).value
                if v is not None and str(v).strip() != "":
                    row_vals.append((c, str(v).strip(), _is_formula_value(v)))
            if any(any(k in txt for k in ("合计", "总计", "小计", "说明", "注：", "填表", "制表",
                                           "审批", "签字"))
                   for c, txt, _isf in row_vals if len(txt) <= 12):
                break
            # merged cells in a data row are only safe when they occupy a single
            # selected column at their anchor (e.g. an empty optional column)
            merge_block = False
            for rng in ws.merged_cells.ranges:
                if rng.min_row <= r <= rng.max_row and (rng.max_col - rng.min_col + 1) >= 2:
                    used_in = [c for c in range(rng.min_col, rng.max_col + 1)
                               if c in col_indices]
                    if used_in and not (len(used_in) == 1 and rng.min_col == used_in[0]):
                        merge_block = True
                        break
            if merge_block:
                break
            styled = sum(1 for c in col_indices if _has_border_or_fill(ws.cell(r, c)))
            nonempty = sum(1 for c, txt, _isf in row_vals if c in col_indices)
            if nonempty == 0 and styled == 0:
                consecutive_empty += 1
                if data_rows or consecutive_empty >= 2:
                    break
                r += 1
                continue
            # row can be data if has values in header columns or has styles across columns
            if nonempty >= 1 or styled >= max(2, len(cols) // 2):
                # if single non-empty text is long footer note, mark other columns empty and no style
                if nonempty == 1 and styled == 0:
                    txt = next(t for c, t, _ in row_vals if c in col_indices)
                    if len(txt) > 20:
                        break
                data_rows.append(r)
                consecutive_empty = 0
                r += 1
                continue
            break
        if not data_rows:
            # blank template table: header row followed by empty rows with no borders
            if len(cols) >= 3 and header_row + 1 <= max_row:
                blank_rows = []
                for r in range(header_row + 1, min(max_row, header_row + MAX_RECORDS) + 1):
                    row_vals = []
                    for c in range(1, max_col + 1):
                        v = ws.cell(r, c).value
                        if v is not None and str(v).strip() != "":
                            row_vals.append((c, str(v).strip(), _is_formula_value(v)))
                    if any(any(k in txt for k in ("合计", "总计", "小计", "说明", "注：", "填表",
                                                   "制表", "审批", "签字"))
                           for c, txt, _isf in row_vals if len(txt) <= 12):
                        break
                    used_in = []
                    bad_merge = False
                    for rng in ws.merged_cells.ranges:
                        if rng.min_row <= r <= rng.max_row:
                            m = [c for c in range(rng.min_col, rng.max_col + 1)
                                 if c in col_indices]
                            if m and not (len(m) == 1 and rng.min_col == m[0]):
                                bad_merge = True
                                break
                    if bad_merge:
                        break
                    if any(c in col_indices for c, _t, _f in row_vals):
                        break
                    blank_rows.append(r)
                if blank_rows:
                    data_rows = blank_rows
        if not data_rows:
            continue
        # trim trailing rows that look like footer
        while data_rows:
            last = data_rows[-1]
            vals = [ws.cell(last, c).value for c, _ in cols]
            if any(isinstance(v, str) and any(k in v for k in ("合计", "总计", "签字", "审批", "说明")) for v in vals):
                data_rows.pop()
            else:
                break
        if not data_rows:
            continue
        score = len(cols) * 10 + len(data_rows) * 3 - header_row * 0.2
        if best is None or score > best[0]:
            best = (score, header_row, cols, data_rows)

    if not best:
        return None
    _score, header_row, cols, data_rows = best
    # reject workbooks with a second table above the chosen header
    for other_row, other_run in candidates:
        if other_row != header_row and other_row < header_row and len(other_run) >= 3:
            if other_row < header_row - 1 or set(c for c, _ in other_run) != set(c for c, _ in cols):
                return None
    # selected contiguous rows
    data_rows = sorted(set(data_rows))
    contiguous = [data_rows[0]]
    for r in data_rows[1:]:
        if r == contiguous[-1] + 1:
            contiguous.append(r)
        else:
            break
    text_cols = [(c, label) for c, label in cols if label]
    if len(text_cols) < 2:
        return None

    formula_cols = {}
    for c, label in text_cols:
        formula_found = None
        for r in contiguous:
            v = ws.cell(r, c).value
            if _is_formula_value(v):
                formula_found = (r, _formula_text(v))
                break
        if formula_found:
            r, text = formula_found
            if type(ws.cell(r, c).value).__name__ != "str":
                return None
            formula_cols[c] = {"origin_row": r, "formula": text, "label": label}

    selected = contiguous[:MAX_RECORDS]
    extra_rows = [r for r in data_rows if r not in selected]
    record_count = len(selected)
    if record_count < 1:
        return None

    fields, labels_out, field_hints = [], {}, {}
    column_keys = {}
    seen_keys = set()
    seen_labels = {}
    for c, label in text_cols:
        if c in formula_cols:
            continue
        if label == "序号" and "seq" not in seen_keys:
            key = "seq"
        else:
            key = f"f_{get_column_letter(c).lower()}"
            if key in seen_keys:
                key = f"f_{c}"
        seen_keys.add(key)
        col_letter = get_column_letter(c)
        disp = label
        if label in seen_labels:
            disp = f"{label}（{col_letter}列）"
        seen_labels[label] = seen_labels.get(label, 0) + 1
        samples = [ws.cell(r, c).value for r in contiguous[: min(len(contiguous), 4)]
                   if not _is_formula_value(ws.cell(r, c).value)]
        fields.append(key)
        labels_out[key] = disp
        field_hints[key] = _hint_for_label(label, samples)
        column_keys[c] = key

    if len(fields) < 3:
        return None
    base_labels = [label for _c, label in text_cols if _c not in formula_cols]
    if any(re.match(r"^(列\d+|序号\d+)$", lb) for lb in base_labels):
        return None
    # reject only merges that would leave a used field unwritable
    used_cols = set(column_keys) | set(formula_cols)
    for r in data_rows:
        for rng in ws.merged_cells.ranges:
            if rng.min_row <= r <= rng.max_row:
                used_in = [c for c in range(rng.min_col, rng.max_col + 1)
                           if c in used_cols]
                if not used_in:
                    continue
                # vertical merges across data rows would leave stale merged blocks
                if rng.max_row > rng.min_row:
                    return None
                if not (len(used_in) == 1 and rng.min_col == used_in[0]):
                    return None
    # detect column value types from sample cells
    col_types = {}
    for c, _label in text_cols:
        if c not in column_keys:
            continue
        samples = [ws.cell(r, c).value for r in contiguous
                   if not _is_formula_value(ws.cell(r, c).value) and ws.cell(r, c).value is not None]
        if samples and all(isinstance(v, (int, float)) and not isinstance(v, bool) for v in samples):
            col_types[c] = "number"
        elif samples and all(isinstance(v, (datetime, date)) for v in samples):
            col_types[c] = "datetime" if any(isinstance(v, datetime) for v in samples) else "date"
        elif samples and all(isinstance(v, dt_time) for v in samples):
            col_types[c] = "time"

    row_ops = [{
        "op": "row", "sheet": sheet_name, "start_row": selected[0],
        "columns": {get_column_letter(c): "{" + key + "}" for c, key in column_keys.items()},
    }]
    scenario = (f"为《{title}》生成 {record_count} 条记录：每条记录对应表格中的一行，"
                "严格按各列表头含义填写，数据自然、合理且互不重复。")
    rules_text = (
        "- 每个字段必须严格符合对应中文表头的含义，行内字段之间语义一致、数值合理。\n"
        "- 若字段为序号，按 1 开始顺序递增；编号/姓名/单号等尽量不重复。\n"
        "- 日期按字段说明取值；无特殊说明时使用合理日期；金额、数量等按含义填写非负数字。\n"
        "- 所有人物、公司/单位、证件号、电话等均为虚构，避免真实可查信息。\n"
        "- 不要留空；不要输出未定义字段。")
    plan = {
        "kind": "table", "sheet": sheet_name, "title": title,
        "header_row": header_row, "selected_rows": selected,
        "extra_rows": extra_rows, "formula_cols": {str(k): v for k, v in formula_cols.items()},
        "column_keys": {str(k): v for k, v in column_keys.items()},
        "col_types": {str(k): v for k, v in col_types.items()},
        "record_count": record_count,
        "fields": fields, "labels": labels_out, "field_hints": field_hints,
        "scenario": scenario, "rules": rules_text,
        "row_ops": row_ops, "ops": [],
    }
    return plan


def _fillable_form_target(value) -> bool:
    if value is None or str(value).strip() == "":
        return True
    if not isinstance(value, str):
        return False
    s = value.strip()
    if len(s) > 60:
        return False
    return any(tok in s for tok in ("XX", "□", "年", "月", "日", "时", "分", "___", "____"))


def _form_label_ok(raw: str, label: str) -> bool:
    if not (2 <= len(label) <= 12):
        return False
    if len(re.sub(r"\s+", "", raw)) > 16:
        return False
    if raw.endswith(("。", "！", "?", "？", "；", ";")):
        return False
    if any(k in raw for k in ("注：", "注:", "说明：", "说明:", "以下栏目",
                              "填表说明", "一式", "本证明", "本表", "备注：本")):
        return False
    if any(k in label for k in ("有限公司", "有限责任", "股份", "：", ":")):
        return False
    if re.search(r"[0-9A-Za-z□■√]", label):
        return False
    if label in {"先生", "女士", "发生于", "购买日本生产现金流量", "购买A设备"}:
        return False
    return True


def _form_target_usable(target_cell) -> bool:
    val = target_cell.value
    if val is None or str(val).strip() == "":
        return True
    if _is_formula_value(val):
        return False
    if isinstance(val, str):
        s = re.sub(r"\s+", "", val)
        if len(s) > 60:
            return False
        if s.endswith((":", "：")):
            return False
        if len(s) <= 10 and _FORM_LABEL_RE.fullmatch(s):
            return False
    return True


def _infer_form(ws, title: str, sheet_name: str):
    merges = _merge_index(ws)
    max_row, max_col = ws.max_row, ws.max_column
    fields = []  # (key, label, coord, sample_type)
    labels_out, field_hints = {}, {}
    targets = set()
    seen_labels = set()
    used_keys = set()
    for r in range(1, max_row + 1):
        for c in range(1, max_col + 1):
            if (r, c) in targets:
                continue
            cell = ws.cell(r, c)
            v = cell.value
            if not isinstance(v, str) or _is_formula_value(v):
                continue
            raw = v.strip()
            if not (2 <= len(re.sub(r"\s+", "", raw)) <= 16):
                continue
            label = _clean_label(raw)
            if not _form_label_ok(raw, label):
                continue
            if not (_FORM_LABEL_RE.search(label) or raw.endswith((":", "："))):
                continue
            # skip title/footer/section headers: wide merges
            rng = merges.get((r, c))
            if rng and (rng.min_row != r or rng.min_col != c):
                continue
            if rng and (rng.max_col - rng.min_col + 1) > 3:
                continue
            start_col = (rng.max_col if rng else c) + 1
            if start_col > max_col:
                continue
            # find target cell (allow overwriting existing sample values)
            target = ws.cell(r, start_col)
            trng = merges.get((r, start_col))
            if trng:
                target = ws.cell(trng.min_row, trng.min_col)
            coord = target.coordinate
            if coord in targets:
                continue
            if not _form_target_usable(target):
                continue
            # require at least one more non-empty cell in row or a colon / wide input
            row_nonempty = sum(1 for cc in range(1, max_col + 1)
                               if ws.cell(r, cc).value not in (None, ""))
            target_wide = bool(trng and (trng.max_col - trng.min_col + 1) >= 2)
            bordered = _has_border_or_fill(cell) and _has_border_or_fill(target)
            if (row_nonempty < 2 and not raw.endswith((":", "："))
                    and not target_wide and not bordered):
                continue
            # skip obvious footer labels / notes
            if any(k in label for k in ("制作", "说明本", "共三份")):
                continue
            disp = label
            if label in seen_labels:
                disp = f"{label}({coord})"
            seen_labels.add(label)
            key = "name" if label == "姓名" else ("gender" if label == "性别" else f"f_{len(fields)}")
            while key in used_keys:
                key = f"{key}_{len(fields)}"
            used_keys.add(key)
            fields.append({"key": key, "label": label, "coord": coord})
            targets.add(coord)
            labels_out[key] = disp
            field_hints[key] = _hint_for_label(label, ())
    # standalone date placeholders such as "2020 年 XX 月 XX 日" / "20XX年XX月XX日至..."
    for r in range(1, max_row + 1):
        for c in range(1, max_col + 1):
            cell = ws.cell(r, c)
            v = cell.value
            if not isinstance(v, str) or _is_formula_value(v):
                continue
            if "XX" not in v or len(v) > 30 or not any(k in v for k in ("年", "月", "日")):
                continue
            rng = merges.get((r, c))
            if rng and (rng.min_row != r or rng.min_col != c):
                continue
            coord = cell.coordinate
            if coord in targets:
                continue
            label = "日期范围" if "至" in v else "日期"
            key = f"f_{len(fields)}"
            while key in used_keys:
                key = f"{key}_x"
            used_keys.add(key)
            fields.append({"key": key, "label": label, "coord": coord})
            targets.add(coord)
            labels_out[key] = label
            field_hints[key] = _hint_for_label("日期", ())
    if len(fields) < 3 or len(fields) > 20:
        return None
    recognized = sum(1 for f in fields if _FORM_LABEL_RE.search(f["label"]))
    if recognized < 3 or recognized / len(fields) < 0.6:
        return None
    # reuse an existing 序号 field for the filename sequence when present
    existing_seq = next((f for f in fields if f["label"] == "序号"), None)
    if existing_seq:
        old_key = existing_seq["key"]
        existing_seq["key"] = "seq"
        labels_out["seq"] = labels_out.pop(old_key, "序号")
        field_hints["seq"] = field_hints.pop(
            old_key, "整数序号，从 1 开始按记录顺序递增")
    else:
        fields.insert(0, {"key": "seq", "label": "序号", "coord": None})
        labels_out = {"seq": "序号", **labels_out}
        field_hints = {"seq": "整数序号，从 1 开始按记录顺序递增", **field_hints}
    field_order = [f["key"] for f in fields]
    ops = [{"op": "cell", "sheet": sheet_name, "cell": f["coord"], "value": "{" + f["key"] + "}"}
           for f in fields if f["coord"]]
    scenario = (f"为《{title}》生成 {FORM_RECORDS} 条记录：按表格中的字段填写一份完整、自然、"
                "字段之间语义自洽的中文表单/单据数据。")
    rules_text = (
        "- 每个字段必须符合对应中文字段名/标签的含义，字段之间逻辑一致。\n"
        "- 日期按字段说明取值；无特殊说明时使用合理日期；金额、数量等按含义填写非负数字。\n"
        "- 所有人物、单位、号码均为虚构；电话等字段用自然分散的虚构号码。\n"
        "- 不要留空；不要输出未定义字段。")
    plan = {
        "kind": "form", "sheet": sheet_name, "title": title,
        "record_count": FORM_RECORDS, "fields": field_order,
        "labels": labels_out, "field_hints": field_hints,
        "scenario": scenario, "rules": rules_text, "ops": ops,
        "field_coords": {f["key"]: f["coord"] for f in fields if f["coord"]},
    }
    return plan


def infer_spec(candidate: dict):
    path = candidate["path"]
    wb = openpyxl.load_workbook(path, data_only=False)
    try:
        sheets = [ws for ws in wb.worksheets if ws.max_row > 1 or ws.max_column > 1]
        if len(sheets) != 1:
            return None, "not single sheet"
        ws = sheets[0]
        title = Path(candidate["name"]).stem
        plan = _infer_table(ws, title, ws.title)
        if plan is None:
            plan = _infer_form(ws, title, ws.title)
        if plan is None:
            return None, "no clear table/form structure"
        if plan["kind"] == "table":
            # verify formula translations for selected rows
            for col_s, info in plan["formula_cols"].items():
                col = int(col_s)
                col_letter = get_column_letter(col)
                origin = f"{col_letter}{info['origin_row']}"
                for r in plan["selected_rows"]:
                    try:
                        Translator(info["formula"], origin=origin).translate_formula(f"{col_letter}{r}")
                    except Exception as exc:  # noqa: BLE001
                        return None, f"formula translation failed: {exc}"
            filename = f"{candidate['stem']}-{{count}}行.xlsx"
            mode = "multi"
        else:
            filename = f"{candidate['stem']}-{{seq:02d}}.xlsx"
            mode = "single"
        slug = candidate["stem"]
        if plan["kind"] == "table":
            structure = [
                f"sheet={ws.title}",
                f"header_row={plan['header_row']}",
                f"fields={len(plan['fields'])}",
                f"rows={plan['record_count']}",
                "layout=表格：表头行下方每行是一条记录",
            ]
            samples = []
            for r in plan["selected_rows"][:2]:
                sample = {}
                for c_s, key in plan["column_keys"].items():
                    value = ws.cell(r, int(c_s)).value
                    if value is not None and str(value).strip() != "":
                        sample[key] = _sample_text(value)
                for c_s, info in plan["formula_cols"].items():
                    sample[f"formula_col_{c_s}"] = info.get("formula", "")
                if sample:
                    samples.append(sample)
        else:
            structure = [
                f"sheet={ws.title}",
                f"fields={len(plan['fields'])}",
                f"records={plan['record_count']}",
                "layout=表单：每份输出对应一条记录，标签右侧为填写格",
            ]
            sample = {}
            for key, coord in plan.get("field_coords", {}).items():
                value = ws[coord].value
                if value is not None and str(value).strip() != "":
                    sample[key] = _sample_text(value)
            samples = [sample] if sample else []
        template_context = {
            "kind": plan["kind"],
            "sheet": ws.title,
            "file_name": candidate["name"],
            "structure": structure,
            "samples": samples,
        }
        spec = {
            "category": f"{AUTO_DIR_NAME}/{candidate['folder']}",
            "slug": slug,
            "title": f"{title}（自动）",
            "source_root": "",
            "source": candidate["rel"],
            "mode": mode,
            "filename": filename,
            "record_count": plan["record_count"],
            "domain": "待领域分析",
            "purpose": "",
            "review_focus": "",
            "field_labels": plan["labels"],
            "field_order": plan["fields"],
            "validator": _auto_validator,
            "auto_domain": True,
            "constraints": [],
            "template_context": template_context,
            "data_rules": {
                "field_hints": plan["field_hints"],
                "scenario": plan["scenario"],
                "rules": plan["rules"],
            },
            "ops": plan.get("ops", []),
            "row_ops": plan.get("row_ops", []),
            "_auto_plan": plan,
        }
        return spec, ""
    finally:
        wb.close()


def _auto_validator(spec, records, fields, errors):
    seen = set()
    for i, rec in enumerate(records):
        if not isinstance(rec, dict):
            continue
        for f in fields:
            v = rec.get(f)
            if isinstance(v, str):
                s = v.strip()
                if any(k in s for k in ("待填写", "请填写", "placeholder", "PLACEHOLDER", "示例数据")):
                    errors.append(f"记录{i+1}: 字段 {f} 疑似占位符 {v!r}")
            if f == "seq":
                continue
        sig = tuple(json.dumps(rec.get(f), ensure_ascii=False, sort_keys=True) for f in fields if f != "seq")
        if sig in seen:
            errors.append(f"记录{i+1}: 与前面记录内容完全重复")
        seen.add(sig)
    # numeric sanity for obvious numeric fields
    hints = spec.get("data_rules", {}).get("field_hints", {})
    for i, rec in enumerate(records):
        if not isinstance(rec, dict):
            continue
        for f in fields:
            hint = hints.get(f, "")
            v = rec.get(f)
            if "非负数字" in hint or "非负整数" in hint:
                if isinstance(v, (int, float)) and not isinstance(v, bool):
                    if v < 0:
                        errors.append(f"记录{i+1}: 字段 {f} 不能为负数（{v}）")
                    if "非负整数" in hint and abs(float(v) - round(float(v))) > 1e-9:
                        errors.append(f"记录{i+1}: 字段 {f} 应为整数（{v}）")
                else:
                    try:
                        _num(v)
                    except ValueError as exc:
                        errors.append(f"记录{i+1}: {exc}")


def _parse_value_for_cell(value, col_type):
    if value is None:
        return value
    if col_type == "number":
        try:
            n = float(str(value).replace(",", ""))
            return int(n) if n.is_integer() and "." not in str(value) else n
        except ValueError:
            return value
    if col_type in ("datetime", "date", "time"):
        s = str(value).strip()
        fmts = ["%Y-%m-%d %H:%M:%S", "%Y-%m-%d %H:%M", "%Y-%m-%d", "%H:%M:%S", "%H:%M"]
        for fmt in fmts:
            try:
                dt = datetime.strptime(s, fmt)
                if col_type == "date":
                    return dt.date()
                if col_type == "time":
                    return dt.time()
                return dt
            except ValueError:
                continue
    return value


def render_auto_table(plan: dict, template: Path, target: Path, records: list[dict]):
    wb = openpyxl.load_workbook(template)
    ws = wb[plan["sheet"]]
    col_keys = {int(k): v for k, v in plan["column_keys"].items()}
    col_types = {int(k): v for k, v in plan.get("col_types", {}).items()}
    formula_cols = {int(k): v for k, v in plan.get("formula_cols", {}).items()}
    selected = plan["selected_rows"]
    for row_idx, rec in zip(selected, records):
        for col, key in col_keys.items():
            ws.cell(row=row_idx, column=col).value = _parse_value_for_cell(
                rec.get(key), col_types.get(col))
        for col, info in formula_cols.items():
            col_letter = get_column_letter(col)
            origin = f"{col_letter}{info['origin_row']}"
            formula = Translator(info["formula"], origin=origin).translate_formula(
                f"{col_letter}{row_idx}")
            ws.cell(row=row_idx, column=col).value = formula
    for r in plan.get("extra_rows", []):
        for col in list(col_keys) + list(formula_cols):
            cell = ws.cell(r, col)
            if type(cell).__name__ == "MergedCell" or _is_formula_value(cell.value):
                continue
            cell.value = None
    # refresh static numeric total cells in footer rows (formula totals stay untouched)
    data_end = max(list(plan.get("extra_rows") or []) or selected)
    for r in range(data_end + 1, min(ws.max_row, data_end + 4) + 1):
        row_vals = [ws.cell(r, c).value for c in range(1, ws.max_column + 1)]
        if not any(isinstance(v, str) and any(k in v for k in ("合计", "总计", "小计"))
                   for v in row_vals):
            continue
        for col in list(col_keys) + list(formula_cols):
            cell = ws.cell(r, col)
            if isinstance(cell.value, (int, float)) and not isinstance(cell.value, bool):
                letter = get_column_letter(col)
                cell.value = f"=SUM({letter}{selected[0]}:{letter}{selected[-1]})"
        break
    wb.properties.creator = "atf-template-generator"
    wb.properties.lastModifiedBy = "atf-template-generator"
    wb.properties.created = datetime(2026, 1, 1)
    wb.properties.modified = datetime(2026, 1, 1)
    import io
    buf = io.BytesIO()
    wb.save(buf)
    generate._normalize_ooxml_bytes(buf.getvalue(), target)


def render_auto_form(plan: dict, template: Path, target: Path, rec: dict):
    wb = openpyxl.load_workbook(template)
    ws = wb[plan["sheet"]]
    for key, coord in plan["field_coords"].items():
        cell = ws[coord]
        if type(cell).__name__ == "MergedCell":
            raise RuntimeError(f"form target {coord} is a merged non-anchor cell")
        cell.value = rec.get(key)
    wb.properties.creator = "atf-template-generator"
    wb.properties.lastModifiedBy = "atf-template-generator"
    wb.properties.created = datetime(2026, 1, 1)
    wb.properties.modified = datetime(2026, 1, 1)
    import io
    buf = io.BytesIO()
    wb.save(buf)
    generate._normalize_ooxml_bytes(buf.getvalue(), target)


def _sha256(path: Path) -> str:
    h = hashlib.sha256()
    with path.open("rb") as f:
        for chunk in iter(lambda: f.read(1024 * 1024), b""):
            h.update(chunk)
    return h.hexdigest()


def build_auto(spec: dict, *, refresh: bool = False) -> dict:
    source = generate._source_path(spec)
    out_dir = ROOT / spec["category"] / spec["slug"]
    out_dir.mkdir(parents=True, exist_ok=True)
    template_path = out_dir / ("template" + source.suffix.lower())
    if not template_path.exists() or _sha256(template_path) != _sha256(source):
        shutil.copy2(source, template_path)
    plan = spec["_auto_plan"]
    labels = spec["field_labels"]
    cache_ok = False
    if (not refresh and (out_dir / "records.json").exists()
            and (out_dir / "mapping.json").exists()
            and (out_dir / "domain_profile.json").exists()):
        try:
            old_map = json.loads((out_dir / "mapping.json").read_text(encoding="utf-8"))
            cache_ok = ([f.get("key") for f in old_map.get("fields", [])] == spec["field_order"]
                        and old_map.get("kind") == plan["kind"]
                        and old_map.get("template_sha256", "") == spec.get("template_sha256", ""))
        except Exception:  # noqa: BLE001
            cache_ok = False
    records, llm_payload = llm_data.generate_records(
        spec, spec["field_order"], labels, out_dir,
        refresh=refresh or not cache_ok, auto_domain=True,
        template_context=spec.get("template_context"))
    output_dir = out_dir / "output"
    output_dir.mkdir(parents=True, exist_ok=True)
    for stale in output_dir.iterdir():
        if stale.is_file() and not stale.name.startswith("~$"):
            try:
                stale.unlink()
            except PermissionError:
                pass
    outputs = []
    output_names = []
    if plan["kind"] == "table":
        name = spec["filename"].format(count=len(records))
        target = output_dir / name
        render_auto_table(plan, template_path, target, records)
        verify = generate.verify_output(target)
        outputs.append({"file": f"output/{name}", "records": len(records),
                        "sha256": _sha256(target), "size": target.stat().st_size,
                        "verify": verify})
        output_names = [name] * len(records)
    else:
        for rec in records:
            name = spec["filename"].format(seq=rec.get("seq", 0), **{k: v for k, v in rec.items() if k != "seq"})
            target = output_dir / name
            render_auto_form(plan, template_path, target, rec)
            verify = generate.verify_output(target)
            outputs.append({"file": f"output/{name}", "record": rec.get("seq"),
                            "sha256": _sha256(target), "size": target.stat().st_size,
                            "verify": verify})
            output_names.append(name)
    fields = spec["field_order"]
    generate.write_ledger(out_dir / "data.xlsx", records, output_names, fields, labels)
    profile_file = "domain_profile.json" if (out_dir / "domain_profile.json").is_file() else ""
    profile_meta = llm_data.public_meta(llm_payload).get("domain_profile") or {}
    mapping = {
        "slug": spec["slug"], "title": spec["title"], "category": spec["category"],
        "domain": spec.get("domain", ""), "purpose": spec.get("purpose", ""),
        "domain_profile": profile_file,
        "template_sha256": spec.get("template_sha256", ""),
        "constraints": spec.get("constraints", []),
        "source_root": spec["source_root"], "source": spec["source"],
        "mode": spec["mode"], "filename": spec["filename"], "kind": plan["kind"],
        "record_count": len(records), "fields": [{"key": k, "label": labels.get(k, k)} for k in fields],
        "operations": {"row_ops": spec.get("row_ops", []), "ops": spec.get("ops", [])},
        "auto_plan": {k: v for k, v in plan.items() if k not in ("row_ops", "ops")},
    }
    (out_dir / "mapping.json").write_text(json.dumps(mapping, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
    report = {
        "slug": spec["slug"], "title": spec["title"], "category": spec["category"],
        "domain": spec.get("domain", ""), "purpose": spec.get("purpose", ""),
        "domain_profile": profile_file,
        "source_root": spec["source_root"], "source": spec["source"],
        "mode": spec["mode"], "kind": plan["kind"], "record_count": len(records),
        "outputs": outputs,
        "all_verify_ok": all(o["verify"].get("ok", True) for o in outputs),
        "llm": {
            "model": llm_payload.get("model"), "attempts": llm_payload.get("attempts"),
            "prompt_version": llm_payload.get("prompt_version"),
            "calls": len(llm_payload.get("calls", [])),
            "validation": llm_payload.get("validation"),
            "domain_profile": profile_meta,
        },
    }
    (out_dir / "report.json").write_text(json.dumps(report, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
    return {
        "slug": spec["slug"], "folder": spec["category"].split("/", 1)[1],
        "title": spec["title"], "source": spec["source"], "kind": plan["kind"],
        "domain": spec.get("domain", ""), "purpose": spec.get("purpose", ""),
        "record_count": len(records), "dir": f"{spec['category']}/{spec['slug']}",
        "outputs": [f"{spec['category']}/{spec['slug']}/{o['file']}" for o in outputs],
        "report": f"{spec['category']}/{spec['slug']}/report.json",
    }


def discover_plans():
    candidates = _corpus_candidates()
    configured = _configured_sources()
    seen_hashes = {}
    plans, failures, configured_skipped = [], [], 0
    for cand in candidates:
        if cand["path"].resolve().as_posix() in configured:
            configured_skipped += 1
            continue
        try:
            digest = _sha256(cand["path"])
        except OSError as exc:
            failures.append({**cand, "reason": f"hash failed: {exc}"})
            continue
        if digest in seen_hashes:
            failures.append({**cand, "reason": f"duplicate_of {seen_hashes[digest]}"})
            continue
        spec, reason = infer_spec(cand)
        if spec is None:
            failures.append({**cand, "reason": reason})
            continue
        spec["_hash"] = digest
        spec["template_sha256"] = digest
        spec.setdefault("template_context", {})["fingerprint"] = digest
        seen_hashes[digest] = cand["rel"]
        plans.append(spec)
    # ensure unique slugs per folder
    used = {}
    for spec in plans:
        folder = spec["category"]
        base = spec["slug"]
        n = 1
        while (folder, spec["slug"]) in used:
            n += 1
            spec["slug"] = f"{base}-{n}"
        used[(folder, spec["slug"])] = True
    return candidates, plans, failures, configured_skipped


def _summary(failures, plans, configured_skipped, generated, failed_build):
    return {
        "schema": "atf.auto-office/v1",
        "plan_version": PLAN_VERSION,
        "discovered_simple": len(plans) + len(failures) + configured_skipped,
        "configured_existing_skipped": configured_skipped,
        "planned": len(plans),
        "planned_table": sum(1 for p in plans if p["_auto_plan"]["kind"] == "table"),
        "planned_form": sum(1 for p in plans if p["_auto_plan"]["kind"] == "form"),
        "inference_failed": len(failures),
        "generated": len(generated),
        "build_failed": len(failed_build),
        "output_file_count": sum(len(g["outputs"]) for g in generated),
        "record_count": sum(g["record_count"] for g in generated),
    }


def main():
    global ROOT, SOURCE_ROOT, AUTO_ROOT, CANDIDATE_CACHE
    global MAX_ROWS, MAX_COLS, MAX_MERGES, MAX_FORMULAS
    parser = argparse.ArgumentParser()
    parser.add_argument("--plan-only", action="store_true")
    parser.add_argument("--limit", type=int, default=0)
    parser.add_argument("--jobs", type=int, default=1)
    parser.add_argument("--folder", default="", help="only generate plans from a folder substring")
    parser.add_argument("--refresh-llm", action="store_true",
                        help="ignore domain/records caches and call the LLM again")
    parser.add_argument("--source-root", default=os.environ.get("ATF_TEMPLATE_SOURCE_ROOT")
                        or str(BASE_DIR.parent / "文件库模板"),
                        help="模板源目录（递归扫描任意子目录）")
    parser.add_argument("--output-root", default=os.environ.get("ATF_TEMPLATE_OUTPUT_ROOT")
                        or str(BASE_DIR),
                        help="自动生成产物输出目录（其下创建 自动生成/）")
    parser.add_argument("--max-rows", type=int, default=MAX_ROWS)
    parser.add_argument("--max-cols", type=int, default=MAX_COLS)
    parser.add_argument("--max-merges", type=int, default=MAX_MERGES)
    parser.add_argument("--max-formulas", type=int, default=MAX_FORMULAS)
    args = parser.parse_args()

    ROOT = Path(args.output_root).resolve()
    SOURCE_ROOT = Path(args.source_root).resolve()
    AUTO_ROOT = ROOT / AUTO_DIR_NAME
    CANDIDATE_CACHE = AUTO_ROOT / "_candidates.json"
    MAX_ROWS = max(2, args.max_rows)
    MAX_COLS = max(2, args.max_cols)
    MAX_MERGES = max(0, args.max_merges)
    MAX_FORMULAS = max(0, args.max_formulas)
    if not SOURCE_ROOT.is_dir():
        parser.error(f"source root does not exist: {SOURCE_ROOT}")
    ROOT.mkdir(parents=True, exist_ok=True)
    generate.ROOT = ROOT
    generate.SOURCE_ROOT = SOURCE_ROOT
    generate.OFFICE_ROOT = SOURCE_ROOT / OFFICE_SOURCE_ROOT

    t0 = time.time()
    candidates, plans, failures, configured_skipped = discover_plans()
    if args.folder:
        plans = [p for p in plans if args.folder in p["source"]]
    summary = _summary(failures, plans, configured_skipped, [], [])
    _log(f"[plan] simple candidates={summary['discovered_simple']} configured_skipped={configured_skipped} "
         f"plans={summary['planned']} (table={summary['planned_table']}, form={summary['planned_form']}) "
         f"inference_failed={summary['inference_failed']} ({time.time()-t0:.1f}s)")
    AUTO_ROOT.mkdir(parents=True, exist_ok=True)
    plan_dump = {
        "schema": "atf.auto-plans/v1",
        "summary": summary,
        "plans": [{k: v for k, v in p.items()
                   if k not in ("_auto_plan", "_hash", "validator")} |
                  {"kind": p["_auto_plan"]["kind"]} for p in plans],
        "inference_failures": [{"folder": f["folder"], "source": f["rel"], "reason": f["reason"]}
                               for f in failures],
    }
    (AUTO_ROOT / "_plans.json").write_text(
        json.dumps(plan_dump, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
    if args.plan_only:
        return 0

    targets = plans[:args.limit] if args.limit else plans
    generated, failed_build = [], []
    todo = []
    for spec in targets:
        out_dir = ROOT / spec["category"] / spec["slug"]
        report_path = out_dir / "report.json"
        if (not args.refresh_llm and report_path.exists()
                and (out_dir / "records.json").exists()
                and (out_dir / "mapping.json").exists()
                and (out_dir / "domain_profile.json").exists()):
            try:
                rep = json.loads(report_path.read_text(encoding="utf-8"))
                rec = json.loads((out_dir / "records.json").read_text(encoding="utf-8"))
                mapping = json.loads((out_dir / "mapping.json").read_text(encoding="utf-8"))
                mapped_fields = [f.get("key") for f in mapping.get("fields", [])]
                if (rep.get("record_count") == len(rec.get("records", []))
                        and mapping.get("kind") == spec["_auto_plan"]["kind"]
                        and mapped_fields == spec["field_order"]
                        and rep.get("source") == spec["source"]
                        and mapping.get("template_sha256", "") == spec.get("template_sha256", "")):
                    generated.append({
                        "slug": spec["slug"], "folder": spec["category"].split("/", 1)[1],
                        "title": spec["title"], "source": spec["source"],
                        "kind": spec["_auto_plan"]["kind"],
                        "domain": rep.get("domain") or mapping.get("domain", ""),
                        "purpose": rep.get("purpose") or mapping.get("purpose", ""),
                        "record_count": rep["record_count"],
                        "dir": f"{spec['category']}/{spec['slug']}",
                        "outputs": [f"{spec['category']}/{spec['slug']}/{o['file']}" for o in rep["outputs"]],
                        "report": f"{spec['category']}/{spec['slug']}/report.json",
                    })
                    continue
            except Exception:  # noqa: BLE001
                pass
        todo.append(spec)
    _log(f"[run] targets={len(targets)} cached={len(generated)} todo={len(todo)} jobs={args.jobs}")

    def worker(spec):
        t = time.time()
        try:
            result = build_auto(spec, refresh=args.refresh_llm)
            _log(f"[ok] {spec['category']}/{spec['slug']} "
                 f"[{result['kind']} {result['record_count']} -> {len(result['outputs'])}] {time.time()-t:.1f}s")
            return ("ok", result, None)
        except Exception as exc:  # noqa: BLE001
            _log(f"[fail] {spec['category']}/{spec['slug']}: {exc}")
            return ("fail", {"slug": spec["slug"], "folder": spec["category"].split("/", 1)[1],
                             "source": spec["source"], "reason": str(exc)}, exc)

    if args.jobs <= 1:
        results = [worker(spec) for spec in todo]
    else:
        with concurrent.futures.ThreadPoolExecutor(max_workers=args.jobs) as ex:
            results = list(ex.map(worker, todo))
    for status, payload, _exc in results:
        if status == "ok":
            generated.append(payload)
        else:
            failed_build.append(payload)
    summary = _summary(failures, plans, configured_skipped, generated, failed_build)
    by_domain: dict[str, int] = {}
    for item in generated:
        domain = item.get("domain") or "未分类"
        by_domain[domain] = by_domain.get(domain, 0) + 1
    summary["by_domain"] = by_domain
    index = {
        "schema": "atf.auto-office/v1",
        "plan_version": PLAN_VERSION,
        "summary": summary,
        "templates": sorted(generated, key=lambda g: g["source"]),
        "build_failures": sorted(failed_build, key=lambda f: f["source"]),
        "inference_failures": [{"folder": f["folder"], "source": f["rel"], "reason": f["reason"]}
                               for f in failures],
    }
    if not args.limit and not args.folder:
        valid_paths = set()
        for p in plans:
            rel_category = p["category"].split("/", 1)[1] if "/" in p["category"] else ""
            valid_paths.add((AUTO_ROOT / rel_category / p["slug"]).resolve())
        for dirpath, _dirnames, filenames in os.walk(AUTO_ROOT, topdown=False):
            current = Path(dirpath)
            if current == AUTO_ROOT:
                continue
            if (("report.json" in filenames or "mapping.json" in filenames)
                    and current.resolve() not in valid_paths):
                shutil.rmtree(current, ignore_errors=True)
    (AUTO_ROOT / "index.json").write_text(json.dumps(index, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
    _log(f"[done] {time.time()-t0:.1f}s summary={json.dumps(summary, ensure_ascii=False)}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
