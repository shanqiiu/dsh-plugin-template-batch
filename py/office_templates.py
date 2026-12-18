# -*- coding: utf-8 -*-
"""Office Excel template specs: field mappings, LLM rules and hard validators.

Selected from ../文件库模板/excel表格模板大全/办公excel表格模板大全 (21,993 Excel
files in the full dump). Only clean .xlsx tabular forms without charts/images/VBA are
included here so openpyxl rendering preserves their layout and formulas.
"""
from __future__ import annotations

import re
from datetime import date, datetime, timedelta

OFFICE_SOURCE_ROOT = "excel表格模板大全/办公excel表格模板大全"
OFFICE_DOMAIN = "企业办公"
DATE_MIN = date(2026, 11, 1)
DATE_MAX = date(2026, 12, 17)

OFFICE_FIELD_LABELS = {
    "company": "公司名称", "sale_date": "日期", "order_no": "单号",
    "customer": "客户名称", "order_remark": "备注", "salesperson": "销售",
    "commercial": "商务", "general_manager": "总经理", "handler": "经手人",
    "product_name": "商品名称", "spec_model": "规格型号", "unit": "单位",
    "quantity": "数量", "unit_price": "单价", "amount": "金额",
    "remark": "备注", "query_start_date": "查询开始日期", "query_end_date": "查询结束日期",
    "query_category": "查询报销类别", "date": "日期", "department": "部门",
    "person": "人员", "category": "报销类别", "audit": "出纳审核", "status": "报销状态",
    "applicant": "申请人", "approver": "负责人", "finance_manager": "财务主管",
    "seq": "序号", "item_name": "采购物品", "spec_code": "规格编号",
    "purchase_date": "采购日期", "purchaser": "采购人",
    "register_date": "登记日期", "contract_no": "合同编号", "contract_name": "合同名称",
    "party_a": "甲方", "party_b": "乙方", "duration": "合同期限",
    "sign_date": "签订时间", "pages": "页数", "attachments": "附件情况",
    "copies": "存档/份数",
    "employee_name": "姓名", "late": "迟到", "early_leave": "早退",
    "absenteeism": "旷工", "personal_leave": "事假", "sick_leave": "病假",
    "maternity_leave": "产假", "fine": "罚款金额（元）",
    "month": "月", "day": "日", "expense_category": "费用类别",
    "summary": "摘要", "manager": "负责人",
}

_NAME_RE = re.compile(r"^[\u4e00-\u9fa5]{2,4}$")
_DATE_RE = re.compile(r"^\d{4}-\d{2}-\d{2}$")
_UNITS = {"个", "件", "箱", "盒", "包", "瓶", "套", "卷", "支", "台", "本", "双", "张"}
_EXPENSE_CATEGORIES = {
    "办公用品", "广告、宣传费", "图书、资料、检索费", "印刷、版面费", "评审、咨询费",
    "水电物管费", "邮寄费", "电话费", "网费", "交通费", "维修费", "租赁费",
    "招待费", "材料费",
}
_EXPENSE_DEPTS = {"采购部", "质量部", "生产部", "技术部", "市场部", "财务部", "行政部", "销售部", "人事部"}
_LEDGER_CATEGORIES = {
    "办公费", "差旅费", "招聘培训费", "福利", "餐饮费", "业务拓展费", "通讯费",
    "交通费", "外加工费", "设备修理费", "会务费", "维修费", "租赁费", "招待费",
    "办公用品", "材料费", "活动费",
}
_LEDGER_DEPTS = {"行政部", "人事部", "财务部", "销售部", "企划部", "生产部", "采购部", "市场部", "技术部"}


def _num(value, label: str) -> float:
    if isinstance(value, bool) or value is None:
        raise ValueError(f"{label} 应为数字，实际 {value!r}")
    try:
        return float(value)
    except (TypeError, ValueError) as exc:
        raise ValueError(f"{label} 应为数字，实际 {value!r}") from exc


def _int(value, label: str) -> int:
    n = _num(value, label)
    if abs(n - round(n)) > 1e-9:
        raise ValueError(f"{label} 应为整数，实际 {value!r}")
    return int(round(n))


def _date(value, label: str) -> date:
    if not isinstance(value, str) or not _DATE_RE.fullmatch(value):
        raise ValueError(f"{label} 应为 YYYY-MM-DD，实际 {value!r}")
    try:
        return datetime.strptime(value, "%Y-%m-%d").date()
    except ValueError as exc:
        raise ValueError(f"{label} 不是合法日期：{value!r}") from exc


def _decimals(value: float, places: int) -> bool:
    return abs(round(value, places) - value) < 1e-6


def _shared(records: list, keys: tuple[str, ...], errors: list[str]):
    for key in keys:
        vals = {repr(r.get(key)) for r in records if isinstance(r, dict)}
        if len(vals) > 1:
            errors.append(f"所有记录共享字段 {key} 必须一致，实际出现 {len(vals)} 种取值")


def _name(value, label: str) -> bool:
    return isinstance(value, str) and bool(_NAME_RE.fullmatch(value.strip()))


# ---------------------------------------------------------------------------
# Validators: signature (spec, records, fields, errors)
# ---------------------------------------------------------------------------

def _validate_sales_order(spec, records, fields, errors):
    _shared(records, ("company", "sale_date", "order_no", "customer", "order_remark",
                      "salesperson", "commercial", "general_manager", "handler"), errors)
    first = records[0]
    for key, label in (("company", "company"), ("customer", "customer"),
                       ("order_remark", "order_remark")):
        if not isinstance(first.get(key), str) or len(first[key].strip()) < 2:
            errors.append(f"记录1: {label} 应为非空中文文本")
    for key in ("salesperson", "commercial", "general_manager", "handler"):
        if not _name(first.get(key), key):
            errors.append(f"记录1: {key} 应为 2~4 个汉字的虚构姓名，实际 {first.get(key)!r}")
    if not isinstance(first.get("order_no"), str) or not re.fullmatch(r"XS2026-\d{4}", first["order_no"]):
        errors.append(f"记录1: order_no 格式应为 XS2026-0001 形式，实际 {first.get('order_no')!r}")
    try:
        d = _date(first.get("sale_date"), "sale_date")
        if not (DATE_MIN <= d <= DATE_MAX):
            errors.append(f"日期应在 {DATE_MIN}~{DATE_MAX}，实际 {first.get('sale_date')}")
    except ValueError as exc:
        errors.append(f"记录1: {exc}")
    names = set()
    for i, rec in enumerate(records):
        name = rec.get("product_name")
        if not isinstance(name, str) or len(name.strip()) < 2:
            errors.append(f"记录{i+1}: product_name 需为商品名称")
        elif name.strip() in names:
            errors.append(f"记录{i+1}: product_name 重复 {name!r}")
        else:
            names.add(name.strip())
        code = rec.get("spec_model")
        if not isinstance(code, str) or len(code.strip()) < 2:
            errors.append(f"记录{i+1}: spec_model 不能为空")
        if rec.get("unit") not in _UNITS:
            errors.append(f"记录{i+1}: unit 不在常用单位列表中，实际 {rec.get('unit')!r}")
        try:
            q = _int(rec.get("quantity"), "quantity")
            p = _num(rec.get("unit_price"), "unit_price")
            a = _num(rec.get("amount"), "amount")
            if not (1 <= q <= 200):
                errors.append(f"记录{i+1}: quantity 应为 1~200，实际 {q}")
            if not (0.5 <= p <= 500):
                errors.append(f"记录{i+1}: unit_price 应为 0.5~500，实际 {p}")
            if not _decimals(p, 2):
                errors.append(f"记录{i+1}: unit_price 最多两位小数，实际 {p}")
            if abs(a - round(q * p, 2)) > 0.011:
                errors.append(f"记录{i+1}: amount {a} != quantity*unit_price {round(q*p, 2)}")
        except ValueError as exc:
            errors.append(f"记录{i+1}: {exc}")
        if not isinstance(rec.get("remark"), str) or not rec["remark"].strip():
            errors.append(f"记录{i+1}: remark 不能为空")


def _validate_expense_detail(spec, records, fields, errors):
    _shared(records, ("query_start_date", "query_end_date", "query_category"), errors)
    first = records[0]
    try:
        qs = _date(first.get("query_start_date"), "query_start_date")
        qe = _date(first.get("query_end_date"), "query_end_date")
        if not (DATE_MIN <= qs <= DATE_MAX and DATE_MIN <= qe <= DATE_MAX):
            errors.append(f"查询日期应在 {DATE_MIN}~{DATE_MAX}")
        if qs > qe:
            errors.append("query_start_date 不能晚于 query_end_date")
    except ValueError as exc:
        errors.append(f"记录1: {exc}")
        qs = qe = None
    if first.get("query_category") not in _EXPENSE_CATEGORIES:
        errors.append(f"record1: query_category 不在报销类别列表，实际 {first.get('query_category')!r}")
    seen_cats, persons = set(), set()
    counts = {"已报销": 0, "未报销": 0, "audit_no": 0}
    for i, rec in enumerate(records):
        try:
            d = _date(rec.get("date"), "date")
            if not (DATE_MIN <= d <= DATE_MAX):
                errors.append(f"记录{i+1}: date 应在 {DATE_MIN}~{DATE_MAX}")
            if qs and qe and not (qs <= d <= qe):
                errors.append(f"记录{i+1}: date 不在查询日期范围内")
        except ValueError as exc:
            errors.append(f"记录{i+1}: {exc}")
        if rec.get("department") not in _EXPENSE_DEPTS:
            errors.append(f"记录{i+1}: department 不在允许列表，实际 {rec.get('department')!r}")
        if not _name(rec.get("person"), "person"):
            errors.append(f"记录{i+1}: person 应为 2~4 个汉字姓名，实际 {rec.get('person')!r}")
        else:
            persons.add(rec["person"])
        cat = rec.get("category")
        if cat not in _EXPENSE_CATEGORIES:
            errors.append(f"记录{i+1}: category 不在报销类别列表，实际 {cat!r}")
        else:
            seen_cats.add(cat)
        try:
            amount = _num(rec.get("amount"), "amount")
            if not (0.01 <= amount <= 5000):
                errors.append(f"记录{i+1}: amount 应在 0.01~5000 之间，实际 {amount}")
            if not _decimals(amount, 2):
                errors.append(f"记录{i+1}: amount 最多两位小数，实际 {amount}")
        except ValueError as exc:
            errors.append(f"记录{i+1}: {exc}")
        audit, status = rec.get("audit"), rec.get("status")
        if audit not in ("是", "否"):
            errors.append(f"记录{i+1}: audit 只能是 是/否，实际 {audit!r}")
        elif audit == "否":
            counts["audit_no"] += 1
        if status not in ("已报销", "未报销"):
            errors.append(f"记录{i+1}: status 只能是 已报销/未报销，实际 {status!r}")
        else:
            counts[status] += 1
        if audit == "否" and status == "已报销":
            errors.append(f"记录{i+1}: 出纳审核为否时不能标记已报销")
    if len(seen_cats) < 8:
        errors.append(f"报销类别覆盖不足：至少 8 种，实际 {len(seen_cats)} 种")
    if counts["已报销"] < 5 or counts["未报销"] < 3 or counts["audit_no"] < 2:
        errors.append(f"场景覆盖不足：已报销 {counts['已报销']}、未报销 {counts['未报销']}、审核否 {counts['audit_no']}")
    if first.get("query_category") in seen_cats:
        n = sum(1 for r in records if r.get("category") == first["query_category"])
        if n < 2:
            errors.append("query_category 应在记录中至少出现 2 次")
    if len(persons) < 5:
        errors.append("人员覆盖不足：至少 5 个不同姓名")


def _validate_purchase(spec, records, fields, errors):
    _shared(records, ("applicant", "approver", "finance_manager"), errors)
    first = records[0]
    for key in ("applicant", "approver", "finance_manager"):
        if not _name(first.get(key), key):
            errors.append(f"记录1: {key} 应为 2~4 个汉字的虚构姓名，实际 {first.get(key)!r}")
    names, codes = set(), set()
    for i, rec in enumerate(records):
        try:
            if _int(rec.get("seq"), "seq") != i + 1:
                errors.append(f"记录{i+1}: seq 应为 {i+1}")
        except ValueError as exc:
            errors.append(f"记录{i+1}: {exc}")
        item = rec.get("item_name")
        if not isinstance(item, str) or len(item.strip()) < 2:
            errors.append(f"记录{i+1}: item_name 不能为空")
        elif item.strip() in names:
            errors.append(f"记录{i+1}: item_name 重复 {item!r}")
        else:
            names.add(item.strip())
        code = rec.get("spec_code")
        if not isinstance(code, str) or not re.fullmatch(r"BG-2026-\d{3}", code):
            errors.append(f"记录{i+1}: spec_code 格式应为 BG-2026-001，实际 {code!r}")
        elif code in codes:
            errors.append(f"记录{i+1}: spec_code 重复 {code!r}")
        else:
            codes.add(code)
        try:
            q = _int(rec.get("quantity"), "quantity")
            p = _num(rec.get("unit_price"), "unit_price")
            if not (1 <= q <= 500):
                errors.append(f"记录{i+1}: quantity 应在 1~500，实际 {q}")
            if not (0.5 <= p <= 5000):
                errors.append(f"记录{i+1}: unit_price 应在 0.5~5000，实际 {p}")
            if not _decimals(p, 2):
                errors.append(f"记录{i+1}: unit_price 最多两位小数，实际 {p}")
        except ValueError as exc:
            errors.append(f"记录{i+1}: {exc}")
        if rec.get("unit") not in _UNITS:
            errors.append(f"记录{i+1}: unit 不在常用单位列表，实际 {rec.get('unit')!r}")
        try:
            d = _date(rec.get("purchase_date"), "purchase_date")
            if not (DATE_MIN <= d <= DATE_MAX):
                errors.append(f"记录{i+1}: purchase_date 应在 {DATE_MIN}~{DATE_MAX}")
        except ValueError as exc:
            errors.append(f"记录{i+1}: {exc}")
        if not _name(rec.get("purchaser"), "purchaser"):
            errors.append(f"记录{i+1}: purchaser 应为 2~4 个汉字姓名，实际 {rec.get('purchaser')!r}")
        if not isinstance(rec.get("remark"), str) or not rec["remark"].strip():
            errors.append(f"记录{i+1}: remark 不能为空")


def _validate_contract(spec, records, fields, errors):
    nos, names = set(), set()
    for i, rec in enumerate(records):
        no = rec.get("contract_no")
        if not isinstance(no, str) or not re.fullmatch(r"HT-2026-\d{3}", no):
            errors.append(f"记录{i+1}: contract_no 格式应为 HT-2026-001，实际 {no!r}")
        elif no in nos:
            errors.append(f"记录{i+1}: contract_no 重复 {no!r}")
        else:
            nos.add(no)
        name = rec.get("contract_name")
        if not isinstance(name, str) or len(name.strip()) < 3:
            errors.append(f"记录{i+1}: contract_name 不能为空且需有意义")
        elif name.strip() in names:
            errors.append(f"记录{i+1}: contract_name 重复 {name!r}")
        else:
            names.add(name.strip())
        for key in ("party_a", "party_b"):
            if not isinstance(rec.get(key), str) or len(rec[key].strip()) < 2:
                errors.append(f"记录{i+1}: {key} 不能为空")
        if rec.get("party_a") == rec.get("party_b"):
            errors.append(f"记录{i+1}: 甲方与乙方不能相同")
        try:
            amount = _num(rec.get("amount"), "amount")
            if not (0.01 <= amount <= 10_000_000):
                errors.append(f"记录{i+1}: amount 应在 0.01~10000000，实际 {amount}")
            if not _decimals(amount, 2):
                errors.append(f"记录{i+1}: amount 最多两位小数，实际 {amount}")
        except ValueError as exc:
            errors.append(f"记录{i+1}: {exc}")
        dur = rec.get("duration")
        m = re.fullmatch(r"(\d+)(个月|年)", dur) if isinstance(dur, str) else None
        if not m:
            errors.append(f"记录{i+1}: duration 格式应为 N个月/N年，实际 {dur!r}")
        else:
            months = int(m.group(1)) * (12 if m.group(2) == "年" else 1)
            if not (1 <= months <= 60):
                errors.append(f"记录{i+1}: 合同期限应在 1~60 个月，实际 {dur!r}")
        try:
            reg = _date(rec.get("register_date"), "register_date")
            sign = _date(rec.get("sign_date"), "sign_date")
            if not (DATE_MIN <= reg <= DATE_MAX):
                errors.append(f"记录{i+1}: register_date 应在 {DATE_MIN}~{DATE_MAX}")
            if not (date(2026, 1, 1) <= sign <= DATE_MAX):
                errors.append(f"记录{i+1}: sign_date 应在 2026-01-01~{DATE_MAX}")
            if sign > reg:
                errors.append(f"记录{i+1}: sign_date 不能晚于 register_date")
        except ValueError as exc:
            errors.append(f"记录{i+1}: {exc}")
        for key, lo, hi in (("pages", 1, 300), ("copies", 1, 6)):
            try:
                n = _int(rec.get(key), key)
                if not (lo <= n <= hi):
                    errors.append(f"记录{i+1}: {key} 应在 {lo}~{hi}，实际 {n}")
            except ValueError as exc:
                errors.append(f"记录{i+1}: {exc}")
        for key in ("attachments", "remark"):
            if not isinstance(rec.get(key), str) or not rec[key].strip():
                errors.append(f"记录{i+1}: {key} 不能为空")


def _validate_attendance(spec, records, fields, errors):
    _shared(records, ("company",), errors)
    if not isinstance(records[0].get("company"), str) or len(records[0]["company"].strip()) < 2:
        errors.append("记录1: company 不能为空")
    names = set()
    zero_fine = positive_fine = 0
    for i, rec in enumerate(records):
        name = rec.get("employee_name")
        if not _name(name, "employee_name"):
            errors.append(f"记录{i+1}: employee_name 应为 2~4 个汉字姓名，实际 {name!r}")
        elif name in names:
            errors.append(f"记录{i+1}: employee_name 重复 {name!r}")
        else:
            names.add(name)
        vals = {}
        for key in ("late", "early_leave", "absenteeism", "personal_leave", "sick_leave"):
            try:
                n = _int(rec.get(key), key)
                if not (0 <= n <= 10):
                    errors.append(f"记录{i+1}: {key} 应在 0~10，实际 {n}")
                vals[key] = n
            except ValueError as exc:
                errors.append(f"记录{i+1}: {exc}")
                vals[key] = 0
        if sum(vals.values()) > 22:
            errors.append(f"记录{i+1}: 迟到/早退/旷工/事假/病假合计不能超过 22 天")
        try:
            mat = _int(rec.get("maternity_leave"), "maternity_leave")
            if mat != 0 and not (98 <= mat <= 158):
                errors.append(f"记录{i+1}: maternity_leave 只能是 0 或 98~158 天，实际 {mat}")
        except ValueError as exc:
            errors.append(f"记录{i+1}: {exc}")
        expected_fine = (vals["late"] * 10 + vals["early_leave"] * 20 + vals["absenteeism"] * 50
                         + vals["personal_leave"] * 30 + vals["sick_leave"] * 20)
        try:
            fine = _num(rec.get("fine"), "fine")
            if not _decimals(fine, 2) or abs(fine - expected_fine) > 0.01:
                errors.append(f"记录{i+1}: fine 应为 {expected_fine}，实际 {fine}")
            if fine == 0:
                zero_fine += 1
            else:
                positive_fine += 1
        except ValueError as exc:
            errors.append(f"记录{i+1}: {exc}")
    if zero_fine < 1 or positive_fine < 3:
        errors.append("场景覆盖不足：至少 1 人无扣款、至少 3 人有扣款")


def _validate_expense_ledger(spec, records, fields, errors):
    cats, depts = set(), set()
    for i, rec in enumerate(records):
        try:
            month = _int(rec.get("month"), "month")
            day = _int(rec.get("day"), "day")
            if not (1 <= month <= 12):
                raise ValueError(f"month 应在 1~12，实际 {month}")
            next_month = date(2026 + (month == 12), 1 if month == 12 else month + 1, 1)
            max_day = (next_month - timedelta(days=1)).day
            if not (1 <= day <= max_day):
                raise ValueError(f"day 应在 1~{max_day}，实际 {day}")
            d = date(2026, month, day)
            if not (date(2026, 1, 1) <= d <= DATE_MAX):
                errors.append(f"记录{i+1}: 日期应在 2026-01-01~{DATE_MAX}，实际 {d}")
        except ValueError as exc:
            errors.append(f"记录{i+1}: {exc}")
        cat = rec.get("expense_category")
        if cat not in _LEDGER_CATEGORIES:
            errors.append(f"记录{i+1}: expense_category 不在允许列表，实际 {cat!r}")
        else:
            cats.add(cat)
        dept = rec.get("department")
        if dept not in _LEDGER_DEPTS:
            errors.append(f"记录{i+1}: department 不在允许列表，实际 {dept!r}")
        else:
            depts.add(dept)
        try:
            amount = _num(rec.get("amount"), "amount")
            if not (0.01 <= amount <= 100_000):
                errors.append(f"记录{i+1}: amount 应在 0.01~100000，实际 {amount}")
            if not _decimals(amount, 2):
                errors.append(f"记录{i+1}: amount 最多两位小数，实际 {amount}")
        except ValueError as exc:
            errors.append(f"记录{i+1}: {exc}")
        if not isinstance(rec.get("summary"), str) or len(rec["summary"].strip()) < 2:
            errors.append(f"记录{i+1}: summary 不能为空且需有意义")
        if not _name(rec.get("manager"), "manager"):
            errors.append(f"记录{i+1}: manager 应为 2~4 个汉字姓名，实际 {rec.get('manager')!r}")
    if len(cats) < 6:
        errors.append(f"费用类别覆盖不足：至少 6 种，实际 {len(cats)} 种")
    if len(depts) < 5:
        errors.append(f"部门覆盖不足：至少 5 个，实际 {len(depts)} 个")


# ---------------------------------------------------------------------------
# Template specs
# ---------------------------------------------------------------------------

OFFICE_TEMPLATES = [
    {
        "category": "办公表格", "slug": "销售单", "title": "销售单（5行明细）",
        "source_root": OFFICE_SOURCE_ROOT,
        "source": "00-2025年更新/01销售单/新建文件夹/销售单1.xlsx",
        "mode": "multi", "filename": "销售单-{order_no}.xlsx", "record_count": 5,
        "domain": OFFICE_DOMAIN,
        "review_focus": "商品名称、规格、单位、数量、单价、金额合计与日期、单号的一致性",
        "field_labels": OFFICE_FIELD_LABELS,
        "field_order": ["company", "sale_date", "order_no", "customer", "order_remark",
                        "salesperson", "commercial", "general_manager", "handler",
                        "seq", "product_name", "spec_model", "unit", "quantity",
                        "unit_price", "amount", "remark"],
        "ledger_extra": ["amount"],
        "validator": _validate_sales_order,
        "data_rules": {
            "field_hints": {
                "company": "中文虚构公司名称（2~20 个汉字），如 恒达商贸有限公司",
                "sale_date": "销售日期，YYYY-MM-DD，2026-11-01~2026-12-17",
                "order_no": "销售单号，格式 XS2026-四位数字（如 XS2026-0101），全单一致",
                "customer": "中文虚构客户单位名称",
                "order_remark": "整单备注，简短中文；可写 现金结算/月结30天 等",
                "salesperson": "销售员姓名（2~4 个汉字）",
                "commercial": "商务人员姓名（2~4 个汉字）",
                "general_manager": "总经理姓名（2~4 个汉字）",
                "handler": "经手人姓名（2~4 个汉字）",
                "seq": "行号 1~5",
                "product_name": "商品名称（2~20 个汉字），5 行不重复",
                "spec_model": "规格型号，如 A4/80g、12支/盒、500ml",
                "unit": "单位，取 个/件/箱/盒/包/瓶/套/卷/支/台/本/双/张",
                "quantity": "整数数量 1~200",
                "unit_price": "单价（元），0.5~500，最多两位小数",
                "amount": "金额（元）= quantity × unit_price，保留两位小数",
                "remark": "行备注，非空，如 常规采购/加急",
            },
            "scenario": "生成 1 张销售单的 5 行商品明细：5 条记录共享同一公司、日期、单号、客户、整单备注及签名人员；商品为常见办公用品或日用百货，5 行名称不重复。",
            "rules": "- 5 条记录的共享字段（company/sale_date/order_no/customer/order_remark/salesperson/commercial/general_manager/handler）必须完全一致。\n"
                     "- sale_date 在 2026-11-01~2026-12-17；order_no 格式 XS2026-四位数字。\n"
                     "- seq 依次为 1~5；unit 取常用单位；quantity 1~200；unit_price 0.5~500 且最多两位小数；amount = quantity × unit_price（保留两位小数）。\n"
                     "- 商品名称和规格要符合实际（如 A4复印纸、中性笔、文件夹等），5 行不重复。",
        },
        "ops": [
            {"op": "cell", "sheet": "Sheet3", "cell": "A1", "value": "{company}销售单"},
            {"op": "cell", "sheet": "Sheet3", "cell": "B2", "value": "{sale_date}"},
            {"op": "cell", "sheet": "Sheet3", "cell": "F2", "value": "{order_no}"},
            {"op": "cell", "sheet": "Sheet3", "cell": "B3", "value": "{customer}"},
            {"op": "cell", "sheet": "Sheet3", "cell": "F3", "value": "{order_remark}"},
            {"op": "cell", "sheet": "Sheet3", "cell": "B11", "value": "{salesperson}"},
            {"op": "cell", "sheet": "Sheet3", "cell": "D11", "value": "{commercial}"},
            {"op": "cell", "sheet": "Sheet3", "cell": "F11", "value": "{general_manager}"},
            {"op": "cell", "sheet": "Sheet3", "cell": "H11", "value": "{handler}"},
        ],
        "row_ops": [
            {"op": "row", "sheet": "Sheet3", "start_row": 5, "columns": {
                "A": "{seq}", "B": "{product_name}", "C": "{spec_model}", "D": "{unit}",
                "E": "{quantity}", "F": "{unit_price}", "G": "=E{sheet_row}*F{sheet_row}",
                "H": "{remark}",
            }},
        ],
    },
    {
        "category": "办公表格", "slug": "费用报销明细表", "title": "费用报销明细表（自动核销）",
        "source_root": OFFICE_SOURCE_ROOT,
        "source": "00-2025年更新/11费用报销明细/费用报销明细表-自动核销1.xlsx",
        "mode": "multi", "filename": "费用报销明细表-{count}笔.xlsx", "record_count": 14,
        "domain": OFFICE_DOMAIN,
        "review_focus": "报销日期、类别、金额、审核与状态的一致性，以及查询区间与查询结果的可解释性",
        "field_labels": OFFICE_FIELD_LABELS,
        "field_order": ["query_start_date", "query_end_date", "query_category",
                        "date", "department", "person", "category", "amount", "audit", "status"],
        "validator": _validate_expense_detail,
        "data_rules": {
            "field_hints": {
                "query_start_date": "查询开始日期，固定 2026-11-01，所有记录一致",
                "query_end_date": "查询结束日期，固定 2026-12-17，所有记录一致",
                "query_category": "查询报销类别，从报销类别列表中选一个，且全部记录中该类至少出现 2 次（建议 办公用品）",
                "date": "报销日期，YYYY-MM-DD，2026-11-01~2026-12-17",
                "department": "部门，取 采购部/质量部/生产部/技术部/市场部/财务部/行政部/销售部/人事部",
                "person": "报销人中文虚构姓名（2~4 个汉字），至少 5 个不同姓名",
                "category": "报销类别，取 办公用品/广告、宣传费/图书、资料、检索费/印刷、版面费/评审、咨询费/水电物管费/邮寄费/电话费/网费/交通费/维修费/租赁费/招待费/材料费",
                "amount": "报销金额（元），0.01~5000，最多两位小数",
                "audit": "出纳审核，只能是 是 或 否",
                "status": "报销状态，只能是 已报销 或 未报销；审核为 否 时必须是 未报销",
            },
            "scenario": "生成 14 条费用报销明细：至少 8 种报销类别、至少 5 个不同报销人；至少 5 条已报销、至少 3 条未报销、至少 2 条出纳审核为否；所有日期都落在查询区间 2026-11-01~2026-12-17 内。",
            "rules": "- query_start_date=2026-11-01、query_end_date=2026-12-17、query_category 全表一致，且 query_category 在记录中至少出现 2 次。\n"
                     "- 所有 date 在查询区间内；department、category、audit、status 使用字段定义列出的值。\n"
                     "- 出纳审核为 否 时，报销状态必须为 未报销。\n"
                     "- amount 0.01~5000（两位小数以内）；报销人姓名 2~4 个汉字且全表至少 5 个不同姓名。",
        },
        "ops": [
            {"op": "cell", "sheet": "Sheet1", "cell": "K4", "value": "{query_start_date}"},
            {"op": "cell", "sheet": "Sheet1", "cell": "K7", "value": "{query_end_date}"},
            {"op": "cell", "sheet": "Sheet1", "cell": "K10", "value": "{query_category}"},
        ],
        "row_ops": [
            {"op": "row", "sheet": "Sheet1", "start_row": 3, "columns": {
                "B": "{date}", "C": "{department}", "D": "{person}", "E": "{category}",
                "F": "{amount}", "G": "{audit}", "H": "{status}",
            }},
        ],
    },
    {
        "category": "办公表格", "slug": "采购明细表", "title": "采购明细表（自动计算）",
        "source_root": OFFICE_SOURCE_ROOT,
        "source": "00-2025年更新/17采购明细表/采购明细表（自动计算）1.xlsx",
        "mode": "multi", "filename": "采购明细表-{count}项.xlsx", "record_count": 14,
        "domain": OFFICE_DOMAIN,
        "review_focus": "采购物品、规格编号、数量、单位、单价、日期与审批人的一致性和业务合理性",
        "field_labels": OFFICE_FIELD_LABELS,
        "field_order": ["applicant", "approver", "finance_manager",
                        "seq", "item_name", "spec_code", "quantity", "unit", "unit_price",
                        "purchase_date", "purchaser", "remark"],
        "validator": _validate_purchase,
        "data_rules": {
            "field_hints": {
                "applicant": "申请人姓名（2~4 个汉字），全表一致",
                "approver": "负责人姓名（2~4 个汉字），全表一致",
                "finance_manager": "财务主管姓名（2~4 个汉字），全表一致",
                "seq": "序号 1~14",
                "item_name": "采购物品名称，2~30 个汉字，14 项不重复",
                "spec_code": "规格编号，格式 BG-2026-001 至 BG-2026-014，不重复",
                "quantity": "采购数量，整数 1~500",
                "unit": "单位，取 个/件/箱/盒/包/瓶/套/卷/支/台/本/双/张",
                "unit_price": "单价（元），0.5~5000，最多两位小数",
                "purchase_date": "采购日期，YYYY-MM-DD，2026-11-01~2026-12-17",
                "purchaser": "采购人姓名（2~4 个汉字）",
                "remark": "备注，非空，如 常规采购/紧急补货/季度备货",
            },
            "scenario": "生成 14 条办公用品或行政物资采购明细：申请人、负责人、财务主管各自全表一致；物品种类自然且不重复；至少 3 个不同采购人；日期分散在 2026-11-01~2026-12-17。",
            "rules": "- applicant、approver、finance_manager 全表一致，均为 2~4 个汉字的虚构姓名。\n"
                     "- seq 依次为 1~14；spec_code 从 BG-2026-001 到 BG-2026-014 依次编号，不重复。\n"
                     "- item_name 不重复且贴合实际（打印纸、文件夹、订书机、硒鼓等）；quantity 1~500；unit 取常用单位；unit_price 0.5~5000。\n"
                     "- purchase_date 在 2026-11-01~2026-12-17；purchaser 姓名 2~4 个汉字；remark 非空。",
        },
        "ops": [
            {"op": "cell", "sheet": "Sheet1", "cell": "A18",
             "value": "申请人：{applicant}    负责人：{approver}    财务主管：{finance_manager}"},
        ],
        "row_ops": [
            {"op": "row", "sheet": "Sheet1", "start_row": 3, "columns": {
                "A": "{seq}", "B": "{item_name}", "C": "{spec_code}", "D": "{quantity}",
                "E": "{unit}", "F": "{unit_price}", "H": "{purchase_date}",
                "I": "{purchaser}", "J": "{remark}",
            }},
        ],
    },
    {
        "category": "办公表格", "slug": "合同管理台账", "title": "合同管理台账",
        "source_root": OFFICE_SOURCE_ROOT,
        "source": "12-档案管理表格/042-合同档案管理表格.xlsx",
        "mode": "multi", "filename": "合同管理台账-{count}份.xlsx", "record_count": 12,
        "domain": OFFICE_DOMAIN,
        "review_focus": "合同编号、当事人、金额、期限、签订与登记日期的业务一致性",
        "field_labels": OFFICE_FIELD_LABELS,
        "field_order": ["register_date", "contract_no", "contract_name", "party_a", "party_b",
                        "amount", "duration", "sign_date", "pages", "attachments", "copies", "remark"],
        "validator": _validate_contract,
        "data_rules": {
            "field_hints": {
                "register_date": "登记日期，YYYY-MM-DD，2026-11-01~2026-12-17",
                "contract_no": "合同编号，格式 HT-2026-001 至 HT-2026-012，不重复",
                "contract_name": "合同名称，中文且不重复，如 办公用品年度采购合同",
                "party_a": "甲方（中文虚构公司/单位名称）",
                "party_b": "乙方（中文虚构公司/个人名称），与甲方不同",
                "amount": "合同金额（元），0.01~10000000，最多两位小数",
                "duration": "合同期限，格式 N个月 或 N年，N 在 1~60 个月之间",
                "sign_date": "签订时间，YYYY-MM-DD，2026-01-01~2026-12-17，且不晚于登记日期",
                "pages": "页数，整数 1~300",
                "attachments": "附件情况，非空描述，如 合同原件、附件齐全 / 仅合同扫描件",
                "copies": "存档/份数，整数 1~6",
                "remark": "备注，非空，如 无 或 已归档",
            },
            "scenario": "生成 12 份企业合同档案记录：合同类型覆盖采购、服务、租赁、劳动合同等至少 3 类；合同编号 HT-2026-001 至 HT-2026-012；签订日期不晚于登记日期；金额、期限合理。",
            "rules": "- contract_no 从 HT-2026-001 到 HT-2026-012 不重复；contract_name 不重复。\n"
                     "- register_date 在 2026-11-01~2026-12-17；sign_date 在 2026-01-01~2026-12-17 且 sign_date <= register_date。\n"
                     "- party_a != party_b；amount 0.01~10000000（两位小数以内）；duration 格式 N个月或N年且 1~60 个月。\n"
                     "- pages 1~300；copies 1~6；attachments、remark 非空。",
        },
        "row_ops": [
            {"op": "row", "sheet": "Sheet1", "start_row": 4, "columns": {
                "A": "{register_date}", "B": "{contract_no}", "C": "{contract_name}",
                "D": "{party_a}", "E": "{party_b}", "F": "{amount}", "G": "{duration}",
                "H": "{sign_date}", "I": "{pages}", "J": "{attachments}",
                "K": "{copies}", "L": "{remark}",
            }},
        ],
    },
    {
        "category": "办公表格", "slug": "员工考勤记录表", "title": "员工考勤记录表",
        "source_root": OFFICE_SOURCE_ROOT,
        "source": "03-公司日常管理表格/064-考勤记录表.xlsx",
        "mode": "multi", "filename": "员工考勤记录表-{count}人.xlsx", "record_count": 9,
        "domain": OFFICE_DOMAIN,
        "review_focus": "员工姓名、迟到早退旷工请假天数与罚款金额的计算一致性和合理性",
        "field_labels": OFFICE_FIELD_LABELS,
        "field_order": ["company", "employee_name", "late", "early_leave", "absenteeism",
                        "personal_leave", "sick_leave", "maternity_leave", "fine"],
        "validator": _validate_attendance,
        "data_rules": {
            "field_hints": {
                "company": "公司名称（中文虚构公司，全表一致）",
                "employee_name": "员工姓名（2~4 个汉字），9 人不重复",
                "late": "迟到次数，整数 0~10",
                "early_leave": "早退次数，整数 0~10",
                "absenteeism": "旷工天数，整数 0~10",
                "personal_leave": "事假天数，整数 0~10",
                "sick_leave": "病假天数，整数 0~10",
                "maternity_leave": "产假天数，只能填 0 或 98~158 的整数",
                "fine": "罚款金额（元）= 迟到×10 + 早退×20 + 旷工×50 + 事假×30 + 病假×20（产假不计）",
            },
            "scenario": "生成 9 名员工的月度考勤记录：至少 1 人所有缺勤次数为 0（罚款 0 元），至少 3 人有罚款；迟到/早退/旷工/事假/病假合计每人不超过 22 天；至多 1 人有产假。",
            "rules": "- company 全表一致；employee_name 为 2~4 个汉字且 9 人不重复。\n"
                     "- late/early_leave/absenteeism/personal_leave/sick_leave 均为 0~10 的整数，五项合计每人 <= 22。\n"
                     "- maternity_leave 只能为 0 或 98~158 的整数，且全表至多 1 人非 0。\n"
                     "- fine 必须精确等于 迟到×10 + 早退×20 + 旷工×50 + 事假×30 + 病假×20。",
        },
        "ops": [
            {"op": "cell", "sheet": "Sheet1", "cell": "A1", "value": "{company}考勤记录"},
        ],
        "row_ops": [
            {"op": "row", "sheet": "Sheet1", "start_row": 3, "columns": {
                "A": "{employee_name}", "B": "{late}", "C": "{early_leave}",
                "D": "{absenteeism}", "E": "{personal_leave}", "F": "{sick_leave}",
                "G": "{maternity_leave}", "H": "{fine}",
            }},
        ],
    },
    {
        "category": "办公表格", "slug": "企业费用支出记录表", "title": "企业费用支出记录表（2026年）",
        "source_root": OFFICE_SOURCE_ROOT,
        "source": "04-财务管理表格/2 普通表格1/企业费用支出记录表.xlsx",
        "mode": "multi", "filename": "企业费用支出记录表-{count}笔.xlsx", "record_count": 46,
        "domain": OFFICE_DOMAIN,
        "review_focus": "月份日期合法性、费用类别与产生部门匹配度、金额与摘要的业务合理性",
        "field_labels": OFFICE_FIELD_LABELS,
        "field_order": ["seq", "month", "day", "expense_category", "department",
                        "amount", "summary", "manager"],
        "validator": _validate_expense_ledger,
        "data_rules": {
            "field_hints": {
                "seq": "序号 1~46（表格中显示为 001~046）",
                "month": "费用发生月份，整数 1~12；日期需在 2026-01-01~2026-12-17 内",
                "day": "费用发生日，整数，需符合当月天数；12 月日期不超过 17 日",
                "expense_category": "费用类别，取 办公费/差旅费/招聘培训费/福利/餐饮费/业务拓展费/通讯费/交通费/外加工费/设备修理费/会务费/维修费/租赁费/招待费/办公用品/材料费/活动费",
                "department": "产生部门，取 行政部/人事部/财务部/销售部/企划部/生产部/采购部/市场部/技术部",
                "amount": "支出金额（元），0.01~100000，最多两位小数",
                "summary": "摘要，2~30 个汉字，说明具体用途（如 采购打印纸、客户来访餐费）",
                "manager": "负责人姓名（2~4 个汉字）",
            },
            "scenario": "生成 46 条企业费用支出记录：日期覆盖 2026 年 1 月至 12 月 17 日且按时间大致递增；至少 6 种费用类别、至少 5 个部门；摘要贴合费用类别；负责人为中文姓名。",
            "rules": "- seq 依次为 1~46；month 1~12，day 必须为当月合法日期，完整日期在 2026-01-01~2026-12-17 内。\n"
                     "- expense_category 与 department 使用字段定义中的取值；全表至少 6 种费用类别、至少 5 个部门。\n"
                     "- amount 0.01~100000，最多两位小数；summary 2~30 个汉字且与费用类别相关；manager 为 2~4 个汉字姓名。\n"
                     "- 日期按时间大致升序排列，避免同一日期大量重复。",
        },
        "ops": [
            {"op": "cell", "sheet": "费用支出记录表", "cell": "A1",
             "value": "费 用 支 出 记 录 表/（2026年）"},
        ],
        "row_ops": [
            {"op": "row", "sheet": "费用支出记录表", "start_row": 3, "columns": {
                "A": "{seq:03d}", "B": "{month}", "C": "{day}", "D": "{expense_category}",
                "E": "{department}", "F": "{amount}", "G": "{summary}", "H": "{manager}",
            }},
        ],
    },
]
