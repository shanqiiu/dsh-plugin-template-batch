# -*- coding: utf-8 -*-
"""Office Excel template specs, batch 2.

Covers selected clean forms from:
  02-人事行政表格
  04-财务管理表格
  07-会议管理表格
  12-档案管理表格
  13-各种通知书单

All templates are plain .xlsx without charts/images/VBA/external links.
"""
from __future__ import annotations

import re
from datetime import date, datetime, timedelta

from office_templates import (
    DATE_MAX,
    DATE_MIN,
    OFFICE_DOMAIN,
    OFFICE_FIELD_LABELS,
    OFFICE_SOURCE_ROOT,
    _date,
    _decimals,
    _int,
    _name,
    _num,
    _shared,
)

BATCH2_FIELD_LABELS = {
    **OFFICE_FIELD_LABELS,
    "item_name": "物品名称",
    "quantity": "数量",
    "unit_price": "单价",
    "amount": "金额",
    "seq": "序号",
    "department": "部门",
    "date": "日期",
    "borrow_date": "借用日期",
    "borrower": "姓名",
    "document": "文件",
    "unit": "单位",
    "return_date": "预计归还日期",
    "completed": "是否完成",
    "remark": "备注",
    "host_unit": "接待单位",
    "people_count": "人数",
    "reason": "接待原因",
    "query_start": "开始日期",
    "query_end": "结束日期",
    "bank": "银行名称",
    "account_no": "账号",
    "purpose": "用途",
    "handler": "经办人",
    "activity_name": "活动名称",
    "content": "内容·预算",
    "organizer": "承办人",
    "contact": "联络",
    "topic": "会议主题",
    "meeting_time": "会议时间",
    "location": "地点",
    "host": "会议主持",
    "recorder": "记录人",
    "attendees": "出席人员",
    "absentees": "缺席人员",
    "emp_no": "编号",
    "name": "姓名",
    "gender": "性别",
    "birth_date": "出生年月",
    "education": "学历",
    "sign_date": "签约起始日",
    "phone": "联系电话",
    "visitor_name": "来访者姓名",
    "visit_time": "来访时间",
    "notice_date": "通知日期",
    "employee_name": "处罚姓名",
    "position": "岗位",
    "economic_penalty": "经济处罚",
    "admin_penalty": "行政处罚",
    "leader_opinion": "领导意见",
    "signature": "被处罚人签字",
    "order_no": "单号",
    "transfer_date": "日期",
    "spec": "规格",
    "from_place": "原存放地",
    "to_place": "调拨目的地",
}

_DEPTS = {
    "行政部", "人事部", "财务部", "销售部", "技术部", "企划部", "市场部",
    "生产部", "采购部", "经营部", "法务部", "后勤部", "工程部", "质量部",
}
_UNITS = {"个", "件", "箱", "盒", "包", "瓶", "套", "卷", "支", "台", "本", "双", "张", "册", "份"}
_EDUCATIONS = {"高中", "大专", "本科", "硕士"}
_BANKS = {"建设银行", "工商银行", "交通银行", "农业银行", "中国银行", "招商银行", "浦发银行"}
_PURPOSES = {"转账", "采购", "发工资", "房屋租金", "水电费", "押金", "备用金", "报销", "培训费"}
_BORROW_DEPTS = {"经营部", "法务部", "财务部", "人事部", "行政部", "技术部", "市场部", "采购部", "生产部"}
_VISIT_PURPOSES = {"面试", "业务洽谈", "送货", "设备维修", "参观交流", "会议", "其他"}
_VISIT_DEPTS = {"HR", "行政部", "技术部", "销售部", "财务部", "市场部", "采购部", "生产部"}
_CALENDAR_UNITS = {"总务部", "人事部", "行政部", "财务部", "销售部", "企划部", "市场部", "生产部", "技术部"}
_EMPLOYEE_DEPTS = {"编辑", "工程", "策划", "财务", "后勤", "人事", "行政", "市场", "销售", "采购", "技术"}
_ADMIN_PATTERN = re.compile(
    r"^通报批评 [□■]  警告 [□■]  记过 [□■]  记大过 [□■]  辞退 [□■]$")


def _parse_iso_dt(value, label, fmt="%Y-%m-%d %H:%M"):
    if not isinstance(value, str):
        raise ValueError(f"{label} 应为 {fmt} 文本，实际 {value!r}")
    try:
        return datetime.strptime(value, fmt)
    except ValueError as exc:
        raise ValueError(f"{label} 格式应为 {fmt}，实际 {value!r}") from exc


def _age_on(birth: date, on: date) -> int:
    return on.year - birth.year - ((on.month, on.day) < (birth.month, birth.day))


# ---------------------------------------------------------------------------
# Validators
# ---------------------------------------------------------------------------

def _validate_office_supplies(spec, records, fields, errors):
    _shared(records, ("department", "date"), errors)
    first = records[0]
    if first.get("department") not in _DEPTS:
        errors.append(f"记录1: department 不在允许列表，实际 {first.get('department')!r}")
    try:
        d = _date(first.get("date"), "date")
        if not (DATE_MIN <= d <= DATE_MAX):
            errors.append(f"记录1: date 应在 {DATE_MIN}~{DATE_MAX}")
    except ValueError as exc:
        errors.append(f"记录1: {exc}")
    names = set()
    for i, rec in enumerate(records):
        item = rec.get("item_name")
        if not isinstance(item, str) or len(item.strip()) < 2:
            errors.append(f"记录{i+1}: item_name 不能为空且需有意义")
        elif item.strip() in names:
            errors.append(f"记录{i+1}: item_name 重复 {item!r}")
        else:
            names.add(item.strip())
        try:
            q = _int(rec.get("quantity"), "quantity")
            p = _num(rec.get("unit_price"), "unit_price")
            a = _num(rec.get("amount"), "amount")
            if not (1 <= q <= 100):
                errors.append(f"记录{i+1}: quantity 应在 1~100，实际 {q}")
            if not (0.5 <= p <= 2000):
                errors.append(f"记录{i+1}: unit_price 应在 0.5~2000，实际 {p}")
            if not _decimals(p, 2):
                errors.append(f"记录{i+1}: unit_price 最多两位小数，实际 {p}")
            if abs(a - round(q * p, 2)) > 0.011:
                errors.append(f"记录{i+1}: amount {a} != quantity*unit_price {round(q*p, 2)}")
        except ValueError as exc:
            errors.append(f"记录{i+1}: {exc}")


def _validate_document_borrow(spec, records, fields, errors):
    names = set()
    statuses = {"是": 0, "否": 0}
    for i, rec in enumerate(records):
        try:
            if _int(rec.get("seq"), "seq") != i + 1:
                errors.append(f"记录{i+1}: seq 应为 {i+1}")
        except ValueError as exc:
            errors.append(f"记录{i+1}: {exc}")
        try:
            b = _date(rec.get("borrow_date"), "borrow_date")
            r = _date(rec.get("return_date"), "return_date")
            if not (DATE_MIN <= b <= DATE_MAX):
                errors.append(f"记录{i+1}: borrow_date 应在 {DATE_MIN}~{DATE_MAX}")
            if r < b:
                errors.append(f"记录{i+1}: return_date 不能早于 borrow_date")
            if r > b + timedelta(days=60):
                errors.append(f"记录{i+1}: return_date 距借用日期不应超过 60 天")
        except ValueError as exc:
            errors.append(f"记录{i+1}: {exc}")
        if rec.get("department") not in _BORROW_DEPTS:
            errors.append(f"记录{i+1}: department 不在允许列表，实际 {rec.get('department')!r}")
        if not _name(rec.get("borrower"), "borrower"):
            errors.append(f"记录{i+1}: borrower 应为 2~4 个汉字姓名，实际 {rec.get('borrower')!r}")
        else:
            names.add(rec["borrower"])
        doc = rec.get("document")
        if not isinstance(doc, str) or len(doc.strip()) < 2:
            errors.append(f"记录{i+1}: document 不能为空")
        if rec.get("unit") not in _UNITS:
            errors.append(f"记录{i+1}: unit 不在常用单位列表，实际 {rec.get('unit')!r}")
        try:
            q = _int(rec.get("quantity"), "quantity")
            if not (1 <= q <= 20):
                errors.append(f"记录{i+1}: quantity 应在 1~20，实际 {q}")
        except ValueError as exc:
            errors.append(f"记录{i+1}: {exc}")
        status = rec.get("completed")
        if status not in ("是", "否"):
            errors.append(f"记录{i+1}: completed 只能是 是/否，实际 {status!r}")
        else:
            statuses[status] += 1
        if not isinstance(rec.get("remark"), str) or not rec["remark"].strip():
            errors.append(f"记录{i+1}: remark 不能为空")
    if len(names) < 8:
        errors.append(f"借用人覆盖不足：至少 8 个不同姓名，实际 {len(names)} 个")
    if statuses["是"] < 1 or statuses["否"] < 1:
        errors.append(f"场景覆盖不足：已归还 {statuses['是']}、未归还 {statuses['否']}")


def _validate_reception(spec, records, fields, errors):
    _shared(records, ("query_start", "query_end"), errors)
    first = records[0]
    try:
        qs = _date(first.get("query_start"), "query_start")
        qe = _date(first.get("query_end"), "query_end")
        if not (DATE_MIN <= qs <= DATE_MAX and DATE_MIN <= qe <= DATE_MAX):
            errors.append(f"查询日期应在 {DATE_MIN}~{DATE_MAX}")
        if qs > qe:
            errors.append("query_start 不能晚于 query_end")
    except ValueError as exc:
        errors.append(f"记录1: {exc}")
        qs = qe = None
    host_units = set()
    for i, rec in enumerate(records):
        try:
            if _int(rec.get("seq"), "seq") != i + 1:
                errors.append(f"记录{i+1}: seq 应为 {i+1}")
        except ValueError as exc:
            errors.append(f"记录{i+1}: {exc}")
        try:
            d = _date(rec.get("date"), "date")
            if qs and qe and not (qs <= d <= qe):
                errors.append(f"记录{i+1}: date 不在查询日期范围内")
        except ValueError as exc:
            errors.append(f"记录{i+1}: {exc}")
        unit = rec.get("host_unit")
        if not isinstance(unit, str) or len(unit.strip()) < 2:
            errors.append(f"记录{i+1}: host_unit 不能为空")
        else:
            host_units.add(unit.strip())
        try:
            p = _int(rec.get("people_count"), "people_count")
            if not (1 <= p <= 20):
                errors.append(f"记录{i+1}: people_count 应在 1~20，实际 {p}")
        except ValueError as exc:
            errors.append(f"记录{i+1}: {exc}")
        if not isinstance(rec.get("reason"), str) or len(rec["reason"].strip()) < 2:
            errors.append(f"记录{i+1}: reason 不能为空")
        try:
            a = _num(rec.get("amount"), "amount")
            if not (100 <= a <= 20000):
                errors.append(f"记录{i+1}: amount 应在 100~20000，实际 {a}")
            if not _decimals(a, 2):
                errors.append(f"记录{i+1}: amount 最多两位小数，实际 {a}")
        except ValueError as exc:
            errors.append(f"记录{i+1}: {exc}")
        if not isinstance(rec.get("remark"), str) or not rec["remark"].strip():
            errors.append(f"记录{i+1}: remark 不能为空")
    if len(host_units) < 10:
        errors.append(f"接待单位覆盖不足：至少 10 个不同单位，实际 {len(host_units)} 个")


def _validate_cash_withdrawal(spec, records, fields, errors):
    handlers = set()
    for i, rec in enumerate(records):
        try:
            if _int(rec.get("seq"), "seq") != i + 1:
                errors.append(f"记录{i+1}: seq 应为 {i+1}")
        except ValueError as exc:
            errors.append(f"记录{i+1}: {exc}")
        try:
            d = _date(rec.get("date"), "date")
            if not (DATE_MIN <= d <= DATE_MAX):
                errors.append(f"记录{i+1}: date 应在 {DATE_MIN}~{DATE_MAX}")
        except ValueError as exc:
            errors.append(f"记录{i+1}: {exc}")
        if rec.get("bank") not in _BANKS:
            errors.append(f"记录{i+1}: bank 不在允许列表，实际 {rec.get('bank')!r}")
        acct = rec.get("account_no")
        if not isinstance(acct, str) or not re.fullmatch(r"\d{4} \*{4} \*{4} \d{4}", acct):
            errors.append(f"记录{i+1}: account_no 格式应为 6222 **** **** 1234，实际 {acct!r}")
        if rec.get("purpose") not in _PURPOSES:
            errors.append(f"记录{i+1}: purpose 不在允许列表，实际 {rec.get('purpose')!r}")
        try:
            a = _num(rec.get("amount"), "amount")
            if not (500 <= a <= 100000):
                errors.append(f"记录{i+1}: amount 应在 500~100000，实际 {a}")
            if not _decimals(a, 2):
                errors.append(f"记录{i+1}: amount 最多两位小数，实际 {a}")
        except ValueError as exc:
            errors.append(f"记录{i+1}: {exc}")
        if _name(rec.get("handler"), "handler"):
            handlers.add(rec["handler"])
        else:
            errors.append(f"记录{i+1}: handler 应为 2~4 个汉字姓名，实际 {rec.get('handler')!r}")
        if not isinstance(rec.get("remark"), str) or not rec["remark"].strip():
            errors.append(f"记录{i+1}: remark 不能为空")
    if len(handlers) < 2:
        errors.append("经办人至少需要 2 个不同姓名")


def _validate_annual_calendar(spec, records, fields, errors):
    names, prev = set(), None
    for i, rec in enumerate(records):
        name = rec.get("activity_name")
        if not isinstance(name, str) or len(name.strip()) < 2:
            errors.append(f"记录{i+1}: activity_name 不能为空")
        elif name.strip() in names:
            errors.append(f"记录{i+1}: activity_name 重复 {name!r}")
        else:
            names.add(name.strip())
        try:
            d = _date(rec.get("date"), "date")
            if not (date(2026, 1, 1) <= d <= DATE_MAX):
                errors.append(f"记录{i+1}: date 应在 2026-01-01~{DATE_MAX}")
            if prev and d < prev:
                errors.append(f"记录{i+1}: 日期需按升序排列")
            prev = d
        except ValueError as exc:
            errors.append(f"记录{i+1}: {exc}")
        if not isinstance(rec.get("content"), str) or len(rec["content"].strip()) < 6:
            errors.append(f"记录{i+1}: content 需说明活动内容与预算")
        if rec.get("unit") not in _CALENDAR_UNITS:
            errors.append(f"记录{i+1}: unit 不在允许列表，实际 {rec.get('unit')!r}")
        if not _name(rec.get("organizer"), "organizer"):
            errors.append(f"记录{i+1}: organizer 应为 2~4 个汉字姓名，实际 {rec.get('organizer')!r}")
        contact = rec.get("contact")
        if not isinstance(contact, str) or not re.fullmatch(r"(分机 \d{3,4})|(1[3-9]\d{9})", contact):
            errors.append(f"记录{i+1}: contact 应为 分机 123 或 11 位手机号，实际 {contact!r}")


def _validate_meeting_minutes(spec, records, fields, errors):
    topics = set()
    for i, rec in enumerate(records):
        topic = rec.get("topic")
        if not isinstance(topic, str) or len(topic.strip()) < 3:
            errors.append(f"记录{i+1}: topic 不能为空且需有意义")
        elif re.search(r'[\\/:*?"<>|]', topic):
            errors.append(f"记录{i+1}: topic 不能包含文件名非法字符")
        elif topic.strip() in topics:
            errors.append(f"记录{i+1}: topic 重复 {topic!r}")
        else:
            topics.add(topic.strip())
        try:
            dt = _parse_iso_dt(rec.get("meeting_time"), "meeting_time")
            d = dt.date()
            if not (DATE_MIN <= d <= DATE_MAX):
                errors.append(f"记录{i+1}: meeting_time 日期应在 {DATE_MIN}~{DATE_MAX}")
            if not (8 <= dt.hour <= 18):
                errors.append(f"记录{i+1}: meeting_time 时间应在 08:00~18:59")
        except ValueError as exc:
            errors.append(f"记录{i+1}: {exc}")
        for key in ("location", "host", "recorder", "attendees", "absentees", "content"):
            if not isinstance(rec.get(key), str) or not rec[key].strip():
                errors.append(f"记录{i+1}: {key} 不能为空")
        for key in ("host", "recorder"):
            if not _name(rec.get(key), key):
                errors.append(f"记录{i+1}: {key} 应为 2~4 个汉字姓名，实际 {rec.get(key)!r}")
        if rec.get("host") == rec.get("recorder"):
            errors.append(f"记录{i+1}: host 与 recorder 不能相同")
        if isinstance(rec.get("attendees"), str) and len(rec["attendees"].strip()) < 4:
            errors.append(f"记录{i+1}: attendees 需列出至少 2 名参会人员")
        if isinstance(rec.get("content"), str) and len(rec["content"].strip()) < 10:
            errors.append(f"记录{i+1}: content 内容过短")


def _validate_employee_files(spec, records, fields, errors):
    names, phones = set(), set()
    genders = {"男": 0, "女": 0}
    edus = set()
    check_date = date(2026, 12, 17)
    for i, rec in enumerate(records):
        expected_no = f"{i + 1:03d}"
        if rec.get("emp_no") != expected_no:
            errors.append(f"记录{i+1}: emp_no 应为 {expected_no}，实际 {rec.get('emp_no')!r}")
        name = rec.get("name")
        if not _name(name, "name"):
            errors.append(f"记录{i+1}: name 应为 2~4 个汉字姓名，实际 {name!r}")
        elif name in names:
            errors.append(f"记录{i+1}: name 重复 {name!r}")
        else:
            names.add(name)
        gender = rec.get("gender")
        if gender not in ("男", "女"):
            errors.append(f"记录{i+1}: gender 只能是 男/女")
        else:
            genders[gender] += 1
        try:
            b = _date(rec.get("birth_date"), "birth_date")
            s = _date(rec.get("sign_date"), "sign_date")
            if not (date(1970, 1, 1) <= b <= date(2004, 12, 31)):
                errors.append(f"记录{i+1}: birth_date 应在 1970-01-01~2004-12-31")
            if not (date(2000, 1, 1) <= s <= DATE_MAX):
                errors.append(f"记录{i+1}: sign_date 应在 2000-01-01~{DATE_MAX}")
            age = _age_on(b, check_date)
            if not (22 <= age <= 55):
                errors.append(f"记录{i+1}: 按 2026-12-17 计算年龄应在 22~55，实际 {age}")
            if s < b or _age_on(b, s) < 18:
                errors.append(f"记录{i+1}: 签约日期不能早于成年或出生日期")
        except ValueError as exc:
            errors.append(f"记录{i+1}: {exc}")
        if rec.get("education") not in _EDUCATIONS:
            errors.append(f"记录{i+1}: education 不在允许列表，实际 {rec.get('education')!r}")
        else:
            edus.add(rec["education"])
        if rec.get("department") not in _EMPLOYEE_DEPTS:
            errors.append(f"记录{i+1}: department 不在允许列表，实际 {rec.get('department')!r}")
        phone = rec.get("phone")
        if not isinstance(phone, str) or not re.fullmatch(r"1[3-9]\d{9}", phone):
            errors.append(f"记录{i+1}: phone 应为 11 位手机号，实际 {phone!r}")
        elif phone in phones:
            errors.append(f"记录{i+1}: phone 重复 {phone!r}")
        else:
            phones.add(phone)
    if genders["男"] < 5 or genders["女"] < 5:
        errors.append(f"性别分布不足：男 {genders['男']}、女 {genders['女']}，各至少 5 人")
    if len(edus) < 3:
        errors.append(f"学历覆盖不足：至少 3 种，实际 {len(edus)} 种")


def _validate_visitor_log(spec, records, fields, errors):
    names, purposes, depts = set(), set(), set()
    prev = None
    start_dt = datetime(2026, 11, 1, 8, 0)
    end_dt = datetime(2026, 12, 17, 18, 0)
    for i, rec in enumerate(records):
        try:
            if _int(rec.get("seq"), "seq") != i + 1:
                errors.append(f"记录{i+1}: seq 应为 {i+1}")
        except ValueError as exc:
            errors.append(f"记录{i+1}: {exc}")
        name = rec.get("visitor_name")
        if not _name(name, "visitor_name"):
            errors.append(f"记录{i+1}: visitor_name 应为 2~4 个汉字姓名，实际 {name!r}")
        else:
            names.add(name)
        if rec.get("gender") not in ("男", "女"):
            errors.append(f"记录{i+1}: gender 只能是 男/女")
        purpose = rec.get("purpose")
        if purpose not in _VISIT_PURPOSES:
            errors.append(f"记录{i+1}: purpose 不在允许列表，实际 {purpose!r}")
        else:
            purposes.add(purpose)
        if not _name(rec.get("host"), "host"):
            errors.append(f"记录{i+1}: host 应为 2~4 个汉字姓名，实际 {rec.get('host')!r}")
        dept = rec.get("department")
        if dept not in _VISIT_DEPTS:
            errors.append(f"记录{i+1}: department 不在允许列表，实际 {dept!r}")
        else:
            depts.add(dept)
        try:
            dt = _parse_iso_dt(rec.get("visit_time"), "visit_time")
            if not (start_dt <= dt <= end_dt):
                errors.append(f"记录{i+1}: visit_time 应在 2026-11-01 08:00~2026-12-17 18:00")
            if prev and dt < prev:
                errors.append(f"记录{i+1}: visit_time 需按时间升序排列")
            prev = dt
        except ValueError as exc:
            errors.append(f"记录{i+1}: {exc}")
        if not isinstance(rec.get("remark"), str) or not rec["remark"].strip():
            errors.append(f"记录{i+1}: remark 不能为空")
    if len(names) < 15:
        errors.append(f"来访者覆盖不足：至少 15 个不同姓名，实际 {len(names)} 个")
    if len(purposes) < 4:
        errors.append(f"来访目的覆盖不足：至少 4 种，实际 {len(purposes)} 种")
    if len(depts) < 5:
        errors.append(f"接待部门覆盖不足：至少 5 个，实际 {len(depts)} 个")


def _validate_penalty_notice(spec, records, fields, errors):
    names = set()
    for i, rec in enumerate(records):
        try:
            d = _date(rec.get("notice_date"), "notice_date")
            if not (DATE_MIN <= d <= DATE_MAX):
                errors.append(f"记录{i+1}: notice_date 应在 {DATE_MIN}~{DATE_MAX}")
        except ValueError as exc:
            errors.append(f"记录{i+1}: {exc}")
        if not _name(rec.get("employee_name"), "employee_name"):
            errors.append(f"记录{i+1}: employee_name 应为 2~4 个汉字姓名，实际 {rec.get('employee_name')!r}")
        elif rec["employee_name"] in names:
            errors.append(f"记录{i+1}: employee_name 重复 {rec['employee_name']!r}")
        else:
            names.add(rec["employee_name"])
        if rec.get("department") not in _DEPTS:
            errors.append(f"记录{i+1}: department 不在允许列表，实际 {rec.get('department')!r}")
        if not isinstance(rec.get("position"), str) or not rec["position"].strip():
            errors.append(f"记录{i+1}: position 不能为空")
        if not isinstance(rec.get("reason"), str) or len(rec["reason"].strip()) < 6:
            errors.append(f"记录{i+1}: reason 需具体描述处罚事由")
        eco = rec.get("economic_penalty")
        if not isinstance(eco, str) or not re.search(r"罚款\s*\d+\s*元", eco) or not re.search(r"罚扣工资\s*\d+\s*元", eco):
            errors.append(f"记录{i+1}: economic_penalty 需包含“罚款 X 元”和“罚扣工资 Y 元”")
        admin = rec.get("admin_penalty")
        if not isinstance(admin, str) or not _ADMIN_PATTERN.fullmatch(admin):
            errors.append(f"记录{i+1}: admin_penalty 格式应为“通报批评 □  警告 ■  记过 □  记大过 □  辞退 □”")
        elif admin.count("■") != 1:
            errors.append(f"记录{i+1}: admin_penalty 必须且只能勾选一项（一个 ■）")
        if not isinstance(rec.get("leader_opinion"), str) or len(rec["leader_opinion"].strip()) < 2:
            errors.append(f"记录{i+1}: leader_opinion 不能为空")
        if not _name(rec.get("signature"), "signature"):
            errors.append(f"记录{i+1}: signature 应为 2~4 个汉字姓名，实际 {rec.get('signature')!r}")


def _validate_transfer_notice(spec, records, fields, errors):
    _shared(records, ("order_no", "transfer_date"), errors)
    first = records[0]
    if not isinstance(first.get("order_no"), str) or not re.fullmatch(r"DB2026-\d{4}", first["order_no"]):
        errors.append(f"记录1: order_no 格式应为 DB2026-0001，实际 {first.get('order_no')!r}")
    try:
        d = _date(first.get("transfer_date"), "transfer_date")
        if not (DATE_MIN <= d <= DATE_MAX):
            errors.append(f"记录1: transfer_date 应在 {DATE_MIN}~{DATE_MAX}")
    except ValueError as exc:
        errors.append(f"记录1: {exc}")
    names = set()
    for i, rec in enumerate(records):
        item = rec.get("item_name")
        if not isinstance(item, str) or len(item.strip()) < 2:
            errors.append(f"记录{i+1}: item_name 不能为空")
        elif item.strip() in names:
            errors.append(f"记录{i+1}: item_name 重复 {item!r}")
        else:
            names.add(item.strip())
        if not isinstance(rec.get("spec"), str) or len(rec["spec"].strip()) < 1:
            errors.append(f"记录{i+1}: spec 不能为空")
        try:
            p = _num(rec.get("unit_price"), "unit_price")
            q = _int(rec.get("quantity"), "quantity")
            a = _num(rec.get("amount"), "amount")
            if not (0.5 <= p <= 5000):
                errors.append(f"记录{i+1}: unit_price 应在 0.5~5000，实际 {p}")
            if not _decimals(p, 2):
                errors.append(f"记录{i+1}: unit_price 最多两位小数，实际 {p}")
            if not (1 <= q <= 200):
                errors.append(f"记录{i+1}: quantity 应在 1~200，实际 {q}")
            if abs(a - round(q * p, 2)) > 0.011:
                errors.append(f"记录{i+1}: amount {a} != quantity*unit_price {round(q*p, 2)}")
        except ValueError as exc:
            errors.append(f"记录{i+1}: {exc}")
        for key in ("from_place", "to_place", "remark"):
            if not isinstance(rec.get(key), str) or not rec[key].strip():
                errors.append(f"记录{i+1}: {key} 不能为空")
        if rec.get("from_place") == rec.get("to_place"):
            errors.append(f"记录{i+1}: from_place 与 to_place 不能相同")


# ---------------------------------------------------------------------------
# Template specs
# ---------------------------------------------------------------------------

BATCH2_TEMPLATES = [
    {
        "category": "办公表格", "slug": "办公用品领取登记表", "title": "办公用品领取登记表",
        "source_root": OFFICE_SOURCE_ROOT,
        "source": "02-人事行政表格/299-办公用品领取登记表.xlsx",
        "mode": "multi", "filename": "办公用品领取登记表-{count}项.xlsx", "record_count": 7,
        "domain": OFFICE_DOMAIN,
        "review_focus": "领用部门、日期、物品名称、数量、单价与金额计算的合理性和一致性",
        "field_labels": BATCH2_FIELD_LABELS,
        "field_order": ["department", "date", "item_name", "quantity", "unit_price", "amount"],
        "ledger_extra": ["amount"],
        "validator": _validate_office_supplies,
        "data_rules": {
            "field_hints": {
                "department": "领用部门，取 行政部/人事部/财务部/销售部/技术部/企划部/市场部/生产部/采购部",
                "date": "领用日期，YYYY-MM-DD，2026-11-01~2026-12-17",
                "item_name": "办公用品名称（2~20 个汉字），7 项不重复，如 A4复印纸、中性笔",
                "quantity": "领用数量，整数 1~100",
                "unit_price": "单价（元），0.5~2000，最多两位小数",
                "amount": "金额（元）= quantity × unit_price，保留两位小数",
            },
            "scenario": "生成 7 项办公用品领取记录：同一部门同一天领取 7 种不同办公用品，数量和单价符合实际，金额等于数量×单价。",
            "rules": "- department、date 全表一致；department 使用字段定义所列值；date 在 2026-11-01~2026-12-17。\n"
                     "- item_name 7 项不重复且为常见办公用品；quantity 1~100；unit_price 0.5~2000（最多两位小数）；amount = quantity × unit_price（保留两位小数）。",
        },
        "ops": [
            {"op": "cell", "sheet": "Sheet1", "cell": "C3", "value": "{department}"},
            {"op": "cell", "sheet": "Sheet1", "cell": "D3", "value": "{date}"},
        ],
        "row_ops": [
            {"op": "row", "sheet": "Sheet1", "start_row": 5, "columns": {
                "B": "{item_name}", "C": "{quantity}", "D": "{unit_price}",
                "E": "=C{sheet_row}*D{sheet_row}",
            }},
        ],
    },
    {
        "category": "办公表格", "slug": "文件借用登记明细表", "title": "文件借用登记明细表",
        "source_root": OFFICE_SOURCE_ROOT,
        "source": "02-人事行政表格/120-文件借用登记明细表.xlsx",
        "mode": "multi", "filename": "文件借用登记明细表-{count}条.xlsx", "record_count": 15,
        "domain": OFFICE_DOMAIN,
        "review_focus": "借用日期与预计归还日期、部门、文件名称、单位、数量及归还状态的一致性",
        "field_labels": BATCH2_FIELD_LABELS,
        "field_order": ["seq", "borrow_date", "department", "borrower", "document", "unit",
                        "quantity", "return_date", "completed", "remark"],
        "validator": _validate_document_borrow,
        "data_rules": {
            "field_hints": {
                "seq": "序号 1~15",
                "borrow_date": "借用日期，YYYY-MM-DD，2026-11-01~2026-12-17",
                "department": "借用部门，取 经营部/法务部/财务部/人事部/行政部/技术部/市场部/采购部/生产部",
                "borrower": "借用人姓名（2~4 个汉字），全表至少 8 个不同姓名",
                "document": "借用文件名称（2~30 个汉字），如 2025年度审计报告、财务凭证附件",
                "unit": "单位，取 本/册/份/套/张/盒",
                "quantity": "数量，整数 1~20",
                "return_date": "预计归还日期，YYYY-MM-DD，不早于借用日期，且不超过借用日期后 60 天",
                "completed": "是否完成，只能是 是 或 否",
                "remark": "备注，非空，如 按时归还/待续借/已催还",
            },
            "scenario": "生成 15 条文件借用记录：至少 8 个不同借用人；既有已归还（是）也有未归还（否）；日期分散且归还日期不早于借用日期；借用文件贴合实际。",
            "rules": "- seq 依次为 1~15；borrow_date 在 2026-11-01~2026-12-17。\n"
                     "- return_date >= borrow_date，且距借用日期不超过 60 天；completed 只能是 是 或 否，且两种情况都至少 1 条。\n"
                     "- department、unit 使用字段定义所列值；quantity 1~20；borrower 为 2~4 个汉字姓名且至少 8 个不同姓名；document、remark 非空。",
        },
        "row_ops": [
            {"op": "row", "sheet": "Sheet1", "start_row": 5, "columns": {
                "B": "{seq}", "C": "{borrow_date}", "D": "{department}", "E": "{borrower}",
                "F": "{document}", "G": "{unit}", "H": "{quantity}", "J": "{return_date}",
                "K": "{completed}", "L": "{remark}",
            }},
        ],
    },
    {
        "category": "办公表格", "slug": "接待费用明细表", "title": "接待费用明细表（20笔）",
        "source_root": OFFICE_SOURCE_ROOT,
        "source": "04-财务管理表格/1 精选/接待费用明细表.xlsx",
        "mode": "multi", "filename": "接待费用明细表-{count}笔.xlsx", "record_count": 20,
        "domain": OFFICE_DOMAIN,
        "review_focus": "接待日期范围、接待单位、人数、原因与金额的合理性，以及查询区间与明细的对应关系",
        "field_labels": BATCH2_FIELD_LABELS,
        "field_order": ["query_start", "query_end", "seq", "date", "host_unit",
                        "people_count", "reason", "amount", "remark"],
        "validator": _validate_reception,
        "data_rules": {
            "field_hints": {
                "query_start": "查询开始日期，固定 2026-11-01，全表一致",
                "query_end": "查询结束日期，固定 2026-12-17，全表一致",
                "seq": "序号 1~20",
                "date": "接待日期，YYYY-MM-DD，必须落在开始日期~结束日期之间",
                "host_unit": "接待单位（客户/合作方名称，2~30 个汉字），全表至少 10 个不同单位",
                "people_count": "接待人数，整数 1~20",
                "reason": "接待原因，2~30 个汉字，如 项目洽谈、年度合作沟通、供应商来访",
                "amount": "接待金额（元），100~20000，最多两位小数",
                "remark": "备注，非空，如 工作餐/会议室接待/茶歇",
            },
            "scenario": "生成 20 条企业接待费用明细：查询区间固定为 2026-11-01~2026-12-17，所有接待日期落在区间内；至少 10 个不同接待单位；人数、原因和金额分布合理。",
            "rules": "- query_start=2026-11-01、query_end=2026-12-17，全表一致；所有 date 在查询区间内。\n"
                     "- seq 依次为 1~20；host_unit 至少 10 个不同单位；people_count 1~20；amount 100~20000（两位小数以内）。\n"
                     "- reason、remark 非空且与接待场景匹配。",
        },
        "ops": [
            {"op": "cell", "sheet": "Sheet1", "cell": "L2", "value": "{query_start}"},
            {"op": "cell", "sheet": "Sheet1", "cell": "L3", "value": "{query_end}"},
        ],
        "row_ops": [
            {"op": "row", "sheet": "Sheet1", "start_row": 3, "columns": {
                "C": "{seq}", "D": "{date}", "E": "{host_unit}", "F": "{people_count}",
                "G": "{reason}", "H": "{amount}", "I": "{remark}",
            }},
        ],
    },
    {
        "category": "办公表格", "slug": "提现登记表", "title": "提现登记表",
        "source_root": OFFICE_SOURCE_ROOT,
        "source": "04-财务管理表格/10 现金管理/现金登记.xlsx",
        "mode": "multi", "filename": "提现登记表-{count}笔.xlsx", "record_count": 6,
        "domain": OFFICE_DOMAIN,
        "review_focus": "银行账号、用途、提现金额、经办人与日期的财务业务合理性",
        "field_labels": BATCH2_FIELD_LABELS,
        "field_order": ["seq", "date", "bank", "account_no", "purpose", "amount", "handler", "remark"],
        "validator": _validate_cash_withdrawal,
        "data_rules": {
            "field_hints": {
                "seq": "序号 1~6",
                "date": "提现日期，YYYY-MM-DD，2026-11-01~2026-12-17",
                "bank": "银行名称，取 建设银行/工商银行/交通银行/农业银行/中国银行/招商银行/浦发银行",
                "account_no": "银行账号（脱敏），格式 6222 **** **** 1234（前4位数字、两组****、后4位数字）",
                "purpose": "用途，取 转账/采购/发工资/房屋租金/水电费/押金/备用金/报销/培训费",
                "amount": "提取金额（元），500~100000，最多两位小数",
                "handler": "经办人姓名（2~4 个汉字），至少 2 个不同经办人",
                "remark": "备注，非空，如 备用金周转/支付供应商/月末报销",
            },
            "scenario": "生成 6 条企业提现登记记录：涉及至少 2 个不同经办人和 2 家以上银行；用途与金额匹配；账号为脱敏格式。",
            "rules": "- seq 依次为 1~6；date 在 2026-11-01~2026-12-17；bank、purpose 使用字段定义所列值。\n"
                     "- account_no 必须匹配 6222 **** **** 1234 格式；amount 500~100000（两位小数以内）。\n"
                     "- handler 为 2~4 个汉字姓名且全表至少 2 个不同姓名；remark 非空。",
        },
        "row_ops": [
            {"op": "row", "sheet": "提现登记表", "start_row": 3, "columns": {
                "A": "{seq}", "B": "{date}", "C": "{bank}", "D": "{account_no}",
                "E": "{purpose}", "F": "{amount}", "G": "{handler}", "H": "{remark}",
            }},
        ],
    },
    {
        "category": "办公表格", "slug": "年度行事历决定会议表", "title": "年度行事历决定会议表",
        "source_root": OFFICE_SOURCE_ROOT,
        "source": "07-会议管理表格/024-年度行事历决定会议表.xlsx",
        "mode": "multi", "filename": "年度行事历决定会议表-{count}项.xlsx", "record_count": 8,
        "domain": OFFICE_DOMAIN,
        "review_focus": "年度活动安排、日期顺序、内容与预算、承办部门和联络方式的合理性",
        "field_labels": BATCH2_FIELD_LABELS,
        "field_order": ["activity_name", "date", "content", "unit", "organizer", "contact"],
        "validator": _validate_annual_calendar,
        "data_rules": {
            "field_hints": {
                "activity_name": "年度活动名称，2~30 个汉字，8 项不重复，如 年度总结会、三八节活动",
                "date": "活动日期，YYYY-MM-DD，2026-01-01~2026-12-17，按升序排列",
                "content": "活动内容与预算说明，6~50 个汉字，如 年度总结与表彰，预算 8000 元",
                "unit": "承办单位/部门，取 总务部/人事部/行政部/财务部/销售部/企划部/市场部/生产部/技术部",
                "organizer": "承办人姓名（2~4 个汉字）",
                "contact": "联络方式，格式 分机 123 或 11 位手机号（如 13800001234）",
            },
            "scenario": "生成 8 条企业年度行事历活动：日期落在 2026-01-01~2026-12-17 且升序；活动涵盖不同承办部门；内容包含活动说明与预算。",
            "rules": "- activity_name 8 项不重复；date 在 2026-01-01~2026-12-17 且按日期升序排列。\n"
                     "- content 需包含活动内容和预算（至少 6 个汉字）；unit 使用字段定义所列部门。\n"
                     "- organizer 为 2~4 个汉字姓名；contact 匹配“分机 123”或 11 位手机号。",
        },
        "row_ops": [
            {"op": "row", "sheet": "Sheet1", "start_row": 3, "columns": {
                "B": "{activity_name}", "C": "{date}", "D": "{content}", "E": "{unit}",
                "F": "{organizer}", "G": "{contact}",
            }},
        ],
    },
    {
        "category": "办公表格", "slug": "会议纪要表", "title": "会议纪要表",
        "source_root": OFFICE_SOURCE_ROOT,
        "source": "07-会议管理表格/016-会议纪要表.xlsx",
        "mode": "single", "filename": "会议纪要表-{topic}.xlsx", "record_count": 3,
        "domain": OFFICE_DOMAIN,
        "review_focus": "会议主题、时间、地点、主持/记录人、出席与缺席人员及纪要内容的一致性",
        "field_labels": BATCH2_FIELD_LABELS,
        "field_order": ["topic", "meeting_time", "location", "host", "recorder",
                        "attendees", "absentees", "content"],
        "validator": _validate_meeting_minutes,
        "data_rules": {
            "field_hints": {
                "topic": "会议主题，3~20 个汉字，3 条不重复，不含 \\ / : * ? \" < > | 等文件名非法字符",
                "meeting_time": "会议时间，格式 YYYY-MM-DD HH:MM，日期在 2026-11-01~2026-12-17，时间 08:00~18:59",
                "location": "会议地点，2~20 个汉字，如 公司三楼会议室",
                "host": "会议主持人姓名（2~4 个汉字）",
                "recorder": "记录人姓名（2~4 个汉字），不能与 host 相同",
                "attendees": "出席人员，至少列出 2 位姓名，用顿号分隔，如 张伟、李娜、王强",
                "absentees": "缺席人员，可写 无 或列出 1~3 位姓名",
                "content": "会议纪要内容，10~100 个汉字，概括讨论议题与决定",
            },
            "scenario": "生成 3 条会议纪要：主题互不重复，涉及不同会议（如季度经营会、项目复盘会、安全例会）；主持人/记录人不同；出席人员不少于 2 人；内容简洁自然。",
            "rules": "- topic 3 条不重复且不含文件名非法字符；meeting_time 格式 YYYY-MM-DD HH:MM，落在 2026-11-01~2026-12-17 且 08:00~18:59。\n"
                     "- host、recorder 为 2~4 个汉字姓名且互不相同；attendees 至少 2 人；absentees、location、content 非空；content 至少 10 个汉字。",
        },
        "ops": [
            {"op": "cell", "sheet": "Sheet1", "cell": "C2", "value": "{topic}"},
            {"op": "cell", "sheet": "Sheet1", "cell": "C3", "value": "{meeting_time}"},
            {"op": "cell", "sheet": "Sheet1", "cell": "E3", "value": "{location}"},
            {"op": "cell", "sheet": "Sheet1", "cell": "C4", "value": "{host}"},
            {"op": "cell", "sheet": "Sheet1", "cell": "E4", "value": "{recorder}"},
            {"op": "cell", "sheet": "Sheet1", "cell": "C5", "value": "{attendees}"},
            {"op": "cell", "sheet": "Sheet1", "cell": "C10", "value": "{absentees}"},
            {"op": "cell", "sheet": "Sheet1", "cell": "B12", "value": "{content}"},
        ],
    },
    {
        "category": "办公表格", "slug": "员工档案表", "title": "员工档案表",
        "source_root": OFFICE_SOURCE_ROOT,
        "source": "12-档案管理表格/090-员工档案表(2).xlsx",
        "mode": "multi", "filename": "员工档案表-{count}人.xlsx", "record_count": 17,
        "domain": OFFICE_DOMAIN,
        "review_focus": "员工编号、姓名、性别、出生年月、学历、签约日期、部门与联系电话的合理性与一致性",
        "field_labels": BATCH2_FIELD_LABELS,
        "field_order": ["emp_no", "name", "gender", "birth_date", "education",
                        "sign_date", "department", "phone"],
        "validator": _validate_employee_files,
        "data_rules": {
            "field_hints": {
                "emp_no": "员工编号，格式 001~017，按记录顺序递增",
                "name": "员工姓名（2~4 个汉字），17 人不重复",
                "gender": "性别，只能是 男 或 女（男女各至少 5 人）",
                "birth_date": "出生年月，YYYY-MM-DD，1970-01-01~2004-12-31，按 2026-12-17 计算年龄 22~55 岁",
                "education": "学历，取 高中/大专/本科/硕士（至少覆盖 3 种）",
                "sign_date": "签约起始日，YYYY-MM-DD，2000-01-01~2026-12-17，且签约时已满 18 周岁",
                "department": "所属部门，取 编辑/工程/策划/财务/后勤/人事/行政/市场/销售/采购/技术",
                "phone": "联系电话，11 位手机号（如 13800001234），17 个号码不重复",
            },
            "scenario": "生成 17 名员工的档案记录：编号 001~017 连续；男女各至少 5 人；学历覆盖高中、大专、本科、硕士中的至少 3 种；出生日期与签约日期逻辑合理；手机号互不重复。",
            "rules": "- emp_no 依次为 001~017；name 17 人不重复；gender 只能 男/女且各至少 5 人。\n"
                     "- birth_date 在 1970-01-01~2004-12-31，按 2026-12-17 计算年龄 22~55；sign_date 在 2000-01-01~2026-12-17 且签约时已满 18 周岁。\n"
                     "- education 取 高中/大专/本科/硕士且至少 3 种；department 使用字段定义所列值；phone 为 11 位手机号且不重复。",
        },
        "row_ops": [
            {"op": "row", "sheet": "Sheet1", "start_row": 3, "columns": {
                "A": "{emp_no}", "B": "{name}", "C": "{gender}", "D": "{birth_date}",
                "E": "{education}", "F": "{sign_date}", "G": "{department}", "H": "{phone}",
            }},
        ],
    },
    {
        "category": "办公表格", "slug": "客户来访明细登记表", "title": "客户来访明细登记表",
        "source_root": OFFICE_SOURCE_ROOT,
        "source": "12-档案管理表格/080-统计客户来访明细登记表.xlsx",
        "mode": "multi", "filename": "客户来访明细登记表-{count}条.xlsx", "record_count": 24,
        "domain": OFFICE_DOMAIN,
        "review_focus": "来访时间顺序、来访者、接待人/部门、来访目的与备注的业务合理性与一致性",
        "field_labels": BATCH2_FIELD_LABELS,
        "field_order": ["seq", "visitor_name", "gender", "purpose", "host",
                        "department", "visit_time", "remark"],
        "validator": _validate_visitor_log,
        "data_rules": {
            "field_hints": {
                "seq": "编号 1~24",
                "visitor_name": "来访者姓名（2~4 个汉字），全表至少 15 个不同姓名",
                "gender": "性别，只能是 男 或 女",
                "purpose": "来访目的，取 面试/业务洽谈/送货/设备维修/参观交流/会议/其他（至少覆盖 4 种）",
                "host": "接待人姓名（2~4 个汉字）",
                "department": "接待部门，取 HR/行政部/技术部/销售部/财务部/市场部/采购部/生产部（至少覆盖 5 个）",
                "visit_time": "来访时间，格式 YYYY-MM-DD HH:MM，2026-11-01 08:00~2026-12-17 18:00，按时间升序排列",
                "remark": "备注说明，非空，如 已登记/需门禁/携带样品",
            },
            "scenario": "生成 24 条客户来访登记记录：时间按升序排列，覆盖至少 4 种来访目的和 5 个接待部门，至少 15 个不同来访者姓名，接待安排自然合理。",
            "rules": "- seq 依次为 1~24；visit_time 格式 YYYY-MM-DD HH:MM，在 2026-11-01 08:00~2026-12-17 18:00 内且升序。\n"
                     "- visitor_name 至少 15 个不同姓名；purpose 至少 4 种；department 至少 5 个；gender 只能是 男/女。\n"
                     "- host 为 2~4 个汉字姓名；remark 非空。",
        },
        "row_ops": [
            {"op": "row", "sheet": "Sheet1", "start_row": 6, "columns": {
                "A": "{seq}", "B": "{visitor_name}", "C": "{gender}", "D": "{purpose}",
                "E": "{host}", "F": "{department}", "G": "{visit_time}", "H": "{remark}",
            }},
        ],
    },
    {
        "category": "办公表格", "slug": "处罚通知单", "title": "处罚通知单",
        "source_root": OFFICE_SOURCE_ROOT,
        "source": "13-各种通知书单/003-处罚通知单.xlsx",
        "mode": "single", "filename": "处罚通知单-{employee_name}.xlsx", "record_count": 3,
        "domain": OFFICE_DOMAIN,
        "review_focus": "处罚日期、员工信息、事由、经济/行政处罚与签批意见的合理性及一致性",
        "field_labels": BATCH2_FIELD_LABELS,
        "field_order": ["notice_date", "employee_name", "department", "position", "reason",
                        "economic_penalty", "admin_penalty", "leader_opinion", "signature"],
        "validator": _validate_penalty_notice,
        "data_rules": {
            "field_hints": {
                "notice_date": "通知日期，YYYY-MM-DD，2026-11-01~2026-12-17",
                "employee_name": "被处罚员工姓名（2~4 个汉字），3 人不重复",
                "department": "部门，取 行政部/人事部/财务部/销售部/技术部/企划部/市场部/生产部/采购部 等常见部门",
                "position": "岗位，2~15 个汉字，如 销售专员、行政助理",
                "reason": "处罚事由，6~60 个汉字，具体描述违纪行为",
                "economic_penalty": "经济处罚，格式包含“罚款 X 元”和“罚扣工资 Y 元”，如 罚款 200 元，罚扣工资 100 元",
                "admin_penalty": "行政处罚，格式固定：通报批评 □  警告 ■  记过 □  记大过 □  辞退 □；其中只能有一个 ■，其余为 □",
                "leader_opinion": "领导意见，2~40 个汉字，如 同意通报批评",
                "signature": "被处罚人签字姓名（2~4 个汉字）",
            },
            "scenario": "生成 3 份处罚通知单：员工姓名不重复，事由具体合理；每份都包含经济处罚和一项勾选的行政处罚；领导意见与处罚结果匹配。",
            "rules": "- employee_name、signature 为 2~4 个汉字姓名；employee_name 3 人不重复；notice_date 在 2026-11-01~2026-12-17。\n"
                     "- reason 6~60 个汉字；economic_penalty 必须同时包含“罚款 X 元”和“罚扣工资 Y 元”。\n"
                     "- admin_penalty 必须完整写为“通报批评 □  警告 ■  记过 □  记大过 □  辞退 □”的形式，五项齐全且仅一个 ■。\n"
                     "- leader_opinion 非空且与处罚结果一致。",
        },
        "ops": [
            {"op": "cell", "sheet": "Sheet1", "cell": "A2", "value": "通知日期：{notice_date}"},
            {"op": "cell", "sheet": "Sheet1", "cell": "B3", "value": "{employee_name}"},
            {"op": "cell", "sheet": "Sheet1", "cell": "D3", "value": "{department}"},
            {"op": "cell", "sheet": "Sheet1", "cell": "F3", "value": "{position}"},
            {"op": "cell", "sheet": "Sheet1", "cell": "B4", "value": "{reason}"},
            {"op": "cell", "sheet": "Sheet1", "cell": "C5", "value": "{economic_penalty}"},
            {"op": "cell", "sheet": "Sheet1", "cell": "C6", "value": "{admin_penalty}"},
            {"op": "cell", "sheet": "Sheet1", "cell": "B7", "value": "{leader_opinion}"},
            {"op": "cell", "sheet": "Sheet1", "cell": "E7", "value": "{signature}"},
        ],
    },
    {
        "category": "办公表格", "slug": "商品调拨通知单", "title": "商品调拨通知单",
        "source_root": OFFICE_SOURCE_ROOT,
        "source": "13-各种通知书单/023-商品调拨通知单.xlsx",
        "mode": "multi", "filename": "商品调拨通知单-{order_no}.xlsx", "record_count": 5,
        "domain": OFFICE_DOMAIN,
        "review_focus": "调拨单号、日期、商品名称/规格、单价数量金额、原存放地与目的地的合理性",
        "field_labels": BATCH2_FIELD_LABELS,
        "field_order": ["order_no", "transfer_date", "item_name", "spec", "unit_price",
                        "quantity", "amount", "from_place", "to_place", "remark"],
        "ledger_extra": ["amount"],
        "validator": _validate_transfer_notice,
        "data_rules": {
            "field_hints": {
                "order_no": "调拨单号，格式 DB2026-四位数字（如 DB2026-0101），全单一致",
                "transfer_date": "调拨日期，YYYY-MM-DD，2026-11-01~2026-12-17，全单一致",
                "item_name": "商品名称（2~20 个汉字），5 项不重复",
                "spec": "商品规格，非空，如 500ml×24瓶、黑色均码",
                "unit_price": "单价（元），0.5~5000，最多两位小数",
                "quantity": "调拨数量，整数 1~200",
                "amount": "金额（元）= unit_price × quantity，保留两位小数",
                "from_place": "原存放地，如 一号仓A区、门店样品库",
                "to_place": "调拨目的地，与 from_place 不同，如 二号仓B区、城东门店",
                "remark": "备注，非空，如 门店补货/季节性调拨",
            },
            "scenario": "生成 1 张商品调拨通知单的 5 行商品明细：5 条记录共享单号和调拨日期；商品名称不重复；原存放地与目的地不同；金额等于单价×数量。",
            "rules": "- order_no（DB2026-四位数字）与 transfer_date（2026-11-01~2026-12-17）全表一致。\n"
                     "- item_name 5 项不重复；spec 非空；unit_price 0.5~5000（最多两位小数）；quantity 1~200；amount = unit_price × quantity（两位小数）。\n"
                     "- from_place 与 to_place 非空且不能相同；remark 非空。",
        },
        "ops": [
            {"op": "cell", "sheet": "Sheet1", "cell": "C2", "value": "{order_no}"},
            {"op": "cell", "sheet": "Sheet1", "cell": "G2", "value": "{transfer_date}"},
            {"op": "cell", "sheet": "Sheet1", "cell": "F9", "value": "=SUM(F4:F8)"},
        ],
        "row_ops": [
            {"op": "row", "sheet": "Sheet1", "start_row": 4, "columns": {
                "B": "{item_name}", "C": "{spec}", "D": "{unit_price}", "E": "{quantity}",
                "F": "=D{sheet_row}*E{sheet_row}", "G": "{from_place}", "H": "{to_place}",
                "I": "{remark}",
            }},
        ],
    },
]
