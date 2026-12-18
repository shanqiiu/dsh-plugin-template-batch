# -*- coding: utf-8 -*-
"""Declarative, domain-neutral hard constraints for generated records.

Constraints are produced by the LLM domain profiler and executed deterministically
in Python. Only whitelisted arithmetic expressions are accepted; no eval().
"""
from __future__ import annotations

import ast
import re
from datetime import date, datetime

ALLOWED_TYPES = (
    "range", "enum", "unique", "required", "regex",
    "formula", "sum", "ratio", "date_order", "count",
)
MAX_CONSTRAINTS = 32
MAX_EXPR_LEN = 200
MAX_PATTERN_LEN = 200


def _is_num(value) -> bool:
    return isinstance(value, (int, float)) and not isinstance(value, bool)


def _to_number(value, context: str) -> float:
    if _is_num(value):
        return float(value)
    if isinstance(value, str):
        text = value.strip().replace(",", "")
        if text:
            try:
                return float(text)
            except ValueError:
                pass
    raise ValueError(f"{context} 不是数字：{value!r}")


def _to_datetime(value, context: str) -> datetime:
    if isinstance(value, datetime):
        return value
    if isinstance(value, date):
        return datetime(value.year, value.month, value.day)
    if isinstance(value, str):
        text = value.strip()
        for fmt in ("%Y-%m-%d %H:%M:%S", "%Y-%m-%d %H:%M", "%Y-%m-%d",
                    "%Y/%m/%d %H:%M", "%Y/%m/%d", "%Y.%m.%d"):
            try:
                return datetime.strptime(text, fmt)
            except ValueError:
                continue
    raise ValueError(f"{context} 不是有效日期：{value!r}")


def _blank(value) -> bool:
    return value is None or (isinstance(value, str) and value.strip() == "")


def _check_expr(expr, fields: set[str]) -> list[str]:
    """Validate a formula expression AST; return error messages."""
    errors: list[str] = []
    if not isinstance(expr, str) or not expr.strip():
        return ["公式表达式必须是非空字符串"]
    if len(expr) > MAX_EXPR_LEN:
        return [f"公式表达式超过 {MAX_EXPR_LEN} 字符"]
    try:
        tree = ast.parse(expr, mode="eval")
    except SyntaxError as exc:
        return [f"公式语法错误：{exc.msg}"]
    allowed = (
        ast.Expression, ast.BinOp, ast.UnaryOp, ast.Add, ast.Sub, ast.Mult, ast.Div,
        ast.UAdd, ast.USub, ast.Constant, ast.Name, ast.Load,
    )
    for node in ast.walk(tree):
        if not isinstance(node, allowed):
            errors.append(f"公式包含不支持的语法：{type(node).__name__}")
            continue
        if isinstance(node, ast.Constant) and not _is_num(node.value):
            errors.append("公式只允许数字常量")
        if isinstance(node, ast.Name) and node.id not in fields:
            errors.append(f"公式引用了未知字段 {node.id}")
    return errors


def _eval_expr(expr: str, rec: dict) -> float:
    tree = ast.parse(expr, mode="eval")

    def ev(node) -> float:
        if isinstance(node, ast.Expression):
            return ev(node.body)
        if isinstance(node, ast.Constant) and _is_num(node.value):
            return float(node.value)
        if isinstance(node, ast.Name):
            return _to_number(rec.get(node.id), f"字段 {node.id}")
        if isinstance(node, ast.UnaryOp):
            value = ev(node.operand)
            if isinstance(node.op, ast.USub):
                return -value
            if isinstance(node.op, ast.UAdd):
                return value
            raise ValueError("不支持的公式一元运算")
        if isinstance(node, ast.BinOp):
            left, right = ev(node.left), ev(node.right)
            if isinstance(node.op, ast.Add):
                return left + right
            if isinstance(node.op, ast.Sub):
                return left - right
            if isinstance(node.op, ast.Mult):
                return left * right
            if isinstance(node.op, ast.Div):
                if right == 0:
                    raise ValueError("公式除数为 0")
                return left / right
            raise ValueError("不支持的公式运算符")
        raise ValueError(f"不支持的公式语法：{type(node).__name__}")

    return ev(tree.body)


def _field_list(value, fields: set[str], label: str, errors: list[str], required=True):
    if not isinstance(value, list) or (required and not value):
        errors.append(f"{label} 必须是非空字段数组")
        return []
    out = []
    for item in value:
        if not isinstance(item, str) or item not in fields:
            errors.append(f"{label} 引用了未知字段 {item!r}")
            continue
        if item not in out:
            out.append(item)
    return out


def _num_bound(value, label: str, errors: list[str]):
    if value is None:
        return None
    if not _is_num(value):
        errors.append(f"{label} 必须是数字")
        return None
    return float(value)


def normalize_constraints(raw, fields: list[str]) -> tuple[list[dict], list[str]]:
    """Validate and normalize LLM-proposed constraints against known fields."""
    if raw is None:
        return [], []
    if not isinstance(raw, list):
        return [], ["constraints 必须是数组"]
    field_set = set(fields)
    out: list[dict] = []
    errors: list[str] = []
    if len(raw) > MAX_CONSTRAINTS:
        errors.append(f"constraints 最多 {MAX_CONSTRAINTS} 条，实际 {len(raw)}")
        raw = raw[:MAX_CONSTRAINTS]
    for idx, item in enumerate(raw):
        label = f"constraints[{idx}]"
        if not isinstance(item, dict):
            errors.append(f"{label} 必须是对象")
            continue
        ctype = str(item.get("type") or "").strip()
        if ctype not in ALLOWED_TYPES:
            errors.append(f"{label}.type 不支持 {ctype!r}")
            continue
        try:
            if ctype == "range":
                field = item.get("field")
                if field not in field_set:
                    errors.append(f"{label}.field 未知字段 {field!r}")
                    continue
                lo = _num_bound(item.get("min"), f"{label}.min", errors)
                hi = _num_bound(item.get("max"), f"{label}.max", errors)
                if lo is None and hi is None:
                    errors.append(f"{label} range 至少需要 min 或 max")
                    continue
                if lo is not None and hi is not None and lo > hi:
                    errors.append(f"{label} min 大于 max")
                    continue
                norm = {"type": "range", "field": field}
                if lo is not None:
                    norm["min"] = lo
                if hi is not None:
                    norm["max"] = hi
                out.append(norm)
            elif ctype == "enum":
                field = item.get("field")
                if field not in field_set:
                    errors.append(f"{label}.field 未知字段 {field!r}")
                    continue
                values = item.get("values")
                if not isinstance(values, list) or not values or len(values) > 50:
                    errors.append(f"{label}.values 必须是 1~50 个取值的数组")
                    continue
                if not all(isinstance(v, (str, int, float, bool)) for v in values):
                    errors.append(f"{label}.values 只能包含标量")
                    continue
                out.append({"type": "enum", "field": field, "values": values})
            elif ctype == "unique":
                cols = _field_list(item.get("fields"), field_set, f"{label}.fields", errors)
                if cols:
                    out.append({"type": "unique", "fields": cols})
            elif ctype == "required":
                cols = _field_list(item.get("fields"), field_set, f"{label}.fields", errors)
                if cols:
                    out.append({"type": "required", "fields": cols})
            elif ctype == "regex":
                field = item.get("field")
                if field not in field_set:
                    errors.append(f"{label}.field 未知字段 {field!r}")
                    continue
                pattern = item.get("pattern")
                if not isinstance(pattern, str) or not pattern or len(pattern) > MAX_PATTERN_LEN:
                    errors.append(f"{label}.pattern 必须是 1~{MAX_PATTERN_LEN} 字符字符串")
                    continue
                try:
                    re.compile(pattern)
                except re.error as exc:
                    errors.append(f"{label}.pattern 正则无效：{exc}")
                    continue
                out.append({"type": "regex", "field": field, "pattern": pattern})
            elif ctype in ("formula", "sum", "ratio"):
                target = item.get("target")
                if target not in field_set:
                    errors.append(f"{label}.target 未知字段 {target!r}")
                    continue
                tolerance = item.get("tolerance", 0.01)
                if not _is_num(tolerance) or tolerance < 0 or tolerance > 1_000_000:
                    errors.append(f"{label}.tolerance 必须是非负数字")
                    continue
                norm = {"type": ctype, "target": target, "tolerance": float(tolerance)}
                if ctype == "formula":
                    expr = item.get("expr")
                    expr_errors = _check_expr(expr, field_set)
                    if expr_errors:
                        errors.extend(f"{label}: {e}" for e in expr_errors)
                        continue
                    norm["expr"] = str(expr).strip()
                elif ctype == "sum":
                    cols = _field_list(item.get("fields"), field_set, f"{label}.fields", errors)
                    if not cols:
                        continue
                    norm["fields"] = cols
                else:
                    num = item.get("numerator")
                    den = item.get("denominator")
                    if num not in field_set or den not in field_set:
                        errors.append(f"{label} numerator/denominator 引用了未知字段")
                        continue
                    norm["numerator"] = num
                    norm["denominator"] = den
                out.append(norm)
            elif ctype == "date_order":
                earlier, later = item.get("earlier"), item.get("later")
                if earlier not in field_set or later not in field_set:
                    errors.append(f"{label} earlier/later 引用了未知字段")
                    continue
                out.append({"type": "date_order", "earlier": earlier, "later": later})
            elif ctype == "count":
                field = item.get("field")
                if field not in field_set:
                    errors.append(f"{label}.field 未知字段 {field!r}")
                    continue
                if "equals" not in item:
                    errors.append(f"{label} count 缺少 equals")
                    continue
                equals = item.get("equals")
                if not isinstance(equals, (str, int, float, bool)):
                    errors.append(f"{label}.equals 必须是标量")
                    continue
                lo = item.get("min")
                hi = item.get("max")
                if lo is None and hi is None:
                    errors.append(f"{label} count 至少需要 min 或 max")
                    continue
                if lo is not None and (not isinstance(lo, int) or isinstance(lo, bool) or lo < 0):
                    errors.append(f"{label}.min 必须是非负整数")
                    continue
                if hi is not None and (not isinstance(hi, int) or isinstance(hi, bool) or hi < 0):
                    errors.append(f"{label}.max 必须是非负整数")
                    continue
                if lo is not None and hi is not None and lo > hi:
                    errors.append(f"{label} min 大于 max")
                    continue
                norm = {"type": "count", "field": field, "equals": equals}
                if lo is not None:
                    norm["min"] = lo
                if hi is not None:
                    norm["max"] = hi
                out.append(norm)
        except Exception as exc:  # noqa: BLE001
            errors.append(f"{label} 处理失败：{exc}")
    return out, errors


def _compare_value_equal(actual, expected) -> bool:
    if _is_num(actual) and _is_num(expected):
        return abs(float(actual) - float(expected)) < 1e-9
    if isinstance(actual, str) and isinstance(expected, (str, int, float)) and not isinstance(expected, bool):
        return actual.strip() == str(expected).strip()
    return actual == expected


def validate_constraints(constraints: list[dict], records) -> list[str]:
    """Run normalized constraints and return human-readable error strings."""
    if not isinstance(records, list):
        return []
    errors: list[str] = []
    for i, rec in enumerate(records):
        if not isinstance(rec, dict):
            continue
        prefix = f"记录{i + 1}"
        for c in constraints or []:
            if not isinstance(c, dict):
                continue
            ctype = c.get("type")
            try:
                if ctype == "required":
                    for f in c.get("fields", []):
                        if _blank(rec.get(f)):
                            errors.append(f"{prefix}: 字段 {f} 必填，不能为空")
                elif ctype == "range":
                    value = rec.get(c.get("field"))
                    if _blank(value):
                        continue
                    num = _to_number(value, f"字段 {c.get('field')}")
                    lo, hi = c.get("min"), c.get("max")
                    if lo is not None and num < lo:
                        errors.append(f"{prefix}: {c.get('field')}={num:g} 小于下限 {lo:g}")
                    if hi is not None and num > hi:
                        errors.append(f"{prefix}: {c.get('field')}={num:g} 超过上限 {hi:g}")
                elif ctype == "enum":
                    value = rec.get(c.get("field"))
                    allowed = c.get("values") or []
                    if _blank(value):
                        continue
                    if not any(_compare_value_equal(value, expected) for expected in allowed):
                        errors.append(
                            f"{prefix}: {c.get('field')}={value!r} 不在允许值 {allowed!r} 中")
                elif ctype == "regex":
                    value = rec.get(c.get("field"))
                    if _blank(value):
                        continue
                    pattern = c.get("pattern") or ""
                    if not re.fullmatch(pattern, str(value)):
                        errors.append(
                            f"{prefix}: {c.get('field')}={value!r} 不匹配格式 {pattern!r}")
                elif ctype == "formula":
                    target = c.get("target")
                    got = _to_number(rec.get(target), f"字段 {target}")
                    expected = _eval_expr(c.get("expr") or "", rec)
                    tol = float(c.get("tolerance", 0.01))
                    if abs(got - expected) > tol:
                        errors.append(
                            f"{prefix}: {target}={got:g} 不满足公式 {c.get('expr')}（应为 {expected:.2f}）")
                elif ctype == "sum":
                    target = c.get("target")
                    got = _to_number(rec.get(target), f"字段 {target}")
                    expected = sum(
                        _to_number(rec.get(f), f"字段 {f}") for f in c.get("fields", []))
                    tol = float(c.get("tolerance", 0.01))
                    if abs(got - expected) > tol:
                        errors.append(
                            f"{prefix}: {target}={got:g} 不等于 {' + '.join(c.get('fields', []))} 之和（应为 {expected:.2f}）")
                elif ctype == "ratio":
                    target = c.get("target")
                    got = _to_number(rec.get(target), f"字段 {target}")
                    num = _to_number(rec.get(c.get("numerator")), f"字段 {c.get('numerator')}")
                    den = _to_number(rec.get(c.get("denominator")), f"字段 {c.get('denominator')}")
                    if den == 0:
                        errors.append(f"{prefix}: {c.get('denominator')}=0，无法校验比值 {target}")
                        continue
                    expected = num / den
                    tol = float(c.get("tolerance", 0.01))
                    if abs(got - expected) > tol:
                        errors.append(
                            f"{prefix}: {target}={got:g} 不等于 {c.get('numerator')}/{c.get('denominator')}（应为 {expected:.2f}）")
                elif ctype == "date_order":
                    earlier = _to_datetime(rec.get(c.get("earlier")), f"字段 {c.get('earlier')}")
                    later = _to_datetime(rec.get(c.get("later")), f"字段 {c.get('later')}")
                    if earlier > later:
                        errors.append(
                            f"{prefix}: {c.get('earlier')} 晚于 {c.get('later')}")
            except ValueError as exc:
                errors.append(f"{prefix}: 约束 {ctype} 校验失败：{exc}")
    # Cross-record constraints.
    for c in constraints or []:
        if not isinstance(c, dict):
            continue
        ctype = c.get("type")
        if ctype == "unique":
            fields = c.get("fields") or []
            seen: dict[tuple, int] = {}
            for i, rec in enumerate(records):
                if not isinstance(rec, dict):
                    continue
                values = tuple(rec.get(f) for f in fields)
                if all(_blank(v) for v in values):
                    continue
                key = tuple(str(v).strip() if isinstance(v, str) else v for v in values)
                if key in seen:
                    errors.append(
                        f"记录{i + 1}: 字段 {fields} 与记录{seen[key] + 1} 重复：{key!r}")
                else:
                    seen[key] = i
        elif ctype == "count":
            field = c.get("field")
            equals = c.get("equals")
            actual = sum(1 for rec in records if isinstance(rec, dict)
                         and _compare_value_equal(rec.get(field), equals))
            lo, hi = c.get("min"), c.get("max")
            if lo is not None and actual < lo:
                errors.append(
                    f"跨记录约束: 字段 {field} 等于 {equals!r} 的记录至少 {lo} 条，实际 {actual}")
            if hi is not None and actual > hi:
                errors.append(
                    f"跨记录约束: 字段 {field} 等于 {equals!r} 的记录最多 {hi} 条，实际 {actual}")
    return errors
