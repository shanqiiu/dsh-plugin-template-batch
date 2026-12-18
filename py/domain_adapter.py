# -*- coding: utf-8 -*-
"""LLM-driven domain auto-adaptation for arbitrary templates.

Analyzes a template's fields (labels, samples, fallback hints, layout) and asks the
configured model for a reusable domain profile: domain name, field semantics,
business rules, scenario, review focus and machine-checkable constraints.
Profiles are cached beside records.json as domain_profile.json.
"""
from __future__ import annotations

import copy
import hashlib
import json
from datetime import date, datetime, time as dt_time
from pathlib import Path

import llm_client
from constraint_engine import normalize_constraints, validate_constraints  # noqa: F401

PROFILE_SCHEMA = "atf.template-domain/v1"
PROMPT_VERSION = "atf.template-domain/v1"
MAX_FIELD_HINT_CHARS = 400
MAX_TEXT_CHARS = 4000


def _text(value, limit: int = 120) -> str:
    if value is None:
        return ""
    if isinstance(value, (datetime, date, dt_time)):
        text = value.isoformat()
    else:
        text = str(value)
    text = " ".join(text.split())
    return text if len(text) <= limit else text[: limit - 1] + "…"


def _context_hash(spec: dict, fields: list[str], labels: dict, template_context: dict | None) -> str:
    ctx = template_context or {}
    payload = {
        "slug": spec.get("slug"),
        "title": spec.get("title"),
        "fields": fields,
        "labels": labels,
        "record_count": spec.get("record_count"),
        "kind": ctx.get("kind") or (spec.get("_auto_plan") or {}).get("kind"),
        "samples": ctx.get("samples") or [],
        "structure": ctx.get("structure") or [],
        "fingerprint": ctx.get("fingerprint") or "",
        "fallback_hints": (spec.get("data_rules") or {}).get("field_hints") or {},
    }
    raw = json.dumps(payload, ensure_ascii=False, sort_keys=True, default=str)
    return hashlib.sha256(raw.encode("utf-8")).hexdigest()


def _analysis_prompt(spec: dict, fields: list[str], labels: dict, template_context: dict | None) -> str:
    ctx = template_context or {}
    count = spec.get("record_count")
    rules = spec.get("data_rules") or {}
    fallback = rules.get("field_hints") or spec.get("field_hints") or {}
    samples_list = ctx.get("samples") or []
    by_field: dict[str, list[str]] = {key: [] for key in fields}
    for sample in samples_list[:3]:
        if not isinstance(sample, dict):
            continue
        for key in fields:
            if key in sample and sample[key] not in (None, ""):
                text = _text(sample[key], 60)
                if text and text not in by_field[key]:
                    by_field[key].append(text)
    field_lines = []
    for key in fields:
        label = labels.get(key, key)
        parts = [f"- {key}（{label}）"]
        if by_field.get(key):
            parts.append("样例值：" + " / ".join(by_field[key][:3]))
        if fallback.get(key):
            parts.append("初步提示：" + _text(fallback[key], 200))
        field_lines.append("；".join(parts))
    structure = ctx.get("structure") or []
    if isinstance(structure, dict):
        structure = [f"{k}: {_text(v, 160)}" for k, v in structure.items() if v]
    structure_lines = "\n".join(f"- {_text(item, 200)}" for item in list(structure)[:20])
    kind = ctx.get("kind") or (spec.get("_auto_plan") or {}).get("kind") or "未指定"
    scenario_fallback = rules.get("scenario") or ""
    rules_fallback = rules.get("rules") or ""
    return (
        "你是模板领域分析器。请根据下面这个模板的结构、字段标签、样例值和预备说明，"
        "自动识别它属于哪个业务领域，并为后续数据生成和独立审查编写领域规则。\n"
        "不要预设模板一定属于医疗、办公或某个固定行业；必须完全以当前模板内容为准。\n"
        "只返回 JSON 对象，不要输出 markdown、解释或注释。\n\n"
        f"模板标题：{spec.get('title') or spec.get('slug')}\n"
        f"模板标识：{spec.get('slug')}\n"
        f"布局类型：{kind}\n"
        f"目标记录数：{count}\n"
        f"模板文件：{_text(ctx.get('file_name') or spec.get('source') or '', 160)}\n\n"
        "字段列表：\n" + ("\n".join(field_lines) or "- （无）") + "\n\n"
        "模板结构上下文：\n" + (structure_lines or "- （无）") + "\n"
        + (f"\n预备场景说明：\n{scenario_fallback}\n" if scenario_fallback else "")
        + (f"\n预备通用规则：\n{rules_fallback}\n" if rules_fallback else "")
        + "\n请返回如下形状的 JSON 对象：\n"
        "{\n"
        '  "domain": "简短中文领域名（如：教育成绩、物流运单、医疗检验、财务报销、人力资源）",\n'
        '  "purpose": "模板用途一句话",\n'
        '  "review_focus": "该领域最需要独立审查关注的语义一致性点",\n'
        '  "field_hints": {"字段键": "该字段的含义、格式、单位、取值范围、枚举、与其他字段的关系"},\n'
        f'  "scenario": "生成 {count} 条记录时应覆盖的正常/边界/异常场景（条数必须匹配 {count}）",\n'
        '  "rules": "- 领域业务规则，每条一行，供生成与审查使用",\n'
        '  "constraints": [ {"type": "..."} ]\n'
        "}\n\n"
        "要求：\n"
        "- field_hints 必须覆盖上面每一个字段键，键名完全一致，说明要具体、可执行。\n"
        "- domain / purpose / review_focus / scenario / rules 必须非空，且彼此一致。\n"
        "- 所有人物、机构、号码等实体信息保持虚构，不要求真实可查个人信息。\n"
        "- 不要输出模板中不存在的字段。\n\n"
        "constraints 是可由程序确定性校验的硬约束；只有能从字段标签/样例/领域常识明确判断时才添加，"
        "不确定的关系不要编造，constraints 可以为空数组。允许的约束类型（字段名必须使用上面的字段键）：\n"
        "- {\"type\":\"required\",\"fields\":[\"a\",\"b\"]} 必填非空\n"
        "- {\"type\":\"range\",\"field\":\"score\",\"min\":0,\"max\":100} 数值范围（至少给 min 或 max）\n"
        "- {\"type\":\"enum\",\"field\":\"status\",\"values\":[\"正常\",\"异常\"]} 枚举取值\n"
        "- {\"type\":\"unique\",\"fields\":[\"student_no\"]} 跨记录不重复\n"
        "- {\"type\":\"regex\",\"field\":\"code\",\"pattern\":\"^[A-Z]{2}\\\\d{4}$\"} 整串正则匹配\n"
        "- {\"type\":\"formula\",\"target\":\"total\",\"expr\":\"chinese + math\",\"tolerance\":0.01} "
        "等式/公式，expr 仅支持字段键、数字、+ - * / 和括号\n"
        "- {\"type\":\"sum\",\"target\":\"total\",\"fields\":[\"a\",\"b\"],\"tolerance\":0.01} 求和\n"
        "- {\"type\":\"ratio\",\"target\":\"rate\",\"numerator\":\"a\",\"denominator\":\"b\",\"tolerance\":0.01} 比值\n"
        "- {\"type\":\"date_order\",\"earlier\":\"start_date\",\"later\":\"end_date\"} 日期先后\n"
        "- {\"type\":\"count\",\"field\":\"result\",\"equals\":\"异常\",\"min\":1,\"max\":3} 场景覆盖数量\n"
    )


def _repair_prompt(spec: dict, fields: list[str], labels: dict, template_context: dict | None,
                   previous: dict | None, errors: list[str], attempt: int) -> str:
    err_text = "\n".join(f"- {e}" for e in errors[:30])
    return (
        _analysis_prompt(spec, fields, labels, template_context)
        + f"\n上一次输出未通过校验（第 {attempt} 次修复），请修复以下问题后重新输出完整 JSON：\n"
        + err_text + "\n\n上一次输出：\n```json\n"
        + json.dumps(previous or {}, ensure_ascii=False) + "\n```\n"
    )


def validate_profile(profile, fields: list[str], labels: dict) -> tuple[dict | None, list[str]]:
    """Validate and normalize an analyzer profile; return (profile, errors)."""
    errors: list[str] = []
    if not isinstance(profile, dict):
        return None, ["分析结果必须是 JSON 对象"]
    domain = profile.get("domain")
    if not isinstance(domain, str) or not domain.strip():
        errors.append("domain 必须是非空字符串")
        domain = ""
    elif len(domain.strip()) > 40:
        errors.append("domain 不能超过 40 个字符")
    purpose = profile.get("purpose")
    if not isinstance(purpose, str) or not purpose.strip():
        errors.append("purpose 必须是非空字符串")
        purpose = ""
    review_focus = profile.get("review_focus")
    if not isinstance(review_focus, str) or not review_focus.strip():
        errors.append("review_focus 必须是非空字符串")
        review_focus = ""
    scenario = profile.get("scenario")
    if not isinstance(scenario, str) or not scenario.strip():
        errors.append("scenario 必须是非空字符串")
        scenario = ""
    rules = profile.get("rules")
    if not isinstance(rules, str) or not rules.strip():
        errors.append("rules 必须是非空字符串")
        rules = ""
    field_hints_raw = profile.get("field_hints")
    if not isinstance(field_hints_raw, dict):
        errors.append("field_hints 必须是对象")
        field_hints_raw = {}
    field_hints: dict[str, str] = {}
    for key in fields:
        hint = field_hints_raw.get(key)
        if not isinstance(hint, str) or not hint.strip():
            label = labels.get(key, key)
            errors.append(f"field_hints 缺少字段 {key}（{label}）的说明")
            continue
        if len(hint) > MAX_FIELD_HINT_CHARS:
            hint = hint[:MAX_FIELD_HINT_CHARS]
        field_hints[key] = hint.strip()
    constraints, c_errors = normalize_constraints(profile.get("constraints", []), fields)
    errors.extend(c_errors)
    for name, value in (("purpose", purpose), ("review_focus", review_focus),
                        ("scenario", scenario), ("rules", rules)):
        if len(value) > MAX_TEXT_CHARS:
            errors.append(f"{name} 超过 {MAX_TEXT_CHARS} 字符")
    if errors:
        return None, errors
    return {
        "domain": domain.strip(),
        "purpose": purpose.strip(),
        "review_focus": review_focus.strip(),
        "field_hints": field_hints,
        "scenario": scenario.strip(),
        "rules": rules.strip(),
        "constraints": constraints,
    }, []


def _call_llm(prompt: str, cfg: dict, temperature: float, kind: str, calls: list) -> str:
    local = copy.deepcopy(cfg)
    local.setdefault("llm", {})["temperature"] = temperature
    result = llm_client.chat(prompt, local, return_metadata=True)
    text = getattr(result, "text", "") or ""
    calls.append({
        "kind": kind,
        "prompt_chars": len(prompt),
        "response_chars": len(text),
        "finish_reason": getattr(result, "finish_reason", ""),
        "usage": getattr(result, "usage", None),
    })
    return text


def analyze_template(spec: dict, fields: list[str], labels: dict, out_dir: Path, *,
                     refresh: bool = False, template_context: dict | None = None,
                     cfg: dict | None = None) -> dict:
    """Return cached or freshly analyzed domain profile for one template."""
    out_dir.mkdir(parents=True, exist_ok=True)
    cache_path = out_dir / "domain_profile.json"
    context_hash = _context_hash(spec, fields, labels, template_context)
    if cache_path.is_file() and not refresh:
        try:
            cached = json.loads(cache_path.read_text(encoding="utf-8"))
            if (cached.get("schema") == PROFILE_SCHEMA
                    and cached.get("context_hash") == context_hash):
                normalized, errors = validate_profile(cached, fields, labels)
                if normalized and not errors:
                    result = dict(normalized)
                    result.update({
                        "schema": PROFILE_SCHEMA,
                        "prompt_version": cached.get("prompt_version", PROMPT_VERSION),
                        "context_hash": context_hash,
                        "model": cached.get("model", ""),
                        "prompt_hash": cached.get("prompt_hash", ""),
                        "generated_at": cached.get("generated_at", ""),
                        "attempts": cached.get("attempts", 0),
                        "calls": cached.get("calls", []),
                        "cache_used": True,
                    })
                    return result
        except Exception:  # noqa: BLE001 - corrupt cache falls through to regeneration
            pass

    if cfg is None:
        cfg = llm_client.load_config()
    llm_cfg = (cfg or {}).get("llm") or {}
    if not llm_cfg.get("configured"):
        raise RuntimeError("LLM 未配置（缺 base_url/model），无法自动分析模板领域")

    initial_prompt = _analysis_prompt(spec, fields, labels, template_context)
    prompt_hash = hashlib.sha256(initial_prompt.encode("utf-8")).hexdigest()
    calls: list[dict] = []
    errors: list[str] = []
    previous = None
    normalized = None
    attempts_used = 0
    for attempt in range(1, 4):
        attempts_used = attempt
        if attempt == 1:
            prompt = initial_prompt
            kind = "domain_analyze"
            temperature = 0.2
        else:
            prompt = _repair_prompt(spec, fields, labels, template_context,
                                    previous, errors, attempt - 1)
            kind = "domain_repair"
            temperature = 0.1
        text = _call_llm(prompt, cfg, temperature, kind, calls)
        parsed = llm_client.robust_json_parse(text)
        if parsed is None:
            errors = ["模型输出不是有效 JSON 对象"]
            previous = None
            continue
        previous = parsed
        normalized, errors = validate_profile(parsed, fields, labels)
        if normalized and not errors:
            break
    else:
        raise RuntimeError(
            f"{spec.get('slug')}: 领域分析在 {attempts_used} 次尝试后仍未通过校验；最后一次错误：\n"
            + "\n".join(errors[:30]))

    assert normalized is not None
    payload = {
        "schema": PROFILE_SCHEMA,
        "prompt_version": PROMPT_VERSION,
        "context_hash": context_hash,
        "model": llm_cfg.get("model", ""),
        "prompt_hash": prompt_hash,
        "generated_at": datetime.now().astimezone().isoformat(timespec="seconds"),
        "attempts": attempts_used,
        "calls": calls,
        **normalized,
    }
    tmp = cache_path.with_suffix(".json.tmp")
    tmp.write_text(json.dumps(payload, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
    tmp.replace(cache_path)
    result = dict(payload)
    result["cache_used"] = False
    return result


def merge_profile(spec: dict, profile: dict) -> None:
    """Apply a validated domain profile to a template spec in place."""
    spec["domain"] = profile["domain"]
    spec["purpose"] = profile.get("purpose", "")
    spec["review_focus"] = profile["review_focus"]
    spec["data_rules"] = {
        "field_hints": dict(profile.get("field_hints") or {}),
        "scenario": profile.get("scenario", ""),
        "rules": profile.get("rules", ""),
    }
    spec["constraints"] = list(profile.get("constraints") or [])
    spec["_domain_profile"] = profile


def public_profile_meta(profile: dict | None) -> dict:
    if not isinstance(profile, dict):
        return {}
    return {
        "domain": profile.get("domain"),
        "purpose": profile.get("purpose"),
        "model": profile.get("model"),
        "prompt_version": profile.get("prompt_version"),
        "prompt_hash": profile.get("prompt_hash"),
        "generated_at": profile.get("generated_at"),
        "attempts": profile.get("attempts"),
        "cache_used": profile.get("cache_used"),
        "constraints_count": len(profile.get("constraints") or []),
        "records_file": "domain_profile.json",
    }
