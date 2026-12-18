#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Render template files from LLM-constructed, validated JSON records.

    python generate.py                 # reuse cached records.json; call LLM only if missing
    python generate.py --refresh-llm   # call the configured LLM and refresh records.json

Source templates stay untouched under ../文件库模板. Each configured template gets one
directory under ``<category>/<slug>/`` containing:

    template.<ext>   copy of the source template
    records.json     frozen LLM records + prompt/model/validation provenance
    mapping.json     field -> cell/paragraph mapping used by this script
    data.xlsx        ledger with one row per record (linked to its output file)
    output/          generated files
    report.json      record count, output sha256/size, read-back status and LLM/validation meta

Rendering is deterministic from records.json (fixed ZIP timestamps / XLSX core dates).
New files are synthetic; people, organisations and numbers are fictional.
"""
from __future__ import annotations

import argparse
import copy
import hashlib
import io
import json
import os
import re
import shutil
import zipfile
from datetime import datetime
from pathlib import Path

import openpyxl
from lxml import etree
from openpyxl.utils import column_index_from_string, get_column_letter

import llm_data
from office_templates import OFFICE_SOURCE_ROOT, OFFICE_TEMPLATES
from office_templates_batch2 import BATCH2_TEMPLATES
from templates import FIELD_LABELS, SYNTHETIC_NOTE, TEMPLATES

BASE_DIR = Path(__file__).resolve().parent
ROOT = Path(os.environ.get("ATF_TEMPLATE_OUTPUT_ROOT") or BASE_DIR).resolve()
SOURCE_ROOT = Path(
    os.environ.get("ATF_TEMPLATE_SOURCE_ROOT") or (BASE_DIR.parent / "文件库模板")
).resolve()
OFFICE_ALL_TEMPLATES = [*OFFICE_TEMPLATES, *BATCH2_TEMPLATES]
ALL_TEMPLATES = [*TEMPLATES, *OFFICE_ALL_TEMPLATES]
OFFICE_ROOT = SOURCE_ROOT / OFFICE_SOURCE_ROOT
LEGACY_INVENTORY_ROOTS = ("登记表模板", "报告单模板", "医院模板（三甲医院）")
FIXED_ZIP_DATE = (2026, 1, 1, 0, 0, 0)
FIXED_XLSX_DATE = "2026-01-01T00:00:00Z"
REFERENCE_DATE = "2026-12-17"

W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
XML_SPACE = "{http://www.w3.org/XML/1998/namespace}space"


# ---------------------------------------------------------------------------
# OOXML helpers
# ---------------------------------------------------------------------------

def _field_labels(spec: dict) -> dict:
    return {**FIELD_LABELS, **spec.get("field_labels", {})}


def _source_path(spec: dict) -> Path:
    base = SOURCE_ROOT / spec["source_root"] if spec.get("source_root") else SOURCE_ROOT
    return base / spec["source"]


def _render_value(template, ctx: dict):
    """Keep raw scalar when template is a single placeholder, else format text."""
    if not isinstance(template, str):
        return template
    m = re.fullmatch(r"\{([A-Za-z_][A-Za-z0-9_]*)\}", template)
    if m and m.group(1) in ctx:
        return ctx[m.group(1)]
    try:
        return template.format_map(ctx)
    except KeyError as exc:
        raise KeyError(f"mapping 缺少数据字段 {exc.args[0]}（模板 {template!r}）") from exc


def _set_paragraph_single(p, text: str):
    runs = p.findall(W + "r")
    if runs:
        run = runs[0]
        for extra in runs[1:]:
            p.remove(extra)
    else:
        run = etree.SubElement(p, W + "r")
    for child in list(run):
        if child.tag in (W + "t", W + "br", W + "tab", W + "cr"):
            run.remove(child)
    t = etree.SubElement(run, W + "t")
    t.text = text
    t.set(XML_SPACE, "preserve")


def _set_paragraph_text(p, text: str):
    lines = str(text).split("\n")
    _set_paragraph_single(p, lines[0])
    anchor = p
    for line in lines[1:]:
        new_p = copy.deepcopy(p)
        _set_paragraph_single(new_p, line)
        anchor.addnext(new_p)
        anchor = new_p


def _set_cell_text(tc, text: str):
    paras = tc.findall(W + "p")
    if not paras:
        p = etree.SubElement(tc, W + "p")
        paras = [p]
    first = paras[0]
    for extra in paras[1:]:
        tc.remove(extra)
    _set_paragraph_text(first, text)


def _write_zip_deterministic(entries: dict[str, bytes], target: Path):
    with zipfile.ZipFile(target, "w", zipfile.ZIP_DEFLATED) as zout:
        for name in sorted(entries):
            info = zipfile.ZipInfo(name, date_time=FIXED_ZIP_DATE)
            info.compress_type = zipfile.ZIP_DEFLATED
            info.external_attr = 0o600 << 16
            zout.writestr(info, entries[name])


def _normalize_ooxml_bytes(blob: bytes, target: Path):
    with zipfile.ZipFile(io.BytesIO(blob)) as zin:
        entries = {info.filename: zin.read(info.filename) for info in zin.infolist()}
    if "docProps/core.xml" in entries:
        core = entries["docProps/core.xml"].decode("utf-8")
        core = re.sub(
            r"(<dcterms:(?:created|modified)[^>]*>)[^<]*(</dcterms:(?:created|modified)>)",
            lambda m: m.group(1) + FIXED_XLSX_DATE + m.group(2), core)
        entries["docProps/core.xml"] = core.encode("utf-8")
    _write_zip_deterministic(entries, target)


def apply_docx(template: Path, target: Path, ops: list[dict], ctx: dict, index: int = 0):
    with zipfile.ZipFile(template) as zin:
        entries = {info.filename: zin.read(info.filename) for info in zin.infolist()}
    parser = etree.XMLParser(remove_blank_text=False)
    root = etree.fromstring(entries["word/document.xml"], parser)
    body = root.find(W + "body")
    if body is None:
        raise ValueError(f"docx 缺少 body：{template}")
    paragraphs = [el for el in body if el.tag == W + "p"]
    tables = [el for el in body if el.tag == W + "tbl"]
    for op in ops:
        kind = op["op"]
        if kind == "paragraph":
            idx = op["index"]
            if idx >= len(paragraphs):
                raise IndexError(f"段落索引越界 {idx} / {len(paragraphs)}：{template}")
            _set_paragraph_text(paragraphs[idx], str(_render_value(op["value"], ctx)))
        elif kind == "cell":
            ti, ri, ci = op["table"], op["row"], op["col"]
            rows = tables[ti].findall(W + "tr")
            cells = rows[ri].findall(W + "tc")
            _set_cell_text(cells[ci], str(_render_value(op["value"], ctx)))
        elif kind == "row":
            ti = op["table"]
            ri = op["start_row"] + index
            rows = tables[ti].findall(W + "tr")
            cells = rows[ri].findall(W + "tc")
            for ci_raw, tmpl in op["cells"].items():
                _set_cell_text(cells[int(ci_raw)], str(_render_value(tmpl, ctx)))
        else:
            raise ValueError(f"未知 docx op: {kind}")
    entries["word/document.xml"] = etree.tostring(
        root, encoding="UTF-8", xml_declaration=True, standalone=True)
    _write_zip_deterministic(entries, target)


def apply_xlsx(template: Path, target: Path, ops: list[dict], ctx: dict,
               row_ops: list[dict] | None = None, records: list[dict] | None = None):
    wb = openpyxl.load_workbook(template)
    for op in ops or []:
        if op["op"] != "cell":
            raise ValueError(f"未知 xlsx op: {op['op']}")
        ws = wb[op["sheet"]]
        ws[op["cell"]].value = _render_value(op["value"], ctx)
    for idx, rec in enumerate(records or []):
        for op in row_ops or []:
            ws = wb[op["sheet"]]
            row = op["start_row"] + idx
            row_ctx = {**rec, "row": idx, "sheet_row": row}
            for col, tmpl in op["columns"].items():
                ws.cell(row=row, column=column_index_from_string(col)).value = _render_value(tmpl, row_ctx)
    wb.properties.creator = "atf-template-generator"
    wb.properties.lastModifiedBy = "atf-template-generator"
    wb.properties.created = datetime(2026, 1, 1)
    wb.properties.modified = datetime(2026, 1, 1)
    buf = io.BytesIO()
    wb.save(buf)
    _normalize_ooxml_bytes(buf.getvalue(), target)


def _scan_fields(spec: dict) -> list[str]:
    used: list[str] = []

    def scan(value):
        if isinstance(value, str):
            for m in re.finditer(r"\{([A-Za-z_][A-Za-z0-9_]*)(?::[^}]*)?\}", value):
                key = m.group(1)
                if key not in used:
                    used.append(key)
        elif isinstance(value, dict):
            for item in value.values():
                scan(item)
        elif isinstance(value, list):
            for item in value:
                scan(item)

    scan(spec["filename"])
    scan(spec.get("ops", []))
    scan(spec.get("row_ops", []))
    return used


def _llm_fields(spec: dict) -> list[str]:
    derived = set(spec.get("derived_fields", []))
    if "field_order" in spec:
        fields = list(spec["field_order"])
    else:
        fields = _scan_fields(spec)
        for extra in spec.get("extra_fields", []):
            if extra not in fields:
                fields.append(extra)
    return [key for key in fields if key not in derived and key != "count"]


def _ledger_fields(spec: dict, records: list[dict]) -> list[str]:
    """Fields rendered or explicitly shown, in record order, minus display-only fields."""
    needed = set(_scan_fields(spec)) | set(spec.get("extra_fields", [])) | set(spec.get("ledger_extra", []))
    exclude = set(spec.get("ledger_exclude", []))
    ordered: list[str] = []
    for rec in records:
        for key in rec:
            if key in needed and key not in exclude and key not in ordered:
                ordered.append(key)
    return ordered


def write_ledger(path: Path, records: list[dict], output_names: list[str], fields: list[str],
                 labels: dict):
    target = path
    temp = target.with_name(f".{target.stem}.tmp{target.suffix}")
    wb = openpyxl.Workbook()
    ws = wb.worksheets[0]
    ws.title = "数据台账"
    headers = ["输出文件"] + [labels.get(key, key) for key in fields]
    ws.append(headers)
    for rec, out_name in zip(records, output_names):
        ws.append([out_name] + [rec.get(key) for key in fields])
    from openpyxl.styles import Font
    for cell in ws[1]:
        cell.font = Font(bold=True)
    ws.freeze_panes = "B2"
    for idx, header in enumerate(headers, start=1):
        ws.column_dimensions[get_column_letter(idx)].width = max(12, min(28, len(str(header)) * 2 + 4))
    wb.properties.creator = "atf-template-generator"
    wb.properties.created = datetime(2026, 1, 1)
    wb.properties.modified = datetime(2026, 1, 1)
    buf = io.BytesIO()
    wb.save(buf)
    _normalize_ooxml_bytes(buf.getvalue(), temp)
    _atomic_replace_or_keep(temp, target)


def verify_output(path: Path) -> dict:
    suffix = path.suffix.lower()
    if suffix == ".xlsx":
        wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
        try:
            rows = sum(ws.max_row or 0 for ws in wb.worksheets)
            return {"kind": "xlsx", "sheets": wb.sheetnames, "max_rows": rows}
        finally:
            wb.close()
    if suffix == ".docx":
        with zipfile.ZipFile(path) as z:
            root = etree.fromstring(z.read("word/document.xml"))
        text = "".join(root.itertext()).strip()
        return {"kind": "docx", "text_chars": len(text), "has_text": bool(text)}
    return {"kind": suffix.lstrip("."), "ok": True}


def sha256_file(path: Path) -> str:
    h = hashlib.sha256()
    with open(path, "rb") as fh:
        for chunk in iter(lambda: fh.read(65536), b""):
            h.update(chunk)
    return h.hexdigest()


# ---------------------------------------------------------------------------
# Build & inventory
# ---------------------------------------------------------------------------

def _try_replace_or_keep(temp: Path, target: Path) -> bool:
    """Replace target atomically; return False (keeping temp) when target is locked."""
    if target.exists() and not target.name.startswith("~$"):
        try:
            if sha256_file(temp) == sha256_file(target):
                temp.unlink(missing_ok=True)
                return True
        except OSError:
            pass
    try:
        os.replace(temp, target)
        return True
    except PermissionError:
        return False


def _atomic_replace_or_keep(temp: Path, target: Path):
    if _try_replace_or_keep(temp, target):
        return
    temp.unlink(missing_ok=True)
    raise RuntimeError(f"目标文件被占用，无法更新：{target}；请关闭 Office 后重新运行")


def _copy_template_if_changed(source: Path, template_path: Path):
    if template_path.exists():
        try:
            if sha256_file(source) == sha256_file(template_path):
                return
        except OSError:
            pass
    temp = template_path.with_name(f".{template_path.name}.tmp")
    shutil.copy2(source, temp)
    try:
        os.replace(temp, template_path)
    except PermissionError as exc:
        temp.unlink(missing_ok=True)
        raise RuntimeError(f"模板副本被占用，无法更新：{template_path}；请关闭 Office 后重新运行") from exc


def _render_to_target(target: Path, render_fn):
    temp = target.with_name(f".{target.stem}.tmp{target.suffix}")
    if temp.exists():
        temp.unlink()
    render_fn(temp)
    verify = verify_output(temp)
    actual, fallback = target, False
    if not _try_replace_or_keep(temp, target):
        alt = target.with_name(f"{target.stem}-新{target.suffix}")
        if not _try_replace_or_keep(temp, alt):
            temp.unlink(missing_ok=True)
            raise RuntimeError(f"目标文件被占用，无法更新：{target}；请关闭 Office 后重新运行")
        actual, fallback = alt, True
    info = {
        "sha256": sha256_file(actual),
        "size": actual.stat().st_size,
        "verify": verify,
    }
    if fallback:
        info["locked_fallback"] = True
        info["locked_target"] = target.name
        print(f"[warn] 目标文件被占用，已写入 {actual.name}；关闭 Office 后重跑会恢复 {target.name}")
    return info, actual


def build_template(spec: dict, *, refresh_llm: bool, auto_domain: bool = False) -> dict:
    source = _source_path(spec)
    if not source.is_file():
        raise FileNotFoundError(source)
    labels = _field_labels(spec)
    out_dir = ROOT / spec["category"] / spec["slug"]
    out_dir.mkdir(parents=True, exist_ok=True)
    template_name = "template" + source.suffix.lower()
    template_path = out_dir / template_name
    output_dir = out_dir / "output"
    output_dir.mkdir(parents=True, exist_ok=True)

    llm_fields = _llm_fields(spec)
    cache_used = (out_dir / "records.json").exists() and not refresh_llm
    template_context = spec.get("template_context")
    if not isinstance(template_context, dict):
        template_context = {
            "kind": "table" if spec.get("mode") == "multi" else "form",
            "file_name": source.name,
            "structure": [
                f"category={spec.get('category', '')}",
                f"mode={spec.get('mode', '')}",
                f"source={spec.get('source', '')}",
                f"fields={len(llm_fields)}",
            ],
        }
    records, llm_payload = llm_data.generate_records(
        spec, llm_fields, labels, out_dir, refresh=refresh_llm,
        auto_domain=auto_domain, template_context=template_context)
    if len(records) != spec["record_count"]:
        raise RuntimeError(f"{spec['slug']}: 记录数 {len(records)} != {spec['record_count']}")

    _copy_template_if_changed(source, template_path)

    outputs = []
    if spec["mode"] == "single":
        base_ctx = {"count": len(records)}
        for idx, rec in enumerate(records):
            ctx = {**rec, **base_ctx}
            name = spec["filename"].format_map(ctx)
            target = output_dir / name
            suffix = target.suffix.lower()
            if suffix == ".docx":
                render = lambda dest, c=ctx: apply_docx(template_path, dest, spec.get("ops", []), c)
            elif suffix == ".xlsx":
                render = lambda dest, c=ctx: apply_xlsx(template_path, dest, spec.get("ops", []), c)
            else:
                raise ValueError(f"不支持的输出格式：{target}")
            info, actual = _render_to_target(target, render)
            outputs.append({"file": f"output/{actual.name}", "record": idx + 1, **info})
        output_names = [item["file"].split("/")[-1] for item in outputs]
        ledger_records = records
    elif spec["mode"] == "multi":
        ctx = {**records[0], "count": len(records)}
        name = spec["filename"].format_map(ctx)
        target = output_dir / name
        suffix = target.suffix.lower()
        if suffix == ".docx":
            render = lambda dest: _apply_docx_multi(
                template_path, dest, spec.get("ops", []),
                {**records[0], "count": len(records)}, spec.get("row_ops", []), records)
        elif suffix == ".xlsx":
            render = lambda dest: apply_xlsx(
                template_path, dest, spec.get("ops", []), ctx,
                row_ops=spec.get("row_ops", []), records=records)
        else:
            raise ValueError(f"不支持的输出格式：{target}")
        info, actual = _render_to_target(target, render)
        outputs.append({"file": f"output/{actual.name}", "records": len(records), **info})
        output_names = [actual.name] * len(records)
        ledger_records = records
    else:
        raise ValueError(f"未知 mode：{spec['mode']}")

    expected = {item["file"].split("/")[-1] for item in outputs}
    for stale in output_dir.iterdir():
        if stale.is_file() and stale.name not in expected and not stale.name.startswith("~$"):
            try:
                stale.unlink()
            except PermissionError:
                pass

    fields = _ledger_fields(spec, records)
    write_ledger(out_dir / "data.xlsx", ledger_records, output_names, fields, labels)

    profile_file = "domain_profile.json" if (out_dir / "domain_profile.json").is_file() else ""
    mapping = {
        "slug": spec["slug"], "title": spec["title"], "category": spec["category"],
        "domain": spec.get("domain", ""), "purpose": spec.get("purpose", ""),
        "domain_profile": profile_file,
        "source_root": spec.get("source_root", ""),
        "mode": spec["mode"], "source": spec["source"], "template": template_name,
        "filename": spec["filename"], "data_source": "llm",
        "fields": [{"key": key, "label": labels.get(key, key)} for key in fields],
        "operations": spec.get("ops", []),
        "row_operations": spec.get("row_ops", []),
        "synthetic_note": SYNTHETIC_NOTE,
    }
    (out_dir / "mapping.json").write_text(
        json.dumps(mapping, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")

    report = {
        "slug": spec["slug"], "title": spec["title"], "category": spec["category"],
        "domain": spec.get("domain", ""), "purpose": spec.get("purpose", ""),
        "domain_profile": profile_file, "source_root": spec.get("source_root", ""),
        "mode": spec["mode"], "source": spec["source"],
        "template": {"path": template_name, "sha256": sha256_file(template_path),
                     "size": template_path.stat().st_size},
        "record_count": len(records),
        "outputs": outputs,
        "ledger": "data.xlsx",
        "data_source": "llm",
        "llm": llm_data.public_meta(llm_payload),
        "synthetic_note": SYNTHETIC_NOTE,
    }
    (out_dir / "report.json").write_text(
        json.dumps(report, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
    return {
        "slug": spec["slug"], "title": spec["title"], "category": spec["category"],
        "domain": spec.get("domain", ""), "purpose": spec.get("purpose", ""),
        "source_root": spec.get("source_root", ""),
        "mode": spec["mode"], "source": spec["source"],
        "dir": f"{spec['category']}/{spec['slug']}",
        "template": f"{spec['category']}/{spec['slug']}/{template_name}",
        "records": f"{spec['category']}/{spec['slug']}/records.json",
        "mapping": f"{spec['category']}/{spec['slug']}/mapping.json",
        "ledger": f"{spec['category']}/{spec['slug']}/data.xlsx",
        "report": f"{spec['category']}/{spec['slug']}/report.json",
        "outputs": [f"{spec['category']}/{spec['slug']}/{o['file']}" for o in outputs],
        "record_count": len(records),
        "_cache_used": cache_used,
    }


def _apply_docx_multi(template: Path, target: Path, header_ops: list[dict], ctx: dict,
                      row_ops: list[dict], records: list[dict]):
    """Apply header ops once and row ops for every record in one XML pass."""
    with zipfile.ZipFile(template) as zin:
        entries = {info.filename: zin.read(info.filename) for info in zin.infolist()}
    parser = etree.XMLParser(remove_blank_text=False)
    root = etree.fromstring(entries["word/document.xml"], parser)
    body = root.find(W + "body")
    paragraphs = [el for el in body if el.tag == W + "p"]
    tables = [el for el in body if el.tag == W + "tbl"]
    for op in header_ops:
        kind = op["op"]
        if kind == "paragraph":
            _set_paragraph_text(paragraphs[op["index"]], str(_render_value(op["value"], ctx)))
        elif kind == "cell":
            rows = tables[op["table"]].findall(W + "tr")
            cells = rows[op["row"]].findall(W + "tc")
            _set_cell_text(cells[op["col"]], str(_render_value(op["value"], ctx)))
        else:
            raise ValueError(f"未知 docx header op: {kind}")
    for idx, rec in enumerate(records):
        row_ctx = {**rec, "count": len(records)}
        for op in row_ops:
            if op["op"] != "row":
                raise ValueError(f"未知 docx row op: {op['op']}")
            ri = op["start_row"] + idx
            rows = tables[op["table"]].findall(W + "tr")
            cells = rows[ri].findall(W + "tc")
            for ci_raw, tmpl in op["cells"].items():
                _set_cell_text(cells[int(ci_raw)], str(_render_value(tmpl, row_ctx)))
    entries["word/document.xml"] = etree.tostring(
        root, encoding="UTF-8", xml_declaration=True, standalone=True)
    _write_zip_deterministic(entries, target)


def _fingerprint(path: Path) -> str | None:
    suffix = path.suffix.lower()
    try:
        if suffix == ".xlsx":
            wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
            try:
                chunks = []
                for ws in wb.worksheets:
                    for row in ws.iter_rows(values_only=True):
                        chunks.append("|".join("" if v is None else str(v).strip() for v in row))
                return hashlib.sha1("\n".join(chunks).encode("utf-8")).hexdigest()
            finally:
                wb.close()
        if suffix == ".docx":
            with zipfile.ZipFile(path) as z:
                root = etree.fromstring(z.read("word/document.xml"))
            text = re.sub(r"\s+", "", "".join(root.itertext()))
            return hashlib.sha1(text.encode("utf-8")).hexdigest()
    except Exception:
        return None
    return None


def build_inventory(generated: list[dict]) -> dict:
    gen_by_source = {item["source"]: item for item in generated if not item.get("source_root")}
    files = []
    fingerprints: dict[str, list[str]] = {}
    paths = []
    for root_name in LEGACY_INVENTORY_ROOTS:
        root_dir = SOURCE_ROOT / root_name
        if root_dir.is_dir():
            paths.extend(p for p in root_dir.rglob("*") if p.is_file())
    for path in sorted(paths):
        rel = path.relative_to(SOURCE_ROOT).as_posix()
        suffix = path.suffix.lower()
        name = path.name
        if name.startswith("~$"):
            status = "temp"
        elif rel in gen_by_source:
            status = "generated"
        elif suffix in (".xls", ".doc"):
            status = "legacy_format"
        elif rel.startswith("医院模板（三甲医院）/"):
            status = "reference"
        else:
            status = "available_unmapped"
        entry = {"path": rel, "format": suffix.lstrip("."), "size": path.stat().st_size, "status": status}
        if status == "generated":
            entry["output_dir"] = gen_by_source[rel]["dir"]
        files.append(entry)
        fp = _fingerprint(path)
        if fp:
            fingerprints.setdefault(fp, []).append(rel)
    duplicate_groups = [group for group in fingerprints.values() if len(group) > 1]
    dup_map = {}
    for group in duplicate_groups:
        for rel in group:
            dup_map[rel] = [other for other in group if other != rel]
    for entry in files:
        if entry["path"] in dup_map:
            entry["same_content_as"] = dup_map[entry["path"]]
    counts: dict[str, int] = {}
    for entry in files:
        counts[entry["status"]] = counts.get(entry["status"], 0) + 1
    return {
        "summary": {"file_count": len(files), "by_status": counts},
        "files": files,
        "duplicate_groups": duplicate_groups,
    }


def build_office_corpus_summary() -> dict:
    """Lightweight summary of the huge office Excel corpus (no workbook parsing)."""
    if not OFFICE_ROOT.is_dir():
        return {}
    ext_counts: dict[str, int] = {}
    top_counts: dict[str, int] = {}
    total = 0
    for dirpath, _dirnames, filenames in os.walk(OFFICE_ROOT):
        rel_parts = Path(dirpath).relative_to(OFFICE_ROOT).parts
        top = rel_parts[0] if rel_parts else "."
        for name in filenames:
            total += 1
            ext = Path(name).suffix.lower().lstrip(".") or "(none)"
            ext_counts[ext] = ext_counts.get(ext, 0) + 1
            top_counts[top] = top_counts.get(top, 0) + 1
    return {
        "source_root": OFFICE_SOURCE_ROOT,
        "file_count": total,
        "excel_file_count": sum(ext_counts.get(e, 0) for e in ("xlsx", "xls", "xlsm", "xlt", "xltx", "et")),
        "by_extension": dict(sorted(ext_counts.items(), key=lambda kv: (-kv[1], kv[0]))),
        "by_top_directory": dict(sorted(top_counts.items(), key=lambda kv: (-kv[1], kv[0]))),
        "selected_template_count": len(OFFICE_ALL_TEMPLATES),
        "selection_note": "仅选取无图表/图片/VBA 的清晰 .xlsx 表单模板作为首批可验证样例；其余模板未自动纳入。",
    }


def _prune_stale_dirs():
    configured: dict[str, set[str]] = {}
    for spec in ALL_TEMPLATES:
        configured.setdefault(spec["category"], set()).add(spec["slug"])
    for category, slugs in configured.items():
        cat_dir = ROOT / category
        if not cat_dir.exists():
            continue
        for sub in cat_dir.iterdir():
            if sub.is_dir() and sub.name not in slugs:
                shutil.rmtree(sub)


def main():
    parser = argparse.ArgumentParser(description="用 LLM 构造并校验记录，再渲染模板文件")
    parser.add_argument("--refresh-llm", action="store_true",
                        help="忽略 records.json 缓存，重新调用配置的 LLM 生成并校验")
    parser.add_argument("--source-root", default=os.environ.get("ATF_TEMPLATE_SOURCE_ROOT")
                        or str(BASE_DIR.parent / "文件库模板"),
                        help="模板源目录（包含 登记表模板/、报告单模板/ 等）")
    parser.add_argument("--output-root", default=os.environ.get("ATF_TEMPLATE_OUTPUT_ROOT")
                        or str(BASE_DIR),
                        help="生成产物输出目录")
    parser.add_argument("--only", default="",
                        help="逗号分隔的 slug 或 category/slug，仅处理这些已配置模板")
    parser.add_argument("--auto-domain", action="store_true",
                        help="强制调用 LLM 分析每个模板的领域并覆盖其领域规则")
    args = parser.parse_args()

    global ROOT, SOURCE_ROOT, OFFICE_ROOT
    ROOT = Path(args.output_root).resolve()
    SOURCE_ROOT = Path(args.source_root).resolve()
    OFFICE_ROOT = SOURCE_ROOT / OFFICE_SOURCE_ROOT
    if not SOURCE_ROOT.is_dir():
        parser.error(f"source root does not exist: {SOURCE_ROOT}")
    ROOT.mkdir(parents=True, exist_ok=True)

    _prune_stale_dirs()
    templates = ALL_TEMPLATES
    if args.only.strip():
        wanted = {item.strip() for item in args.only.split(",") if item.strip()}
        templates = [
            spec for spec in ALL_TEMPLATES
            if spec["slug"] in wanted or f"{spec['category']}/{spec['slug']}" in wanted
        ]
        if not templates:
            parser.error(f"--only matched no configured template: {args.only}")
    generated = []
    failures = []
    llm_model = ""
    for spec in templates:
        try:
            item = build_template(spec, refresh_llm=args.refresh_llm,
                                  auto_domain=args.auto_domain)
        except Exception as exc:  # noqa: BLE001 - 单个模板失败时继续处理其余模板，保留已生成缓存
            failures.append(f"{spec['category']}/{spec['slug']}: {exc}")
            print(f"[fail] {spec['category']}/{spec['slug']}: {exc}")
            continue
        cache_used = bool(item.pop("_cache_used", False))
        generated.append(item)
        report = json.loads((ROOT / item["report"]).read_text(encoding="utf-8"))
        meta = report.get("llm") or {}
        llm_model = llm_model or str(meta.get("model") or "")
        print(f"[ok] {item['category']}/{item['slug']}: {item['record_count']} records -> "
              f"{len(item['outputs'])} file(s) [{meta.get('model') or '?'}, "
              f"{'cache' if cache_used else 'llm'}, attempts={meta.get('attempts')}]")
    if failures:
        print("\n未完成模板：\n" + "\n".join(failures))
        return 1

    inventory = build_inventory(generated)
    office_corpus = build_office_corpus_summary()
    summary_formats: dict[str, int] = {}
    for item in generated:
        for out in item["outputs"]:
            ext = Path(out).suffix.lower().lstrip(".")
            summary_formats[ext] = summary_formats.get(ext, 0) + 1
    categories = sorted({t["category"] for t in generated})
    domains = sorted({t["domain"] for t in generated if t.get("domain")})
    index = {
        "schema": "atf.template-samples/v1",
        "reference_date": REFERENCE_DATE,
        "synthetic_note": SYNTHETIC_NOTE,
        "source_root": str(SOURCE_ROOT),
        "data_source": "llm",
        "summary": {
            "template_count": len(generated),
            "output_file_count": sum(len(item["outputs"]) for item in generated),
            "record_count": sum(item["record_count"] for item in generated),
            "by_category": {cat: sum(1 for t in generated if t["category"] == cat)
                            for cat in categories},
            "by_domain": {dom: sum(1 for t in generated if t.get("domain") == dom)
                          for dom in domains},
            "by_format": summary_formats,
            "llm_model": llm_model,
        },
        "templates": generated,
        "source_inventory": inventory,
        "office_corpus": office_corpus,
    }
    (ROOT / "index.json").write_text(
        json.dumps(index, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
    print(f"[ok] {len(generated)} templates, {index['summary']['output_file_count']} output files, "
          f"{index['summary']['record_count']} records; inventory "
          f"{inventory['summary']['file_count']} source files; office corpus "
          f"{office_corpus.get('file_count', 0)} files")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
