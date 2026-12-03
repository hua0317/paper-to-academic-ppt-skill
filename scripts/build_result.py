#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""build_result.py — 组装 /app/output 交付物与 result.json（最后一步）。

产出：
  result.json        含 case.json output_contract 声明的全部字段 + case_id
                     + status(success|partial|failed|undetermined|refused)
                     + sources + uncertainty + change_records
  evidence_map.json  页级证据映射（机器可读）
  evidence_map.md    页级证据映射（人读：页码-主张-图表-原文定位）
  deck.pptx / render/（PDF 与 PNG 预览）等工件副本（经 --include 显式指定）

status 判定：check_report 有 errors 或 deck 缺失 -> partial/failed 并逐条
写入 uncertainty；全部通过 -> success。任何无法由脚本填写的
output_contract 字段以 null 填入并在 uncertainty 中说明，禁止留空键。
"""
import argparse
import json
import os
import shutil
import sys

STATUS_VALUES = ("success", "partial", "failed", "undetermined", "refused")

FIELD_HINTS = [
    (("present", "slide", "deck", "ppt", "演示", "幻灯"), "deck"),
    (("evidence", "map", "映射", "溯源", "source"), "evidence"),
    (("render", "pdf", "preview", "预览", "导出"), "render"),
    (("note", "speaker", "讲稿", "备注", "script"), "notes"),
    (("gold", "金标准", "standard"), "gold"),
    (("plan", "outline", "大纲"), "plan"),
    (("check", "report", "核验", "verify"), "check"),
]


def autofill_contract_fields(field_keys, deck_ok, render_pdf):
    """把 contract 字段名映射到已产出工件。

    返回 (filled, missing)：filled={字段: 值}（仅含能映射且工件存在的），
    missing=[无法映射或工件缺失的字段]。纯函数，供 selfcheck 回归。
    """
    values = {
        "deck": "deck.pptx" if deck_ok else None,
        "evidence": ["evidence_map.json", "evidence_map.md"],
        "render": ("render/" + render_pdf) if render_pdf else None,
        "notes": ("deck.pptx 每页备注页（演讲者备注）"
                  if deck_ok else None),
        "gold": "evidence_map.md",
        "plan": "page_plan.json",
        "check": "check_report.json",
    }
    filled, missing = {}, []
    for k in field_keys:
        kl = k.lower()
        hit_kind = None
        for keys, kind in FIELD_HINTS:
            if any(kw in kl for kw in keys):
                hit_kind = kind
                break
        if hit_kind and values.get(hit_kind) is not None:
            filled[k] = values[hit_kind]
        else:
            missing.append(k)
    return filled, missing


def load_json(path, default=None):
    if path and os.path.isfile(path):
        try:
            with open(path, encoding="utf-8") as f:
                return json.load(f)
        except Exception:
            return default
    return default


def build_evidence_map(plan, brief):
    rows = []
    for slide in plan.get("slides") or []:
        if slide.get("action") in ("drop",):
            continue
        rows.append({
            "slide_id": slide.get("id"),
            "action": slide.get("action", "new"),
            "target_slide": slide.get("target_slide"),
            "claim": slide.get("title", ""),
            "layout": slide.get("layout", "content"),
            "figures": [os.path.basename(i.get("file", ""))
                        for i in slide.get("images") or []],
            "evidence": slide.get("evidence") or [],
            "notes_present": bool((slide.get("notes") or "").strip()),
        })
    return {"case_id": plan.get("case_id") or brief.get("case_id"),
            "slide_count": len(rows), "pages": rows}


def evidence_map_md(em):
    lines = ["# 页级证据映射", "",
             "| 页 | 主张 | 挂图 | 证据定位（类型/引用/页码） | 原文摘录 |",
             "", "|---|---|---|---|---|"]
    for p in em["pages"]:
        evs = "; ".join(
            "%s %s p.%s" % (e.get("type", "?"), e.get("ref", "?"),
                            e.get("page", "?"))
            for e in p["evidence"]) or "—"
        quotes = "；".join((e.get("quote") or "")[:60]
                           for e in p["evidence"] if e.get("quote")) or "—"
        cells = [(p["slide_id"] or ""), (p["claim"] or "")[:40],
                 ", ".join(p["figures"]) or "—", evs, quotes]
        cells = [c.replace("|", "\\|").replace("\n", " ") for c in cells]
        lines.append("| %s | %s | %s | %s | %s |" % tuple(cells))
    lines += ["", "> 本表由 build_result.py 依据 page_plan.json 自动生成；",
              "> 引用准确性由 deck_check.py 对照 captions.json/fulltext.md "
              "机器核验。"]
    return "\n".join(lines)


def main(argv=None):
    ap = argparse.ArgumentParser(description="组装交付与 result.json")
    ap.add_argument("--case", required=True, help="/input/case.json")
    ap.add_argument("--brief", help="brief.json")
    ap.add_argument("--plan", help="page_plan.json")
    ap.add_argument("--check", help="check_report.json")
    ap.add_argument("--build-log", help="build_log.json")
    ap.add_argument("--render-report", help="render_report.json")
    ap.add_argument("--outdir", required=True, default="/app/output")
    ap.add_argument("--include", action="append", default=[],
                    help="复制进 outdir 的工件（可多次）")
    ap.add_argument("--status", choices=STATUS_VALUES,
                    help="强制状态（默认按核验结果判定）")
    ap.add_argument("--extra", help="合并进 result.json 的额外字段 JSON")
    ap.add_argument("--note", action="append", default=[],
                    help="追加一条 change_record")
    args = ap.parse_args(argv)
    os.makedirs(args.outdir, exist_ok=True)

    case = load_json(args.case, {}) or {}
    brief = load_json(args.brief, {}) or {}
    plan = load_json(args.plan, {}) or {}
    check = load_json(args.check, {}) or {}
    blog = load_json(args.build_log, {}) or {}
    rreport = load_json(args.render_report, {}) or {}
    extra = load_json(args.extra, {}) or {}

    case_id = case.get("case_id") or brief.get("case_id") or "unknown"
    contract = case.get("output_contract") or {}
    if isinstance(contract, list):
        contract = {k: None for k in contract}
    fields = contract.get("fields") or contract.get("required") or contract \
        or {}

    # 证据映射
    em = build_evidence_map(plan, {**brief, "case_id": case_id})
    em_path = os.path.join(args.outdir, "evidence_map.json")
    with open(em_path, "w", encoding="utf-8") as f:
        json.dump(em, f, ensure_ascii=False, indent=2)
    with open(os.path.join(args.outdir, "evidence_map.md"), "w",
              encoding="utf-8") as f:
        f.write(evidence_map_md(em))

    # 复制工件
    artifacts = []
    for src in args.include:
        if os.path.isfile(src):
            dst = os.path.join(args.outdir, os.path.basename(src))
            if os.path.abspath(src) != os.path.abspath(dst):
                shutil.copy2(src, dst)
            artifacts.append(os.path.basename(src))
        elif os.path.isdir(src):
            base = os.path.basename(src.rstrip("/\\"))
            dst = os.path.join(args.outdir, base)
            if os.path.abspath(src) != os.path.abspath(dst):
                if os.path.isdir(dst):
                    shutil.rmtree(dst)
                shutil.copytree(
                    src, dst,
                    ignore=shutil.ignore_patterns(".*", "__pycache__"))
            artifacts.append(base + "/")
        else:
            extra.setdefault("_missing_includes", []).append(src)

    # status 判定
    uncertainty = []
    errors = check.get("errors") or []
    warns = check.get("warnings") or []
    deck_ok = any(a.endswith(".pptx") for a in artifacts) or \
        os.path.isfile(os.path.join(args.outdir, "deck.pptx"))
    if args.status:
        status = args.status
    elif not deck_ok:
        status = "failed"
        uncertainty.append("未生成可编辑演示文件（构建失败或模板不可用）")
    elif errors:
        status = "partial"
    elif not rreport.get("pdf"):
        status = "partial"
        uncertainty.append("未获得真实渲染 PDF（渲染器不可用或转换失败），"
                           "版面仅经结构核验")
    else:
        status = "success"
    uncertainty.extend("check: " + e for e in errors)
    uncertainty.extend("check: " + w for w in warns)
    uncertainty.extend("build: " + w for w in (blog.get("warnings") or []))
    for mi in extra.pop("_missing_includes", []):
        uncertainty.append("工件缺失：%s" % mi)

    change_records = []
    if blog.get("slides_written"):
        change_records.append({
            "step": "build",
            "detail": "pptx_build.py 生成/改写 %d 页（%s 模式）"
                      % (len(blog["slides_written"]),
                         blog.get("mode", "?")),
            "artifacts": [s["part"] for s in blog["slides_written"]]})
    if check:
        change_records.append({
            "step": "check",
            "detail": "deck_check.py：%d errors / %d warnings"
                      % (len(errors), len(warns))})
    if rreport.get("pdf"):
        change_records.append({
            "step": "render",
            "detail": "渲染 %d 页 PDF + %d 张 PNG 预览"
                      % (rreport.get("pdf_pages", 0),
                         len(rreport.get("previews") or []))})
    for n in args.note:
        change_records.append({"step": "agent", "detail": n})

    sources = list(brief.get("sources") or [])
    if not sources and case.get("materials"):
        sources = [m.get("path", str(m)) if isinstance(m, dict) else str(m)
                   for m in case["materials"]]

    # 版本记录（题面输出要求"渲染与版本记录：源文件、导出件、字体/模板
    # 和修改记录"）：源文件指纹、模板与起始 deck、字体清单、工具链
    def sha10(path):
        try:
            import hashlib
            h = hashlib.sha256()
            with open(path, "rb") as f:
                for blk in iter(lambda: f.read(65536), b""):
                    h.update(blk)
            return h.hexdigest()[:10]
        except OSError:
            return None

    src_files = brief.get("source_files") or case.get("materials") or []
    fingerprints = []
    for s in src_files:
        p = s.get("path") if isinstance(s, dict) else str(s)
        if p and os.path.isfile(p):
            fingerprints.append({"file": os.path.basename(p),
                                 "sha256_10": sha10(p),
                                 "bytes": os.path.getsize(p)})
    python_v = "%d.%d.%d" % sys.version_info[:3]
    version_record = {
        "toolchain": {"python": python_v,
                      "skill": "paper-to-academic-ppt",
                      "scripts": ["pdf_extract.py", "pptx_build.py",
                                  "pptx_render.py", "deck_check.py",
                                  "build_result.py"]},
        "template": brief.get("template"),
        "start_deck": brief.get("start_deck"),
        "renderer": rreport.get("renderer"),
        "fonts_used": (check or {}).get("fonts_used") or [],
        "fonts_missing_local": (check or {}).get("fonts_missing_local")
        or [],
        "source_fingerprints": fingerprints,
    }

    result = {
        "case_id": case_id,
        "status": status,
        "result": {
            "presentation": "deck.pptx" if deck_ok else None,
            "evidence_map": ["evidence_map.json", "evidence_map.md"],
            "render": {
                "pdf": os.path.basename(rreport["pdf"])
                if rreport.get("pdf") else None,
                "previews": len(rreport.get("previews") or []),
            },
            "slides": check.get("slides"),
            "slide_limit": brief.get("slide_limit"),
            "check_pass": check.get("pass"),
        },
        "artifacts": sorted(artifacts + ["evidence_map.json",
                                         "evidence_map.md"]),
        "sources": sources,
        "uncertainty": uncertainty,
        "change_records": change_records,
        "version_record": version_record,
    }
    # output_contract 字段对齐：先按字段名关键词映射到已产出的工件
    # 自动填充（并留痕），映射不上的置 null 并列入 uncertainty，
    # 由 Agent 落盘前补齐。
    field_keys = []
    if isinstance(fields, dict):
        field_keys = [k for k in fields if isinstance(k, str)]
    elif isinstance(fields, list):
        field_keys = [k for k in fields if isinstance(k, str)]
    render_pdf = os.path.basename(rreport["pdf"]) if rreport.get("pdf") \
        else None
    todo = [k for k in field_keys if k not in result]
    filled, missing = autofill_contract_fields(todo, deck_ok, render_pdf)
    result.update(filled)
    for k in todo:
        if k in missing:
            result[k] = None
            uncertainty.append(
                "output_contract 字段 %s 无法由脚本自动填写，"
                "需 Agent 按任务要求补充" % k)
    if filled:
        change_records.append({
            "step": "contract",
            "detail": "output_contract 字段按工件自动填充：%s"
                      % ", ".join(sorted(filled))})
    result.update(extra)
    result["uncertainty"] = uncertainty

    out_path = os.path.join(args.outdir, "result.json")
    with open(out_path, "w", encoding="utf-8") as f:
        json.dump(result, f, ensure_ascii=False, indent=2)
    print("OK: %s status=%s artifacts=%d uncertainty=%d"
          % (out_path, status, len(result["artifacts"]),
             len(uncertainty)))
    return 0


if __name__ == "__main__":
    sys.exit(main())
