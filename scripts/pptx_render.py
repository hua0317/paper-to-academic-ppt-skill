#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""pptx_render.py — 把 PPTX 渲染为 PDF + 逐页 PNG 预览（真实渲染验证）。

渲染器探测顺序：
1. 环境变量 OFFICE_RENDERER（若 environment/resources.yaml 指明了渲染命令）；
2. soffice / libreoffice（LibreOffice headless）；
3. unoconv。
三者皆缺时退出码 3，由调用方在 result.json 的 uncertainty 如实记录
"无法本地渲染"，不得伪造预览。

用法：
python3 pptx_render.py --deck /app/output/deck.pptx \
    --outdir /app/output/render --dpi 120
"""
import argparse
import json
import os
import re
import shutil
import subprocess
import sys


def which(name):
    return shutil.which(name)


def run(cmd, timeout=300, env=None):
    try:
        p = subprocess.run(cmd, capture_output=True, timeout=timeout,
                           env=env)
        return p.returncode, p.stdout, p.stderr
    except (OSError, subprocess.TimeoutExpired) as exc:
        return 127, b"", str(exc).encode()


RESOURCES_CANDIDATES = (
    os.environ.get("RESOURCES_YAML", ""),
    "/input/environment/resources.yaml",
    "environment/resources.yaml",
    "/app/environment/resources.yaml",
    "/app/work/environment/resources.yaml",
)


def renderer_from_resources(warnings):
    """从 environment/resources.yaml 探测渲染器命令（无 yaml 库，行扫描）。

    匹配含 office-renderer/soffice/libreoffice 的行中的可执行路径或命令名。
    """
    for cand in RESOURCES_CANDIDATES:
        if not cand or not os.path.isfile(cand):
            continue
        try:
            with open(cand, encoding="utf-8", errors="replace") as f:
                text = f.read()
        except OSError:
            continue
        for line in text.splitlines():
            low = line.lower()
            if not any(k in low for k in
                       ("office-renderer", "soffice", "libreoffice")):
                continue
            # 提取行内第一个可执行路径或裸命令名
            for m in re.finditer(r"(/[\w\-\./]+(?:soffice|libreoffice)[\w\-\.]*)",
                                 line):
                if os.path.isfile(m.group(1)):
                    return m.group(1)
            m = re.search(r"\b(soffice|libreoffice)\b", low)
            if m and which(m.group(1)):
                return which(m.group(1))
        warnings.append("resources.yaml 提到渲染器但未解析到可执行路径：%s"
                        % cand)
    return None


def _common_install_paths():
    """各平台 LibreOffice 常见安装位置（PATH 未命中时逐个探测）。"""
    cands = []
    if os.name == "nt":
        pf = [os.environ.get("ProgramFiles"),
              os.environ.get("ProgramFiles(x86)"),
              os.environ.get("LocalAppData", "").rsplit(os.sep, 1)[0]
              if os.environ.get("LocalAppData") else None]
        for base in [p for p in pf if p]:
            cands.append(os.path.join(
                base, "LibreOffice", "program", "soffice.exe"))
            cands.append(os.path.join(
                base, "LibreOffice 24", "program", "soffice.exe"))
            cands.append(os.path.join(
                base, "LibreOffice 7.6", "program", "soffice.exe"))
        cands.append(os.path.join(
            os.environ.get("LOCALAPPDATA", ""),
            "Programs", "LibreOffice", "program", "soffice.exe"))
    else:
        for d in ("/usr/bin", "/usr/local/bin", "/opt/homebrew/bin"):
            cands.append(os.path.join(d, "soffice"))
            cands.append(os.path.join(d, "libreoffice"))
        cands.append("/opt/libreoffice/program/soffice")
        cands.append("/Applications/LibreOffice.app/Contents/MacOS/soffice")
    return [c for c in cands if c and os.path.isfile(c)]


def find_renderer(warnings=None):
    warnings = warnings if warnings is not None else []
    cand = os.environ.get("OFFICE_RENDERER")
    if cand and os.path.isfile(cand):
        return cand
    if cand and which(cand):
        return which(cand)
    for name in ("soffice", "soffice.exe", "libreoffice", "unoconv"):
        p = which(name)
        if p:
            return p
    for p in _common_install_paths():
        return p                      # PATH 未命中但已安装
    r = renderer_from_resources(warnings)
    if r:
        return r
    if os.name == "nt":
        warnings.append("Windows 下可让 Agent 设置 "
                        "OFFICE_RENDERER=<soffice.exe 完整路径> 后重跑本脚本")
    return None


def pdf_pages(pdf_path):
    if which("pdfinfo"):
        rc, out, _ = run([which("pdfinfo"), pdf_path])
        if rc == 0:
            m = re.search(rb"^Pages:\s*(\d+)", out, re.M)
            if m:
                return int(m.group(1))
    try:  # 简易回退：数 /Type /Page
        with open(pdf_path, "rb") as f:
            data = f.read()
        return len(re.findall(rb"/Type\s*/Page[^s]", data))
    except Exception:
        return 0


def main(argv=None):
    ap = argparse.ArgumentParser(description="PPTX 渲染验证")
    ap.add_argument("--deck", required=True)
    ap.add_argument("--outdir", required=True)
    ap.add_argument("--dpi", type=int, default=120)
    ap.add_argument("--report", help="render_report.json 输出路径")
    args = ap.parse_args(argv)
    os.makedirs(args.outdir, exist_ok=True)
    report = {"deck": args.deck, "renderer": None, "pdf": None,
              "pdf_pages": 0, "previews": [], "warnings": []}

    if not os.path.isfile(args.deck):
        print("RENDER-ERROR: deck 不存在：%s" % args.deck, file=sys.stderr)
        return 2

    renderer = find_renderer(report["warnings"])
    if not renderer:
        report["warnings"].append(
            "无可用 Office 渲染器（soffice/libreoffice/OFFICE_RENDERER "
            "均缺失）；未生成渲染预览")
        if args.report:
            with open(args.report, "w", encoding="utf-8") as f:
                json.dump(report, f, ensure_ascii=False, indent=2)
        print("RENDER-UNAVAILABLE: no office renderer found",
              file=sys.stderr)
        return 3

    report["renderer"] = renderer
    # LibreOffice 转换（独立 profile 放系统临时目录，避免污染交付目录）
    import tempfile
    env = dict(os.environ)
    pdf_name = os.path.splitext(os.path.basename(args.deck))[0] + ".pdf"
    pdf_path = os.path.join(args.outdir, pdf_name)
    if os.path.basename(renderer).lower().startswith("unoconv"):
        # unoconv 语法不同：-f pdf -o <outdir>
        rc, out, err = run([renderer, "-f", "pdf", "-o",
                            args.outdir, args.deck],
                           timeout=300, env=env)
    else:
        profile = os.path.join(tempfile.mkdtemp(prefix="lo_profile_"))
        rc, out, err = run([
            renderer, "--headless", "--norestore",
            "-env:UserInstallation=file://%s" % profile.replace(os.sep, "/"),
            "--convert-to", "pdf", "--outdir", args.outdir, args.deck],
            timeout=300, env=env)
    if rc != 0 or not os.path.isfile(pdf_path):
        report["warnings"].append(
            "渲染失败 rc=%s: %s" % (rc, err.decode("utf-8",
                                                  "replace")[:300]))
        if args.report:
            with open(args.report, "w", encoding="utf-8") as f:
                json.dump(report, f, ensure_ascii=False, indent=2)
        print("RENDER-ERROR: conversion failed", file=sys.stderr)
        return 4

    report["pdf"] = pdf_path
    report["pdf_pages"] = pdf_pages(pdf_path)

    # 逐页 PNG 预览
    if which("pdftoppm"):
        rc, _o, err = run([which("pdftoppm"), "-png", "-r",
                           str(args.dpi), pdf_path,
                           os.path.join(args.outdir, "slide")],
                          timeout=300)
        if rc == 0:
            report["previews"] = sorted(
                f for f in os.listdir(args.outdir)
                if f.startswith("slide") and f.endswith(".png"))
        else:
            report["warnings"].append("pdftoppm 失败：%s"
                                      % err.decode("utf-8",
                                                   "replace")[:200])
    else:
        report["warnings"].append("pdftoppm 缺失：仅 PDF，无 PNG 预览")

    if args.report:
        with open(args.report, "w", encoding="utf-8") as f:
            json.dump(report, f, ensure_ascii=False, indent=2)
    print("OK: pdf=%s pages=%d previews=%d"
          % (pdf_path, report["pdf_pages"], len(report["previews"])))
    return 0


if __name__ == "__main__":
    sys.exit(main())
