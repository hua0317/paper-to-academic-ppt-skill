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


def find_renderer():
    cand = os.environ.get("OFFICE_RENDERER")
    if cand and os.path.isfile(cand):
        return cand
    for name in ("soffice", "libreoffice"):
        p = which(name)
        if p:
            return p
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

    renderer = find_renderer()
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
    profile = os.path.join(tempfile.mkdtemp(prefix="lo_profile_"))
    rc, out, err = run([
        renderer, "--headless", "--norestore",
        "-env:UserInstallation=file://%s" % profile.replace(os.sep, "/"),
        "--convert-to", "pdf", "--outdir", args.outdir, args.deck],
        timeout=300, env=env)
    pdf_name = os.path.splitext(os.path.basename(args.deck))[0] + ".pdf"
    pdf_path = os.path.join(args.outdir, pdf_name)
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
