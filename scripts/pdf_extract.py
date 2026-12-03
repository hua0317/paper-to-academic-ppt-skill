#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""pdf_extract.py — 论文 PDF 的一次性确定性提取（文本/图表题注/位图/页面预览）。

优先使用 poppler（pdftotext/pdfimages/pdfinfo/pdftoppm）；poppler 缺失时
回退 PyMuPDF（若环境已安装）；两者皆缺时如实报错退出码 3。

输出（--out 目录，默认 /app/work/extract）：
  digest.md        启发式速览（首页+章节索引+结论段，先读定位省预算）
  fulltext.md      全文，含 <!-- pN --> 页码锚点（供证据定位引用）
  captions.json    [{"kind","label","page","caption"}] 图/表题注清单
  images/          PDF 内嵌位图 p{页}-{序号}.png（含 images.json 尺寸表）
  pages/           前 --max-pages 页整页 PNG 预览（150dpi，供目视核对图形）
  meta.json        页数、加密标志、文字层标志、工具版本、警告

同时在 --output（默认 /app/output）写入 stub result.json（仅当不存在时，
防预算耗尽无交付；绝不覆盖已有结果）。
"""
import argparse
import json
import os
import re
import shutil
import subprocess
import sys

CAPTION_RES = [
    # 英文图题：Figure 2: / Fig. 2. / Figure S1.
    ("figure", re.compile(
        r"^\s*((?:Fig(?:ure)?\.?\s*S?\d+)\s*[\.:。]\s*.{0,400})",
        re.M | re.I)),
    # 中文图题：图4 不同处理下的…… / 图 2-3：……
    ("figure", re.compile(
        r"^\s*((?:图\s*S?[\d\-－\.]+)\s*[\.:、．。]?\s*[一-鿿].{0,400})",
        re.M)),
    # 英文表题：Table 1: / Table S2.
    ("table", re.compile(
        r"^\s*((?:Table\s*S?\d+)\s*[\.:。]\s*.{0,400})", re.M | re.I)),
    # 中文表题：表1 ……
    ("table", re.compile(
        r"^\s*((?:表\s*S?[\d\-－\.]+)\s*[\.:、．。]?\s*[一-鿿].{0,400})",
        re.M)),
]

LABEL_RE = re.compile(r"^((?:Fig(?:ure)?\.?|Table|图|表)\s*S?[\d\-－\.]+)",
                      re.I)


def parse_pdfimages_list(listing):
    """解析 `pdfimages -list` 输出 → [(page, type), ...]，按行序。

    列：page num type width height color comp bpc enc interp ...
    纯函数，供单元测试（2026-12-02 曾出现 num 误作 page 的缺陷）。
    """
    rows = []
    for line in listing.splitlines():
        m = re.match(r"\s*(\d+)\s+(\d+)\s+(\w+)", line)
        if m:
            rows.append((int(m.group(1)), m.group(3)))
    return rows


def run(cmd, timeout=240):
    try:
        p = subprocess.run(cmd, capture_output=True, timeout=timeout)
        return p.returncode, p.stdout, p.stderr
    except (OSError, subprocess.TimeoutExpired) as exc:
        return 127, b"", str(exc).encode()


def which(name):
    return shutil.which(name)


def normalize_text(t):
    """连字/Unicode 减号归一化，避免引用比对假阴性。"""
    return (t.replace("ﬁ", "fi").replace("ﬂ", "fl")
             .replace("ﬀ", "ff").replace("ﬃ", "ffi")
             .replace("−", "-").replace("–", "-")
             .replace("’", "'").replace("“", '"').replace("”", '"'))


def png_size(path):
    try:
        with open(path, "rb") as f:
            head = f.read(24)
        if head[:8] == b"\x89PNG\r\n\x1a\n":
            import struct
            w, h = struct.unpack(">II", head[16:24])
            return int(w), int(h)
    except Exception:
        pass
    return None


HEADING_RE = re.compile(
    r"^\s{0,4}((?:\d+(?:\.\d+){0,2}[\.、]?\s+|[IVX]{1,4}[\.、]\s+)?"
    r"(?:abstract|introduction|background|related\s+work|preliminar\w*|"
    r"method\w*|approach|model|architecture|experiments?\w*|results?\w*|"
    r"discussion|conclusions?\w*|摘要|引言|背景|相关工作|方法|模型|实验|"
    r"结果|讨论|结论)[^\n]{0,50})\s*$",
    re.M | re.I)


def write_digest(page_texts, outdir):
    """生成启发式速览 digest.md：首页 + 章节索引 + 结论段节选。

    仅为快速定位服务（节省模型阅读预算）；证据引用仍以 fulltext.md
    的 <!-- pN --> 页码为准。
    """
    if not page_texts:
        return
    first = page_texts[0][1][:3000]
    headings = []
    for page, text in page_texts:
        for m in HEADING_RE.finditer(normalize_text(text)):
            h = re.sub(r"\s+", " ", m.group(1)).strip()
            # 排除正文误匹配：真标题不含引用标记、不以句点结尾
            if 4 < len(h) < 70 and "[" not in h and not h.endswith("."):
                headings.append((page, h))
    seen, idx = set(), []
    for page, h in headings:
        k = h.lower()
        if k not in seen:
            seen.add(k)
            idx.append((page, h))
    concl = ""
    joined = "".join("\n<!-- p%d -->\n%s" % (p, t) for p, t in page_texts)
    nj = normalize_text(joined)
    matches = list(HEADING_RE.finditer(nj))
    for i, m in enumerate(matches):
        if re.search(r"conclusion|结论", m.group(1), re.I):
            start = m.end()
            end = matches[i + 1].start() if i + 1 < len(matches) \
                else start + 2500
            concl = nj[start:end].strip()[:2500]
            break
    lines = ["# 论文速览（启发式生成，仅供快速定位）", "",
             "> 证据引用一律以 fulltext.md 的 <!-- pN --> 页码为准；",
             "> 本文件可能漏识别非常规标题格式。", "",
             "## 首页（题目/摘要）", "", first, "",
             "## 章节标题索引（页码）", ""]
    lines += ["- p%d：%s" % (p, h) for p, h in idx[:40]] or ["- （未识别）"]
    if concl:
        lines += ["", "## 结论段节选", "", concl]
    with open(os.path.join(outdir, "digest.md"), "w", encoding="utf-8") \
            as f:
        f.write("\n".join(lines))


def extract_captions(page_texts):
    caps = []
    seen = set()
    for page, text in page_texts:
        text = normalize_text(text)
        for kind, rx in CAPTION_RES:
            for m in rx.finditer(text):
                cap = re.sub(r"\s+", " ", m.group(1)).strip()
                lm = LABEL_RE.match(cap)
                label = lm.group(1) if lm else cap[:20]
                label = re.sub(r"\s+", " ", label)
                key = (kind, label.lower())
                if len(cap) > 8 and key not in seen:
                    seen.add(key)
                    caps.append({"kind": kind, "label": label,
                                 "page": page, "caption": cap[:400]})
    return caps[:120]


def poppler_extract(pdf, outdir, max_pages, warnings):
    meta = {"backend": "poppler"}
    rc, out, err = run([which("pdfinfo"), pdf])
    info = out.decode("utf-8", "replace")
    err_s = err.decode("utf-8", "replace")
    m = re.search(r"^Pages:\s*(\d+)", info, re.M)
    meta["pages"] = int(m.group(1)) if m else 0
    meta["encrypted"] = ("Encrypted: yes" in info
                         and "print:yes" not in info.replace(" ", ""))
    if "password" in err_s.lower() or "encrypted" in err_s.lower():
        meta["encrypted"] = True
    if rc != 0:
        warnings.append("pdfinfo 失败：%s" % err_s[:200])
    # 文本层
    rc, out, err = run([which("pdftotext"), "-layout", pdf, "-"])
    text = out.decode("utf-8", "replace") if rc == 0 else ""
    if rc != 0:
        err_s = err.decode("utf-8", "replace")
        if "password" in err_s.lower() or "encrypted" in err_s.lower():
            meta["encrypted"] = True
        warnings.append("pdftotext 失败（加密/损坏？）：%s" % err_s[:200])
    page_texts = [(i + 1, t) for i, t in enumerate(text.split("\f"))]
    page_texts = [(p, t) for p, t in page_texts if t.strip()]
    meta["has_text_layer"] = bool(page_texts)
    full = "".join("<!-- p%d -->\n%s\n" % (p, t) for p, t in page_texts)
    with open(os.path.join(outdir, "fulltext.md"), "w",
              encoding="utf-8") as f:
        f.write(full)
    # 内嵌位图
    images = []
    if which("pdfimages"):
        rc, out, _ = run([which("pdfimages"), "-list", pdf])
        listing = out.decode("utf-8", "replace") if rc == 0 else ""
        pages_of = parse_pdfimages_list(listing)
        imgdir = os.path.join(outdir, "images")
        shutil.rmtree(imgdir, ignore_errors=True)  # 幂等重跑：清陈旧位图
        os.makedirs(imgdir, exist_ok=True)
        # pdfimages 的输出路径在部分平台不能含非 ASCII 字符：
        # 先抽到临时目录（ASCII 安全），再移动到目标目录
        import tempfile
        tmp_img = tempfile.mkdtemp(prefix="pdfimgs_")
        prefix = os.path.join(tmp_img, "img")
        rc, _o, err = run([which("pdfimages"), "-png", pdf, prefix],
                          timeout=300)
        if rc != 0:
            warnings.append("pdfimages 失败：%s"
                            % err.decode("utf-8", "replace")[:200])
        for f in os.listdir(tmp_img):
            os.replace(os.path.join(tmp_img, f), os.path.join(imgdir, f))
        try:
            os.rmdir(tmp_img)
        except OSError:
            pass
        made = sorted(f for f in os.listdir(imgdir) if f.endswith(".png"))
        page_counts = {}
        for i, fname in enumerate(made):
            page = pages_of[i][0] if i < len(pages_of) else 0
            itype = pages_of[i][1] if i < len(pages_of) else "image"
            page_counts[page] = page_counts.get(page, 0) + 1
            new = "p%02d-%03d.png" % (page, page_counts[page])
            os.replace(os.path.join(imgdir, fname),
                       os.path.join(imgdir, new))
            sz = png_size(os.path.join(imgdir, new))
            images.append({"file": "images/" + new, "page": page,
                           "type": itype,
                           "width": sz[0] if sz else None,
                           "height": sz[1] if sz else None})
    else:
        warnings.append("pdfimages 缺失：未提取内嵌位图")
    # 整页预览
    previews = []
    if which("pdftoppm") and meta["pages"]:
        pdir = os.path.join(outdir, "pages")
        shutil.rmtree(pdir, ignore_errors=True)  # 幂等重跑：清陈旧预览
        os.makedirs(pdir, exist_ok=True)
        limit = max(1, min(meta["pages"], max_pages))
        rc, _o, err = run([which("pdftoppm"), "-png", "-r", "150",
                           "-f", "1", "-l", str(limit), pdf,
                           os.path.join(pdir, "page")], timeout=300)
        if rc != 0:
            warnings.append("pdftoppm 失败：%s"
                            % err.decode("utf-8", "replace")[:200])
        previews = sorted("pages/" + f for f in os.listdir(pdir)
                          if f.endswith(".png"))
    else:
        warnings.append("pdftoppm 缺失或无页数：无整页预览")
    return meta, page_texts, images, previews


def pymupdf_extract(pdf, outdir, max_pages, warnings):
    import fitz  # PyMuPDF
    meta = {"backend": "pymupdf"}
    doc = fitz.open(pdf)
    meta["pages"] = doc.page_count
    meta["encrypted"] = bool(doc.needs_pass)
    if doc.needs_pass:
        if not doc.authenticate(""):
            warnings.append("PDF 需要密码（空密码认证失败），无法提取内容")
            meta["has_text_layer"] = False
            doc.close()
            return meta, [], [], []
    page_texts = []
    for i in range(doc.page_count):
        try:
            t = doc[i].get_text("text")
        except Exception as exc:
            warnings.append("第 %d 页文本提取失败：%s"
                            % (i + 1, str(exc)[:120]))
            continue
        if t.strip():
            page_texts.append((i + 1, t))
    meta["has_text_layer"] = bool(page_texts)
    full = "".join("<!-- p%d -->\n%s\n" % (p, t) for p, t in page_texts)
    with open(os.path.join(outdir, "fulltext.md"), "w",
              encoding="utf-8") as f:
        f.write(full)
    images = []
    imgdir = os.path.join(outdir, "images")
    shutil.rmtree(imgdir, ignore_errors=True)  # 幂等重跑：清陈旧位图
    os.makedirs(imgdir, exist_ok=True)
    counts = {}
    for i in range(doc.page_count):
        for xref, *_ in doc[i].get_images(full=True):
            try:
                pix = fitz.Pixmap(doc, xref)
                if pix.n > 4:
                    pix = fitz.Pixmap(fitz.csRGB, pix)
                counts[i + 1] = counts.get(i + 1, 0) + 1
                name = "p%02d-%03d.png" % (i + 1, counts[i + 1])
                pix.save(os.path.join(imgdir, name))
                images.append({"file": "images/" + name, "page": i + 1,
                               "width": pix.width, "height": pix.height})
            except Exception as exc:
                warnings.append("图片提取失败 p%d xref=%d: %s"
                                % (i + 1, xref, exc))
    previews = []
    pdir = os.path.join(outdir, "pages")
    shutil.rmtree(pdir, ignore_errors=True)  # 幂等重跑：清陈旧预览
    os.makedirs(pdir, exist_ok=True)
    for i in range(min(doc.page_count, max_pages)):
        pix = doc[i].get_pixmap(dpi=150)
        name = "page-%02d.png" % (i + 1)
        pix.save(os.path.join(pdir, name))
        previews.append("pages/" + name)
    doc.close()
    return meta, page_texts, images, previews


def main(argv=None):
    ap = argparse.ArgumentParser(description="论文 PDF 确定性提取")
    ap.add_argument("pdf", help="论文 PDF 路径")
    ap.add_argument("--out", default="/app/work/extract")
    ap.add_argument("--output", default="/app/output",
                    help="stub result.json 写入目录")
    ap.add_argument("--case", help="case.json 路径（用于 stub 的 case_id）")
    ap.add_argument("--max-pages", type=int, default=16)
    args = ap.parse_args(argv)
    warnings = []
    os.makedirs(args.out, exist_ok=True)
    os.makedirs(args.output, exist_ok=True)

    if not os.path.isfile(args.pdf):
        print("EXTRACT-ERROR: PDF 不存在：%s" % args.pdf, file=sys.stderr)
        return 2

    if which("pdftotext"):
        meta, page_texts, images, previews = poppler_extract(
            args.pdf, args.out, args.max_pages, warnings)
        # poppler 拿不到文字层（加密/扫描/损坏）时，PyMuPDF 二次尝试：
        # 它能处理部分仅 owner-password 加密的文件
        if not meta.get("has_text_layer"):
            try:
                import fitz  # noqa: F401
                warnings.append("poppler 未获得文字层，尝试 PyMuPDF 回退")
                meta2, page_texts2, images2, previews2 = pymupdf_extract(
                    args.pdf, args.out, args.max_pages, warnings)
                if page_texts2 or previews2:
                    meta, page_texts = meta2, page_texts2
                    images = images or images2
                    previews = previews or previews2
                    meta["fallback"] = "pymupdf"
            except ImportError:
                pass
            except Exception as exc:
                warnings.append("PyMuPDF 回退失败：%s" % str(exc)[:200])
    else:
        try:
            import fitz  # noqa: F401
            meta, page_texts, images, previews = pymupdf_extract(
                args.pdf, args.out, args.max_pages, warnings)
        except ImportError:
            print("EXTRACT-ERROR: 无 poppler 且无 PyMuPDF，无法解析 PDF",
                  file=sys.stderr)
            return 3

    captions = extract_captions(page_texts)
    write_digest(page_texts, args.out)
    with open(os.path.join(args.out, "captions.json"), "w",
              encoding="utf-8") as f:
        json.dump(captions, f, ensure_ascii=False, indent=2)
    with open(os.path.join(args.out, "images.json"), "w",
              encoding="utf-8") as f:
        json.dump(images, f, ensure_ascii=False, indent=2)
    meta["warnings"] = warnings
    meta["captions_count"] = len(captions)
    meta["images_count"] = len(images)
    with open(os.path.join(args.out, "meta.json"), "w",
              encoding="utf-8") as f:
        json.dump(meta, f, ensure_ascii=False, indent=2)

    # stub result.json（预算安全网；绝不覆盖已有）
    result_path = os.path.join(args.output, "result.json")
    if not os.path.isfile(result_path):
        case_id = "unknown"
        if args.case and os.path.isfile(args.case):
            try:
                with open(args.case, encoding="utf-8") as f:
                    case_id = json.load(f).get("case_id", "unknown")
            except Exception:
                pass
        stub = {
            "case_id": case_id,
            "status": "partial",
            "result": {},
            "sources": [args.pdf],
            "uncertainty": [
                "stub：pdf_extract.py 在构建演示文件前写入；"
                "完成全部流程后须由 build_result.py 重写"],
            "change_records": [],
            "notes": "extraction done: pages=%s text_layer=%s "
                     "captions=%d images=%d"
                     % (meta.get("pages"), meta.get("has_text_layer"),
                        len(captions), len(images)),
        }
        with open(result_path, "w", encoding="utf-8") as f:
            json.dump(stub, f, ensure_ascii=False, indent=2)

    if not meta.get("has_text_layer"):
        print("WARN: PDF 无文字层（扫描件/加密）——需走 OCR 路径",
              file=sys.stderr)
    print("OK: pages=%s text_layer=%s captions=%d images=%d previews=%d"
          % (meta.get("pages"), meta.get("has_text_layer"),
             len(captions), len(images), len(previews)))
    return 0


if __name__ == "__main__":
    sys.exit(main())
