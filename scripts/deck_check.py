#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""deck_check.py — 学术 PPT 成品的机器核验门禁（构建后、交付前必跑）。

核验项（errors 阻断交付，warnings 记入 result.json 的 uncertainty）：
  structure   包结构：必需部件、全部 rels 目标可解析、内容类型覆盖、XML 可解析
  slide_limit 页数不超过 brief.json 的 slide_limit
  notes       每页有备注、备注不复制页面正文（相似度 < 0.9）、备注长度 ≥ 20 字、
              备注含过渡/强调/防问答提示（警告级）
  numbers     页面上的"像论文数值"的数（带小数或 ≥4 位整数）必须能在论文
              全文中找到（含千分位/.0 等价写法）；找不到即报错
  overflow    文本溢出估计：按版式继承的占位符框与字号估算行高，>110% 报错
  images      每个 <p:pic> 的 blip 关系可解析、媒体部件存在且签名有效
  evidence    page_plan 中每条 figure/table 证据引用必须在 captions.json 中存在；
              附带 quote 必须能在 fulltext.md 中检索到（归一化后）；
              页码不超出 PDF 总页数（警告级，需 --meta）
  template    母版/版式/主题部件与模板逐字节一致（未被覆盖）
  render      渲染 PDF 页数 == deck 页数（提供 --render-report 时）
  fonts       deck 显式字体在 fc-list 中可找到（fc-list 缺失则跳过）

退出码：0 通过；1 有 errors；2 用法错误。
"""
import argparse
import difflib
import json
import os
import re
import shutil
import subprocess
import sys
import zipfile
import xml.etree.ElementTree as ET

NS_A = "http://schemas.openxmlformats.org/drawingml/2006/main"
NS_P = "http://schemas.openxmlformats.org/presentationml/2006/main"
NS_R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
REL_PKG = "http://schemas.openxmlformats.org/package/2006/relationships"

CT_DEFAULTS = {"png": "image/png", "jpg": "image/jpeg", "jpeg": "image/jpeg",
               "gif": "image/gif", "bmp": "image/bmp", "emf": "image/x-emf",
               "wmf": "image/x-wmf", "svg": "image/svg+xml"}


def normalize(t):
    return (t.replace("ﬁ", "fi").replace("ﬂ", "fl").replace("ﬀ", "ff")
             .replace("ﬃ", "ffi").replace("−", "-").replace("–", "-")
             .replace("’", "'").replace("“", '"').replace("”", '"'))


def norm_label(s):
    """图表编号归一化：Fig./Figure 等价、大小写与空白折叠。"""
    s = normalize(s).lower().strip()
    s = re.sub(r"^fig(?:\.|\s+)", "figure ", s)  # Fig./Fig 等价 Figure；
                                                # 不得误伤 "figure" 本身
    s = re.sub(r"\s+", " ", s)
    return s


def squash(s):
    """去除全部空白后的文本（跨行 quote 比对用）。"""
    return re.sub(r"\s+", "", normalize(s))


_NUM_TOKEN_RE = re.compile(r"\d[\d,]*\.?\d*")


def strip_locator_contexts(text):
    """剔除页码定位、日期、arXiv 号、时长等非论文数值的上下文，
    避免数值保真核验误报。"""
    t = re.sub(r"\d{4}-\d{1,2}-\d{1,2}", " ", text)          # ISO 日期
    t = re.sub(r"(?i)arxiv\s*[:：]?\s*\d{4}\.\d{4,5}", " ", t)
    t = re.sub(r"第\s*\d+\s*(页|节|章|部分)", " ", t)          # 中文定位
    t = re.sub(r"(?i)\bp\.\s*\d+", " ", t)
    t = re.sub(r"(?i)\bpage\s+\d+", " ", t)
    t = re.sub(r"(?i)\bsection\s+\d[\d.]*", " ", t)
    t = re.sub(r"\d+\s*(分钟|秒|小时|天)", " ", t)             # 讲述时长
    return t


def numeric_tokens(text):
    """页面上"像论文数值"的候选：带小数点或 4 位以上整数。

    小整数（h=8、3 个模块）在论文中几乎必然以其他形式出现，误报率高、
    漏报率低，故不纳入；带小数或千分位/大整数通常是实验值。
    """
    out = []
    for m in _NUM_TOKEN_RE.finditer(strip_locator_contexts(text)):
        raw = m.group(0).rstrip(".")
        digits = raw.replace(",", "")
        if not re.fullmatch(r"\d+(\.\d+)?", digits):
            continue
        if "." not in digits and _is_date_like(digits):
            continue     # 1900–2099 整数按年份处理，不作实验值核验
        if "." in digits or len(digits) >= 4:
            out.append(raw)
    return out


def num_variants(raw):
    """数值的等价写法集合：千分位、尾随 .0。"""
    d = raw.replace(",", "")
    v = {d}
    if d.endswith(".0"):
        v.add(d[:-2])
    elif re.fullmatch(r"\d+", d):
        v.add(d + ".0")
    return v


def build_ft_number_set(fulltext_raw):
    """论文全文中的数值集合（含等价写法）。"""
    s = set()
    for m in _NUM_TOKEN_RE.finditer(fulltext_raw):
        d = m.group(0).replace(",", "").rstrip(".")
        if not re.fullmatch(r"\d+(\.\d+)?", d):
            continue
        s.add(d)
        if d.endswith(".0"):
            s.add(d[:-2])
        elif re.fullmatch(r"\d+", d):
            s.add(d + ".0")
    return s


def png_wh(data):
    """从图片字节头解析宽高（PNG/JPEG/GIF），失败返回 None。"""
    if data[:8] == b"\x89PNG\r\n\x1a\n":
        if len(data) >= 24:
            w = int.from_bytes(data[16:20], "big")
            h = int.from_bytes(data[20:24], "big")
            return (w, h) if w and h else None
        return None
    if data[:2] == b"GI" and data[3:6] in (b"87a", b"89a"):
        w = data[6] | (data[7] << 8)
        h = data[8] | (data[9] << 8)
        return (w, h) if w and h else None
    if data[:2] == b"\xff\xd8":
        i = 2
        n = len(data)
        while i + 9 < n:                       # 扫 SOF0/SOF2 段取尺寸
            if data[i] != 0xFF:
                i += 1
                continue
            marker = data[i + 1]
            if marker in (0xC0, 0xC1, 0xC2, 0xC3, 0xC5, 0xC6, 0xC7,
                          0xC9, 0xCA, 0xCB, 0xCD, 0xCE, 0xCF):
                h = int.from_bytes(data[i + 5:i + 7], "big")
                w = int.from_bytes(data[i + 7:i + 9], "big")
                return (w, h) if w and h else None
            if marker in (0xD8, 0x01) or 0xD0 <= marker <= 0xD7:
                i += 2
                continue
            seg = int.from_bytes(data[i + 2:i + 4], "big")
            i += 2 + seg
        return None
    return None


def _is_date_like(d):
    """年份类数字（1900-2099）不作为实验值核验。"""
    return re.fullmatch(r"(19|20)\d\d", d) is not None


def char_width_em(ch):
    o = ord(ch)
    if o >= 0x2E80:      # CJK 及全角
        return 1.0
    if ch == " ":
        return 0.3
    return 0.55          # 拉丁/数字平均


def est_lines(text, box_w_emu, font_pt):
    """估算一段文字在给定框宽内的行数。"""
    if not text.strip():
        return 0
    usable_pt = box_w_emu / 12700.0 * 0.92   # EMU->pt，留 8% 边距
    if font_pt <= 0:
        font_pt = 18.0
    width_em = sum(char_width_em(c) for c in text)
    return max(1, int(width_em * font_pt / usable_pt + 0.999))


class Deck:
    def __init__(self, path):
        self.path = path
        self.parts = {}
        with zipfile.ZipFile(path, "r") as z:
            for n in z.namelist():
                self.parts[n] = z.read(n)

    def text(self, name):
        return self.parts[name].decode("utf-8", "replace")

    def slides(self):
        pres = self.text("ppt/presentation.xml")
        rels = parse_rels(self.text("ppt/_rels/presentation.xml.rels"))
        rid2t = {r[0]: r[2] for r in rels}
        out = []
        for m in re.finditer(r'<p:sldId[^>]*r:id="([^"]+)"', pres):
            t = rid2t.get(m.group(1))
            if t:
                out.append("ppt/" + t.lstrip("/"))
        return out


def parse_rels(xml_text):
    rels = []
    for m in re.finditer(r"<Relationship\b[^>]*>", xml_text):
        tag = m.group(0)
        rid = re.search(r'Id="([^"]+)"', tag)
        rtype = re.search(r'Type="([^"]+)"', tag)
        target = re.search(r'Target="([^"]+)"', tag)
        mode = re.search(r'TargetMode="([^"]+)"', tag)
        if rid and rtype and target:
            rels.append((rid.group(1), rtype.group(1), target.group(1),
                         mode.group(1) if mode else ""))
    return rels


def rels_base(part):
    d, b = os.path.split(part)
    return d + "/_rels/" + b + ".rels"


def resolve_target(part, target):
    if target.startswith("/"):
        return target.lstrip("/")
    base = os.path.dirname(part)
    return os.path.normpath(os.path.join(base, target)).replace("\\", "/")


def ph_boxes(deck, slide_part, errors, warnings):
    """返回该页各占位符的框 (type, idx) -> box，以及显式文本框列表。"""
    boxes = {}
    layout_part = None
    rn = rels_base(slide_part)
    if rn in deck.parts:
        for rid, rtype, target, _m in parse_rels(deck.text(rn)):
            if rtype.endswith("/slideLayout"):
                layout_part = resolve_target("ppt/slides/x", target)
    pres = deck.text("ppt/presentation.xml")
    m = re.search(r'<p:sldSz[^>]*cx="(\d+)"[^>]*cy="(\d+)"', pres)
    scx, scy = (int(m.group(1)), int(m.group(2))) if m else (9144000,
                                                             6858000)
    def harvest(part_name, into):
        if part_name not in deck.parts:
            return
        try:
            root = ET.fromstring(deck.parts[part_name])
        except ET.ParseError:
            warnings.append("版式/母版解析失败：%s" % part_name)
            return
        for sp in root.iter("{%s}sp" % NS_P):
            ph = sp.find(".//{%s}ph" % NS_P)
            if ph is None:
                continue
            xf = sp.find(".//{%s}xfrm" % NS_A)
            if xf is None:
                continue
            off = xf.find("{%s}off" % NS_A)
            ext = xf.find("{%s}ext" % NS_A)
            if off is not None and ext is not None:
                key = (ph.get("type", "body"), ph.get("idx", "0"))
                into.setdefault(key, (int(off.get("x", 0)),
                                      int(off.get("y", 0)),
                                      int(ext.get("cx", 0)),
                                      int(ext.get("cy", 0))))

    if layout_part:
        harvest(layout_part, boxes)
        # 母版回退：版式占位符无显式坐标时从母版补
        lr = rels_base(layout_part)
        if lr in deck.parts:
            for rid, rtype, target, _m in parse_rels(deck.text(lr)):
                if rtype.endswith("/slideMaster"):
                    harvest(resolve_target("ppt/slideLayouts/x", target),
                            boxes)
    return boxes, (scx, scy)


def layout_font_pt(deck, slide_part):
    """从版式/母版 lstStyle 估算正文字号（pt）；失败返回 18。"""
    rn = rels_base(slide_part)
    layout_part = None
    if rn in deck.parts:
        for rid, rtype, target, _m in parse_rels(deck.text(rn)):
            if rtype.endswith("/slideLayout"):
                layout_part = resolve_target("ppt/slides/x", target)
    for part in ([layout_part] if layout_part else []):
        if part in deck.parts:
            m = re.search(r'<a:lvl1pPr[^>]*>.*?sz="(\d+)"',
                          deck.text(part), re.S)
            if m:
                return int(m.group(1)) / 100.0
    for name in deck.parts:
        if re.match(r"ppt/slideMasters/slideMaster\d+\.xml$", name):
            m = re.search(r"<p:bodyStyle>.*?sz=\"(\d+)\"",
                          deck.text(name), re.S)
            if m:
                return int(m.group(1)) / 100.0
    return 18.0


def slide_texts(root):
    """提取一页的全部文本：按 sp 分组。"""
    groups = []
    for sp in root.iter("{%s}sp" % NS_P):
        texts = [t.text or "" for t in sp.iter("{%s}t" % NS_A)]
        ph = sp.find(".//{%s}ph" % NS_P)
        phtype = ph.get("type", "body") if ph is not None else "textbox"
        joined = "".join(texts).strip()
        if joined:
            groups.append((phtype, joined))
    return groups


def notes_text_of(deck, slide_part):
    rn = rels_base(slide_part)
    if rn not in deck.parts:
        return None
    for rid, rtype, target, _m in parse_rels(deck.text(rn)):
        if rtype.endswith("/notesSlide"):
            npart = resolve_target("ppt/slides/x", target)
            if npart in deck.parts:
                try:
                    root = ET.fromstring(deck.parts[npart])
                except ET.ParseError:
                    return None
                out = []
                for sp in root.iter("{%s}sp" % NS_P):
                    ph = sp.find(".//{%s}ph" % NS_P)
                    if ph is not None and ph.get("type") == "body":
                        out.extend(t.text or ""
                                   for t in sp.iter("{%s}t" % NS_A))
                return "".join(out).strip()
    return None


def check(deck_path, plan_path, captions_path, fulltext_path, brief_path,
          template_path, render_report_path, out_path, meta_path=None):
    errors, warnings = [], []
    pdf_pages = 0
    if meta_path and os.path.isfile(meta_path):
        try:
            with open(meta_path, encoding="utf-8") as f:
                pdf_pages = int(json.load(f).get("pages") or 0)
        except Exception:
            pdf_pages = 0
    try:
        deck = Deck(deck_path)
    except (zipfile.BadZipFile, KeyError, OSError) as exc:
        print("CHECK-FATAL: deck 无法打开：%s" % exc, file=sys.stderr)
        return 2, None

    # ---- structure -------------------------------------------------
    for req in ("[Content_Types].xml", "ppt/presentation.xml",
                "ppt/_rels/presentation.xml.rels", "_rels/.rels"):
        if req not in deck.parts:
            errors.append("structure: 缺必需部件 %s" % req)
    ct = deck.text("[Content_Types].xml") if "[Content_Types].xml" in \
        deck.parts else ""
    overrides = set(re.findall(r'PartName="([^"]+)"', ct))
    defaults = set(re.findall(r'<Default Extension="([^"]+)"', ct))
    for name in deck.parts:
        if name.endswith(".rels"):
            continue
        ext = name.rsplit(".", 1)[-1].lower() if "." in name else ""
        if "/" + name not in overrides and ext not in defaults \
                and ext not in CT_DEFAULTS:
            errors.append("structure: 部件 %s 无内容类型登记" % name)
    for name in list(deck.parts):
        if not name.endswith(".rels"):
            continue
        if name == "_rels/.rels":
            src_part = ""           # 包根关系：目标相对包根
        else:
            src_part = name.replace("/_rels/", "/")[:-5]
        try:
            rels = parse_rels(deck.text(name))
        except Exception:
            errors.append("structure: rels 无法解析 %s" % name)
            continue
        for rid, rtype, target, mode in rels:
            if mode == "External":
                continue
            tgt = resolve_target(src_part, target)
            if tgt not in deck.parts:
                errors.append("structure: %s 的关系 %s -> %s 目标不存在"
                              % (name, rid, target))
    # 全部 XML 可解析
    for name in deck.parts:
        if name.endswith(".xml") or name.endswith(".rels"):
            try:
                ET.fromstring(deck.parts[name])
            except ET.ParseError as exc:
                errors.append("structure: XML 解析失败 %s: %s"
                              % (name, str(exc)[:80]))

    slides = deck.slides() if "ppt/presentation.xml" in deck.parts else []
    n_slides = len(slides)

    # ---- brief / slide_limit ----------------------------------------
    brief = {}
    if brief_path and os.path.isfile(brief_path):
        with open(brief_path, encoding="utf-8") as f:
            brief = json.load(f)
    limit = brief.get("slide_limit")
    if isinstance(limit, str):
        m = re.search(r"\d+", limit)
        limit = int(m.group()) if m else None
    elif limit is not None:
        try:
            limit = int(limit)
        except (TypeError, ValueError):
            limit = None
    if limit and n_slides > limit:
        errors.append("slide_limit: 成品 %d 页 > 上限 %d"
                      % (n_slides, limit))
    if limit and n_slides < max(1, limit - 4):
        warnings.append("slide_limit: 成品 %d 页，明显低于上限 %d，"
                        "主线可能不完整" % (n_slides, limit))

    # ---- notes / overflow / images ----------------------------------
    # 页级计划（数值豁免与后续 evidence 门共用，提前加载）
    plan = {}
    if plan_path and os.path.isfile(plan_path):
        with open(plan_path, encoding="utf-8") as f:
            plan = json.load(f)
    # 论文全文数值集合（数值保真核验用；fulltext 原始文本，未 normalize）
    fulltext_raw = ""
    if fulltext_path and os.path.isfile(fulltext_path):
        try:
            with open(fulltext_path, encoding="utf-8") as f:
                fulltext_raw = f.read()
        except OSError:
            fulltext_raw = ""
    ft_nums = build_ft_number_set(fulltext_raw) if fulltext_raw else set()
    # 数值豁免：page_plan 中 number_exemptions=[{"value","reason"}]，
    # 用于表格为整图等"数值真实但全文检索不到"的场景（可审计）
    exemptions = {}
    for ex in (plan.get("number_exemptions") or []) if plan else []:
        if isinstance(ex, dict) and ex.get("value"):
            exemptions[str(ex["value"]).replace(",", "")] = \
                ex.get("reason") or "未说明"
    # 模板原样继承的页面（字节一致）不是本稿生成内容，豁免数值保真门
    inherited = set()
    if template_path and os.path.isfile(template_path):
        try:
            with zipfile.ZipFile(template_path, "r") as z:
                for n in z.namelist():
                    if re.fullmatch(r"ppt/slides/slide\d+\.xml", n) and \
                            n in deck.parts and deck.parts[n] == z.read(n):
                        inherited.add(n)
        except (zipfile.BadZipFile, OSError):
            pass
    for i, sp in enumerate(slides, 1):
        if sp not in deck.parts:
            errors.append("structure: sldIdLst 指向缺失部件 %s" % sp)
            continue
        try:
            root = ET.fromstring(deck.parts[sp])
        except ET.ParseError:
            errors.append("structure: 第 %d 页 XML 无法解析" % i)
            continue
        groups = slide_texts(root)
        body_text = " ".join(t for k, t in groups
                             if k in ("body", "textbox", "obj"))
        # ---- numbers: 数值保真（题面失败模式"数值在搬运中被改写"）----
        # 仅检本稿生成/改写的页面；模板原样继承页不参与
        if ft_nums and sp not in inherited:
            # 全文数值集过小时（表格多为整图、扫描质量差）降级为警告，
            # 避免把正确内容误判为杜撰；每页最多报 3 条，控制修复预算
            soft = len(ft_nums) < 20
            plain_text = " ".join(t for _k, t in groups)
            bad = []
            for tok in numeric_tokens(plain_text):
                if num_variants(tok) & ft_nums:
                    continue
                if any(v in exemptions for v in num_variants(tok)):
                    continue        # page_plan 显式豁免（可审计）
                bad.append(tok)
            for tok in bad[:3]:
                msg = ("numbers: 第 %d 页数值 %s 在论文全文中不存在"
                       "（改写/杜撰风险；如为换算值请在该页 evidence "
                       "quote 中给出原值并在备注说明换算；确属图表整图"
                       "数值可加 number_exemptions 豁免）" % (i, tok))
                if soft:
                    warnings.append(msg + "（全文数值集仅 %d 个，"
                                    "降级为警告）" % len(ft_nums))
                else:
                    errors.append(msg)
            if len(bad) > 3:
                (warnings if soft else errors).append(
                    "numbers: 第 %d 页另有 %d 个数值未检索到（同类问题，"
                    "请统一核对）" % (i, len(bad) - 3))
        notes = notes_text_of(deck, sp)
        if notes is None:
            if sp in inherited:
                warnings.append("notes: 第 %d 页为模板原样继承页，无备注页"
                                "（如属汇报内容页请补写）" % i)
            else:
                errors.append("notes: 第 %d 页无备注页" % i)
        else:
            plain = re.sub(r"\s+", "", notes)
            if len(plain) < 20:
                warnings.append("notes: 第 %d 页备注过短（%d 字）"
                                % (i, len(plain)))
            nt = re.sub(r"[\s，。、；：,.;:（）()\-—]", "", notes)
            bt2 = re.sub(r"[\s，。、；：,.;:（）()\-—]", "", body_text)
            if bt2 and nt:
                sim = difflib.SequenceMatcher(None, nt, bt2).ratio()
                if sim > 0.9 and len(nt) > 30:
                    warnings.append("notes: 第 %d 页备注与页面文字重复度 "
                                    "%.2f，起不到讲解提示作用" % (i, sim))
            # 备注功能性：过渡/强调/被问到 三类提示词至少命中一类
            # （仅检本稿生成页；模板继承页备注非本 Skill 产物）
            if nt and sp not in inherited and not any(
                    k in notes for k in
                    ("过渡", "强调", "被问", "引出", "收束",
                     "补充", "翻到", "第", "问", "引")):
                warnings.append("notes: 第 %d 页备注未见过渡/强调/防问答"
                                "提示词，讲解提示作用存疑" % i)
        # overflow
        boxes, (scx, scy) = ph_boxes(deck, sp, errors, warnings)
        font_pt = layout_font_pt(deck, sp)
        for sp_el in root.iter("{%s}sp" % NS_P):
            ph = sp_el.find(".//{%s}ph" % NS_P)
            texts = []
            sizes = []
            for p_el in sp_el.iter("{%s}p" % NS_A):
                t = "".join(x.text or "" for x in
                            p_el.iter("{%s}t" % NS_A))
                if t.strip():
                    texts.append(t)
                for rpr in p_el.iter("{%s}rPr" % NS_A):
                    if rpr.get("sz"):
                        sizes.append(int(rpr.get("sz")) / 100.0)
            if not texts:
                continue
            if ph is not None:
                key = (ph.get("type", "body"), ph.get("idx", "0"))
                box = boxes.get(key) or boxes.get((key[0], "0"))
            else:
                xf = sp_el.find(".//{%s}xfrm" % NS_A)
                box = None
                if xf is not None:
                    off = xf.find("{%s}off" % NS_A)
                    ext = xf.find("{%s}ext" % NS_A)
                    if off is not None and ext is not None:
                        box = (int(off.get("x", 0)), int(off.get("y", 0)),
                               int(ext.get("cx", 0)), int(ext.get("cy", 0)))
            if not box or box[2] == 0 or box[3] == 0:
                continue
            sz = max(sizes) if sizes else font_pt
            need_lines = sum(est_lines(t, box[2], sz) for t in texts)
            need_pt = need_lines * sz * 1.25
            avail_pt = box[3] / 12700.0
            ratio = need_pt / avail_pt if avail_pt else 0
            label = "title" if (ph is not None and
                                ph.get("type") in ("title", "ctrTitle")) \
                else "body"
            if ratio > 1.10:
                errors.append("overflow: 第 %d 页 %s 文本约需 %.0fpt，"
                              "超出框高 %.0fpt（%.0f%%）"
                              % (i, label, need_pt, avail_pt, ratio * 100))
            elif ratio > 0.95:
                warnings.append("overflow: 第 %d 页 %s 接近溢出（%.0f%%）"
                                % (i, label, ratio * 100))
        # images
        rn = rels_base(sp)
        rels = parse_rels(deck.text(rn)) if rn in deck.parts else []
        rid2t = {r[0]: r for r in rels}
        for pic_el in root.iter("{%s}pic" % NS_P):
            blip = pic_el.find(".//{%s}blip" % NS_A)
            if blip is None:
                continue
            embed = blip.get("{%s}embed" % NS_R)
            if not embed:
                continue
            rel = rid2t.get(embed)
            if not rel:
                errors.append("images: 第 %d 页图片关系 %s 未登记"
                              % (i, embed))
                continue
            tgt = resolve_target(sp, rel[2])
            if tgt not in deck.parts:
                errors.append("images: 第 %d 页图片部件缺失 %s" % (i, tgt))
                continue
            data = deck.parts[tgt]
            head = data[:4]
            if not (head[:3] == b"\xff\xd8\xff"
                    or head == b"\x89PNG"
                    or head[:2] == b"GI"):
                warnings.append("images: 第 %d 页 %s 非 PNG/JPEG/GIF"
                                "签名，渲染可能失败" % (i, tgt))
            # 宽高比失真：pic 框比例与图片原始比例差 >12% 时渲染会拉伸
            ext = pic_el.find(".//{%s}ext" % NS_A)
            wh = png_wh(data)
            if ext is not None and wh:
                cx_emu = int(ext.get("cx", 0) or 0)
                cy_emu = int(ext.get("cy", 0) or 0)
                if cx_emu > 0 and cy_emu > 0:
                    box_ratio = cx_emu / cy_emu
                    img_ratio = wh[0] / wh[1]
                    drift = abs(box_ratio - img_ratio) / img_ratio
                    if drift > 0.12:
                        warnings.append(
                            "images: 第 %d 页 %s 框比例 %.2f 与原图 "
                            "%.2f 差 %.0f%%，渲染可能拉伸失真"
                            % (i, tgt.rsplit("/", 1)[-1], box_ratio,
                               img_ratio, drift * 100))

    # ---- evidence ----------------------------------------------------
    # （plan 已在前面加载，供数值豁免与证据闭合共用）
    caps = []
    if captions_path and os.path.isfile(captions_path):
        with open(captions_path, encoding="utf-8") as f:
            caps = json.load(f)
    fulltext = ""
    if fulltext_path and os.path.isfile(fulltext_path):
        with open(fulltext_path, encoding="utf-8") as f:
            fulltext = normalize(f.read())
    cap_labels = {norm_label(c.get("label", "")) for c in caps}
    fulltext_sq = squash(fulltext) if fulltext else ""
    n_evid = 0
    for slide in plan.get("slides") or []:
        if slide.get("action") in ("drop", "keep"):
            continue
        evid = slide.get("evidence") or []
        if not evid and slide.get("layout") not in ("title",):
            warnings.append("evidence: %s 页无证据定位记录"
                            % slide.get("id"))
        for ev in evid:
            n_evid += 1
            if ev.get("type") in ("figure", "table"):
                ref = norm_label(ev.get("ref", ""))
                if ref and not any(ref.startswith(c) or c.startswith(ref)
                                   for c in cap_labels if c):
                    errors.append("evidence: %s 引用的 %s 在论文题注中"
                                  "不存在（张冠李戴风险）"
                                  % (slide.get("id"), ev.get("ref")))
            if not ev.get("page"):
                warnings.append("evidence: %s 的 %s 缺页码定位"
                                % (slide.get("id"), ev.get("ref")))
            elif pdf_pages and int(ev.get("page") or 0) > pdf_pages:
                warnings.append("evidence: %s 的 %s 页码 p.%s 超出 PDF "
                                "总页数 %d（定位错误风险）"
                                % (slide.get("id"), ev.get("ref"),
                                   ev.get("page"), pdf_pages))
            quote = ev.get("quote")
            if quote and fulltext_sq:
                if squash(quote) not in fulltext_sq:
                    warnings.append("evidence: %s 的 quote 未在原文中"
                                    "检索到：%s…"
                                    % (slide.get("id"), quote[:40]))
    if n_evid == 0:
        errors.append("evidence: 全稿无任何证据定位记录")

    # ---- template preservation --------------------------------------
    if template_path and os.path.isfile(template_path):
        with zipfile.ZipFile(template_path, "r") as z:
            tparts = {n: z.read(n) for n in z.namelist()}
        for n, data in tparts.items():
            if re.match(r"ppt/(slideMasters|slideLayouts|theme)/", n):
                if n not in deck.parts:
                    errors.append("template: 模板部件 %s 在成品中缺失" % n)
                elif deck.parts[n] != data:
                    errors.append("template: 模板部件 %s 被修改（母版/版式"
                                  "/主题必须保持原样）" % n)

    # ---- render -------------------------------------------------------
    if render_report_path and os.path.isfile(render_report_path):
        with open(render_report_path, encoding="utf-8") as f:
            rr = json.load(f)
        if not rr.get("pdf"):
            warnings.append("render: 无渲染 PDF（%s）"
                            % "; ".join(rr.get("warnings", [])))
        elif rr.get("pdf_pages") and rr["pdf_pages"] != n_slides:
            errors.append("render: PDF 页数 %d ≠ deck 页数 %d（渲染崩坏"
                          "或缺页）" % (rr["pdf_pages"], n_slides))
    else:
        warnings.append("render: 未提供渲染报告，版面未做真实渲染核验")

    # ---- fonts --------------------------------------------------------
    # 只取实际生效的字体：<a:latin>/<a:ea>/<a:cs> 的 typeface。
    # 主题里的 <a:font script="Thai" typeface="…"/> 是各语种回退表，
    # Office 主题人人自带，计入只会制造"本机缺 20 个字体"的误报噪音。
    used_fonts = set()
    font_re = re.compile(
        r'<a:(?:latin|ea|cs)\b[^>]*\btypeface="([^"+][^"]*)"')
    for name in deck.parts:
        if name.endswith(".xml") and \
                re.match(r"ppt/(slides|notesSlides|slideLayouts)/", name):
            used_fonts.update(font_re.findall(deck.text(name)))
    used_fonts = {f for f in used_fonts if f.strip()}
    missing_fonts = []
    if shutil.which("fc-list"):
        try:
            out = subprocess.run(["fc-list", ":", "family"],
                                 capture_output=True, timeout=60).stdout
            installed = {x.strip().lower()
                         for x in out.decode("utf-8", "replace").split("\n")}
            missing_fonts = sorted(
                f for f in used_fonts
                if f.lower() not in installed
                and not any(f.lower() in i for i in installed))
            for f in missing_fonts[:8]:
                warnings.append("fonts: 字体 %s 本机缺失，换机可能替换"
                                % f)
            if len(missing_fonts) > 8:
                warnings.append("fonts: 另有 %d 个显式字体本机缺失"
                                "（同类问题，建议改用模板主题字体）"
                                % (len(missing_fonts) - 8))
        except Exception:
            pass

    report = {"deck": deck_path, "slides": n_slides,
              "slide_limit": limit,
              "errors": errors, "warnings": warnings,
              "evidence_refs_checked": n_evid,
              "fonts_used": sorted(used_fonts),
              "fonts_missing_local": missing_fonts,
              "pass": not errors}
    if out_path:
        with open(out_path, "w", encoding="utf-8") as f:
            json.dump(report, f, ensure_ascii=False, indent=2)
    return (1 if errors else 0), report


def main(argv=None):
    ap = argparse.ArgumentParser(description="学术 PPT 机器核验门禁")
    ap.add_argument("--deck", required=True)
    ap.add_argument("--plan", help="page_plan.json")
    ap.add_argument("--captions", help="captions.json")
    ap.add_argument("--fulltext", help="fulltext.md")
    ap.add_argument("--brief", help="brief.json（页数上限等约束）")
    ap.add_argument("--template", help="原始模板（保真比对）")
    ap.add_argument("--render-report", help="render_report.json")
    ap.add_argument("--meta", help="meta.json（校验证据页码不超 PDF 页数）")
    ap.add_argument("--out", help="check_report.json 输出路径")
    args = ap.parse_args(argv)
    rc, report = check(args.deck, args.plan, args.captions, args.fulltext,
                       args.brief, args.template, args.render_report,
                       args.out, meta_path=args.meta)
    if report is None:
        return 2
    for e in report["errors"]:
        print("ERROR: %s" % e, file=sys.stderr)
    for w in report["warnings"]:
        print("WARN: %s" % w, file=sys.stderr)
    print("%s: %d slides, %d errors, %d warnings"
          % ("PASS" if rc == 0 else "FAIL", report["slides"],
             len(report["errors"]), len(report["warnings"])))
    return rc


if __name__ == "__main__":
    sys.exit(main())
