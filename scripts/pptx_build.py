#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""pptx_build.py — 纯标准库 PPTX 构建/编辑器（不依赖 python-pptx/lxml）。

功能
----
new 模式：以给定模板（.pptx/.potx）为底，保留其全部母版、版式、主题、页脚，
          按 page_plan.json 追加新页（标题/正文占位符继承版式位置与字体）。
edit 模式：以起始 deck 为底，按计划逐页 replace（重写该页内容）/keep/drop/new。

设计要点（对应题目常见失败模式）
------------------------------
1. 模板保真：只新增 slides/notesSlides/media 三类部件并登记关系与内容类型，
   绝不修改 slideMaster/slideLayout/theme —— 标题、页脚、配色不被覆盖。
2. 占位符继承：新页的 sp 只写 <p:ph> 与文本，坐标/字号默认继承版式，
   换机打开不崩版；图片显式给 xfrm，按预设图框等比缩放居中。
3. 备注分离：每页生成 notesSlide（无 notesMaster 时自动补一个最小母版），
   备注文本与页面文字分离存放。
4. 全部文本经 XML 转义；图片仅需 PNG/JPEG（pdfimages 产物）。

用法
----
python3 pptx_build.py --plan page_plan.json --out deck.pptx \
    [--template template.pptx] [--deck start.pptx] [--report build_log.json]

page_plan.json 结构见 assets/page_plan.schema.json。
"""
import argparse
import json
import os
import re
import struct
import sys
import zipfile
import xml.etree.ElementTree as ET

NS_A = "http://schemas.openxmlformats.org/drawingml/2006/main"
NS_P = "http://schemas.openxmlformats.org/presentationml/2006/main"
NS_R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"

RT_SLIDE = NS_R + "/slide"
RT_NOTES_SLIDE = NS_R + "/notesSlide"
RT_NOTES_MASTER = NS_R + "/notesMaster"
RT_SLIDE_LAYOUT = NS_R + "/slideLayout"
RT_SLIDE_MASTER = NS_R + "/slideMaster"
RT_IMAGE = NS_R + "/image"
RT_THEME = NS_R + "/theme"
RT_PRES_PROPS = NS_R + "/presProps"
RT_VIEW_PROPS = NS_R + "/viewProps"
RT_TABLE_STYLES = NS_R + "/tableStyles"
RT_CORE = "http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties"
RT_APP = NS_R + "/extended-properties"
RT_OFFICE_DOC = NS_R + "/officeDocument"

CT_SLIDE = "application/vnd.openxmlformats-officedocument.presentationml.slide+xml"
CT_NOTES = "application/vnd.openxmlformats-officedocument.presentationml.notesSlide+xml"
CT_NOTES_MASTER = "application/vnd.openxmlformats-officedocument.presentationml.notesMaster+xml"
CT_LAYOUT = "application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml"
CT_MASTER = "application/vnd.openxmlformats-officedocument.presentationml.slideMaster+xml"
CT_THEME = "application/vnd.openxmlformats-officedocument.theme+xml"
CT_PRES = "application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"
CT_PRES_PROPS = "application/vnd.openxmlformats-officedocument.presentationml.presProps+xml"
CT_VIEW_PROPS = "application/vnd.openxmlformats-officedocument.presentationml.viewProps+xml"
CT_TABLE_STYLES = "application/vnd.openxmlformats-officedocument.presentationml.tableStyles+xml"
CT_APP = "application/vnd.openxmlformats-officedocument.extended-properties+xml"
CT_CORE = "application/vnd.openxmlformats-package.core-properties+xml"

PH_DECORATION = {"dt", "ftr", "sldNum", "hdr"}

XML_DECL = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n'


class BuildError(Exception):
    pass


_XML_ILLEGAL_RE = re.compile(
    "[^\t\n\r\u0020-\ud7ff\ue000-\ufffd]")


def xesc(text):
    """XML 文本转义；先剔除 XML 1.0 非法控制字符（PDF 文本常带 \\x0c
    分页符等，混入会使整页 XML 无法解析）。"""
    if text is None:
        return ""
    cleaned = _XML_ILLEGAL_RE.sub("", str(text))
    return (cleaned.replace("&", "&amp;").replace("<", "&lt;")
            .replace(">", "&gt;").replace('"', "&quot;"))


def read_parts(path):
    parts = {}
    with zipfile.ZipFile(path, "r") as z:
        for name in z.namelist():
            parts[name] = z.read(name)
    return parts


def write_parts(path, parts):
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        for name in sorted(parts):
            z.writestr(name, parts[name])


# ---------------------------------------------------------------- 图片尺寸

def image_size(data):
    """从文件头解析 PNG/JPEG/GIF/EMF 尺寸（像素）；失败返回 None。"""
    try:
        if data[:8] == b"\x89PNG\r\n\x1a\n":
            w, h = struct.unpack(">II", data[16:24])
            return int(w), int(h)
        if data[:6] in (b"GIF87a", b"GIF89a"):
            w, h = struct.unpack("<HH", data[6:10])
            return int(w), int(h)
        if data[:2] == b"\xff\xd8":  # JPEG: 扫描 SOF0-15
            i = 2
            while i + 9 < len(data):
                if data[i] != 0xFF:
                    i += 1
                    continue
                marker = data[i + 1]
                if marker in (0xC0, 0xC1, 0xC2, 0xC3, 0xC5, 0xC6, 0xC7,
                              0xC9, 0xCA, 0xCB, 0xCD, 0xCE, 0xCF):
                    h, w = struct.unpack(">HH", data[i + 5:i + 9])
                    return int(w), int(h)
                seg = struct.unpack(">H", data[i + 2:i + 4])[0]
                i += 2 + seg
    except Exception:
        return None
    return None


def fit_box(img_w, img_h, box):
    """在 (x, y, cx, cy) 框内等比缩放并居中，返回 (x, y, cx, cy)。"""
    bx, by, bcx, bcy = box
    if not img_w or not img_h:
        return box
    scale = min(bcx / img_w, bcy / img_h)
    w, h = int(img_w * scale), int(img_h * scale)
    return (bx + (bcx - w) // 2, by + (bcy - h) // 2, w, h)


# ---------------------------------------------------------------- 模板解析

def parse_presentation(parts):
    """返回 dict: sldSz(cx,cy), notesSz, slide_rels(列表), max_rid, max_sldid。"""
    pres = parts["ppt/presentation.xml"].decode("utf-8")
    m = re.search(r'<p:sldSz[^>]*cx="(\d+)"[^>]*cy="(\d+)"', pres)
    if not m:
        m = re.search(r'<p:sldSz[^>]*cy="(\d+)"[^>]*cx="(\d+)"', pres)
        cx, cy = (int(m.group(2)), int(m.group(1))) if m else (9144000, 6858000)
    else:
        cx, cy = int(m.group(1)), int(m.group(2))
    rels_xml = parts.get("ppt/_rels/presentation.xml.rels", b"").decode("utf-8")
    rels = []
    for rm in re.finditer(r"<Relationship\b[^>]*/?>", rels_xml):
        tag = rm.group(0)
        rid = re.search(r'Id="([^"]+)"', tag)
        rtype = re.search(r'Type="([^"]+)"', tag)
        target = re.search(r'Target="([^"]+)"', tag)
        if rid and rtype and target:
            rels.append({"id": rid.group(1), "type": rtype.group(1),
                         "target": target.group(1)})
    max_rid = 0
    for r in rels:
        mm = re.match(r"rId(\d+)$", r["id"])
        if mm:
            max_rid = max(max_rid, int(mm.group(1)))
    max_sldid = 255
    for sm in re.finditer(r'<p:sldId\s+id="(\d+)"', pres):
        max_sldid = max(max_sldid, int(sm.group(1)))
    return {"cx": cx, "cy": cy, "pres_xml": pres, "rels": rels,
            "max_rid": max_rid, "max_sldid": max_sldid,
            "has_notes_master": "notesMasterIdLst" in pres,
            "has_notes_sz": "<p:notesSz" in pres}


def parse_layouts(parts):
    """解析全部 slideLayout：名称、占位符签名、坐标。返回列表。"""
    layouts = []
    for name in sorted(parts):
        if not re.match(r"ppt/slideLayouts/slideLayout\d+\.xml$", name):
            continue
        try:
            root = ET.fromstring(parts[name])
        except ET.ParseError:
            continue
        csld = root.find("{%s}cSld" % NS_P)
        lname = csld.get("name", "") if csld is not None else ""
        ltype = root.get("type", "")
        phs = []
        for sp in root.iter("{%s}sp" % NS_P):
            ph = sp.find(".//{%s}ph" % NS_P)
            if ph is None:
                continue
            phtype = ph.get("type", "body")
            phidx = ph.get("idx", "0")
            xfrm = sp.find(".//{%s}xfrm" % NS_A)
            box = None
            if xfrm is not None:
                off = xfrm.find("{%s}off" % NS_A)
                ext = xfrm.find("{%s}ext" % NS_A)
                if off is not None and ext is not None:
                    box = (int(off.get("x", 0)), int(off.get("y", 0)),
                           int(ext.get("cx", 0)), int(ext.get("cy", 0)))
            phs.append({"type": phtype, "idx": phidx, "box": box})
        layouts.append({"part": name, "name": lname, "ltype": ltype,
                        "phs": phs})
    return layouts


def pick_layout(hint, layouts, log):
    """按 hint 选择版式；返回 layout dict。"""
    def kinds(lay):
        return [p for p in lay["phs"] if p["type"] not in PH_DECORATION]

    def has(lay, *types):
        ts = [p["type"] for p in kinds(lay)]
        return all(t in ts for t in types)

    def body_count(lay):
        return sum(1 for p in kinds(lay)
                   if p["type"] in ("body", "obj", ""))

    cands = list(layouts)
    scored = []
    for lay in cands:
        s = 0
        nm = (lay["name"] or "").lower()
        if hint == "title":
            if has(lay, "ctrTitle"):
                s += 4
            if has(lay, "subTitle"):
                s += 3
            if "title" in nm or "标题" in (lay["name"] or ""):
                s += 1
        elif hint == "section":
            if "section" in nm or "节" in (lay["name"] or ""):
                s += 4
            if has(lay, "title") and body_count(lay) >= 1:
                s += 1
            if lay["ltype"] == "secHead":
                s += 3
        elif hint == "two_content":
            if body_count(lay) >= 2:
                s += 4
            if has(lay, "title"):
                s += 1
            if "two" in nm or "两栏" in (lay["name"] or ""):
                s += 1
        elif hint == "blank":
            if len(kinds(lay)) == 0:
                s += 5
            if "blank" in nm or "空白" in (lay["name"] or ""):
                s += 1
        else:  # content（默认）
            if has(lay, "title") and body_count(lay) == 1:
                s += 4
            elif has(lay, "title") and body_count(lay) >= 1:
                s += 2
            if lay["ltype"] in ("obj", "objTx", "tx"):
                s += 1
        scored.append((s, lay))
    scored.sort(key=lambda t: -t[0])
    if scored and scored[0][0] > 0:
        chosen = scored[0][1]
    else:
        chosen = layouts[0] if layouts else None
    if chosen is None:
        raise BuildError("模板中没有任何 slideLayout 可用")
    log.append("layout hint=%s -> %s (%s)"
               % (hint, chosen["part"], chosen["name"] or chosen["ltype"]))
    return chosen


def title_ph_of(layout):
    for p in layout["phs"]:
        if p["type"] in ("title", "ctrTitle"):
            return p
    return None


def body_phs_of(layout):
    return [p for p in layout["phs"]
            if p["type"] in ("body", "obj", "subTitle")]


# ---------------------------------------------------------------- XML 生成

def run_xml(text, sz=None, bold=False, color_scheme=None):
    rpr = '<a:rPr lang="zh-CN" altLang="en-US" dirty="0"'
    if sz:
        rpr += ' sz="%d"' % int(sz)
    if bold:
        rpr += ' b="1"'
    rpr += ">"
    if color_scheme:
        rpr += ('<a:solidFill><a:schemeClr val="%s"/></a:solidFill>'
                % color_scheme)
    rpr += "</a:rPr>"
    return "<a:r>%s<a:t>%s</a:t></a:r>" % (rpr, xesc(text))


def para_xml(text, level=0, sz=None):
    lvl = max(0, min(int(level or 0), 8))
    ppr = '<a:pPr lvl="%d"/>' % lvl if lvl else ""
    end = '<a:endParaRPr lang="zh-CN" dirty="0"/>'
    return "<a:p>%s%s%s</a:p>" % (ppr, run_xml(text, sz=sz), end)


def placeholder_sp_xml(shape_id, name, ph_type, ph_idx, paras_xml):
    idx_attr = ' idx="%s"' % ph_idx if ph_idx not in (None, "", "0") else ""
    type_attr = ' type="%s"' % ph_type if ph_type != "body" else ""
    return (
        "<p:sp>"
        "<p:nvSpPr>"
        '<p:cNvPr id="%d" name="%s"/>'
        "<p:cNvSpPr><a:spLocks noGrp=\"1\"/></p:cNvSpPr>"
        '<p:nvPr><p:ph%s%s/></p:nvPr>'
        "</p:nvSpPr>"
        "<p:spPr/>"
        "<p:txBody><a:bodyPr/><a:lstStyle/>%s</p:txBody>"
        "</p:sp>"
        % (shape_id, xesc(name), type_attr, idx_attr, paras_xml))


def textbox_sp_xml(shape_id, name, box, paras_xml, anchor_top=True):
    x, y, cx, cy = box
    return (
        "<p:sp>"
        "<p:nvSpPr>"
        '<p:cNvPr id="%d" name="%s"/>'
        "<p:cNvSpPr txBox=\"1\"/>"
        "<p:nvPr/>"
        "</p:nvSpPr>"
        '<p:spPr><a:xfrm><a:off x="%d" y="%d"/><a:ext cx="%d" cy="%d"/></a:xfrm>'
        '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>'
        "<a:noFill/></p:spPr>"
        '<p:txBody><a:bodyPr wrap="square"%s><a:normAutofit/></a:bodyPr>'
        "<a:lstStyle/>%s</p:txBody>"
        "</p:sp>"
        % (shape_id, xesc(name), x, y, cx, cy,
           ' anchor="t"' if anchor_top else "", paras_xml))


def pic_xml(shape_id, name, descr, rid, box):
    x, y, cx, cy = box
    return (
        "<p:pic>"
        "<p:nvPicPr>"
        '<p:cNvPr id="%d" name="%s" descr="%s"/>'
        '<p:cNvPicPr><a:picLocks noChangeAspect="1"/></p:cNvPicPr>'
        "<p:nvPr/>"
        "</p:nvPicPr>"
        '<p:blipFill><a:blip r:embed="%s"/>'
        "<a:stretch><a:fillRect/></a:stretch></p:blipFill>"
        '<p:spPr><a:xfrm><a:off x="%d" y="%d"/><a:ext cx="%d" cy="%d"/></a:xfrm>'
        '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>'
        "</p:pic>"
        % (shape_id, xesc(name), xesc(descr), rid, x, y, cx, cy))


SLIDE_TMPL = (
    XML_DECL +
    '<p:sld xmlns:a="%s" xmlns:r="%s" xmlns:p="%s">'
    "<p:cSld><p:spTree>"
    "<p:nvGrpSpPr><p:cNvPr id=\"1\" name=\"\"/>"
    "<p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>"
    "<p:grpSpPr><a:xfrm><a:off x=\"0\" y=\"0\"/>"
    "<a:ext cx=\"0\" cy=\"0\"/><a:chOff x=\"0\" y=\"0\"/>"
    "<a:chExt cx=\"0\" cy=\"0\"/></a:xfrm></p:grpSpPr>"
    "%s"
    "</p:spTree></p:cSld>"
    "<p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>"
    "</p:sld>"
) % (NS_A, NS_R, NS_P, "%s")

NOTES_TMPL = (
    XML_DECL +
    '<p:notes xmlns:a="%s" xmlns:r="%s" xmlns:p="%s">'
    "<p:cSld><p:spTree>"
    "<p:nvGrpSpPr><p:cNvPr id=\"1\" name=\"\"/>"
    "<p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>"
    "<p:grpSpPr><a:xfrm><a:off x=\"0\" y=\"0\"/>"
    "<a:ext cx=\"0\" cy=\"0\"/><a:chOff x=\"0\" y=\"0\"/>"
    "<a:chExt cx=\"0\" cy=\"0\"/></a:xfrm></p:grpSpPr>"
    "<p:sp><p:nvSpPr>"
    '<p:cNvPr id="2" name="Slide Image Placeholder 1"/>'
    "<p:cNvSpPr><a:spLocks noGrp=\"1\"/></p:cNvSpPr>"
    '<p:nvPr><p:ph type="sldImg" idx="2"/></p:nvPr>'
    "</p:nvSpPr><p:spPr/>"
    "<p:txBody><a:bodyPr/><a:lstStyle/>"
    "<a:p><a:endParaRPr lang=\"zh-CN\"/></a:p></p:txBody></p:sp>"
    "<p:sp><p:nvSpPr>"
    '<p:cNvPr id="3" name="Notes Placeholder 3"/>'
    "<p:cNvSpPr><a:spLocks noGrp=\"1\"/></p:cNvSpPr>"
    '<p:nvPr><p:ph type="body" idx="1"/></p:nvPr>'
    "</p:nvSpPr><p:spPr/>"
    "<p:txBody><a:bodyPr/><a:lstStyle/>%s</p:txBody></p:sp>"
    "</p:spTree></p:cSld>"
    "<p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>"
    "</p:notes>"
) % (NS_A, NS_R, NS_P, "%s")

NOTES_MASTER_XML = (
    XML_DECL +
    '<p:notesMaster xmlns:a="%s" xmlns:r="%s" xmlns:p="%s">'
    "<p:cSld><p:spTree>"
    "<p:nvGrpSpPr><p:cNvPr id=\"1\" name=\"\"/>"
    "<p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>"
    "<p:grpSpPr><a:xfrm><a:off x=\"0\" y=\"0\"/>"
    "<a:ext cx=\"0\" cy=\"0\"/><a:chOff x=\"0\" y=\"0\"/>"
    "<a:chExt cx=\"0\" cy=\"0\"/></a:xfrm></p:grpSpPr>"
    "<p:sp><p:nvSpPr>"
    '<p:cNvPr id="2" name="Slide Image Placeholder 1"/>'
    "<p:cNvSpPr><a:spLocks noGrp=\"1\"/></p:cNvSpPr>"
    '<p:nvPr><p:ph type="sldImg" idx="1"/></p:nvPr>'
    "</p:nvSpPr><p:spPr/>"
    "<p:txBody><a:bodyPr/><a:lstStyle/>"
    "<a:p><a:endParaRPr lang=\"zh-CN\"/></a:p></p:txBody></p:sp>"
    "<p:sp><p:nvSpPr>"
    '<p:cNvPr id="3" name="Notes Placeholder 2"/>'
    "<p:cNvSpPr><a:spLocks noGrp=\"1\"/></p:cNvSpPr>"
    '<p:nvPr><p:ph type="body" idx="2"/></p:nvPr>'
    "</p:nvSpPr><p:spPr/>"
    "<p:txBody><a:bodyPr/><a:lstStyle/>"
    "<a:p><a:endParaRPr lang=\"zh-CN\"/></a:p></p:txBody></p:sp>"
    "<p:sp><p:nvSpPr>"
    '<p:cNvPr id="4" name="Slide Number Placeholder 3"/>'
    "<p:cNvSpPr><a:spLocks noGrp=\"1\"/></p:cNvSpPr>"
    '<p:nvPr><p:ph type="sldNum" idx="3"/></p:nvPr>'
    "</p:nvSpPr><p:spPr/>"
    "<p:txBody><a:bodyPr/><a:lstStyle/>"
    "<a:p><a:fld id=\"{1D8BD707-D9CF-40AE-B4C6-C98DA3205C09}\" "
    'type="slidenum"><a:rPr lang="zh-CN" dirty="0"/>'
    "<a:t>1</a:t></a:fld><a:endParaRPr lang=\"zh-CN\"/></a:p>"
    "</p:txBody></p:sp>"
    "</p:spTree></p:cSld>"
    '<p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" '
    'accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" '
    'accent6="accent6" hlink="hlink" folHlink="folHlink"/>'
    "<p:notesStyle>"
    '<a:lvl1pPr algn="l"><a:defRPr sz="1200" kern="1200">'
    '<a:solidFill><a:schemeClr val="tx1"/></a:solidFill>'
    '<a:latin typeface="+mn-lt"/><a:ea typeface="+mn-ea"/>'
    '<a:cs typeface="+mn-cs"/></a:defRPr></a:lvl1pPr>'
    "</p:notesStyle>"
    "</p:notesMaster>"
) % (NS_A, NS_R, NS_P)


def rels_xml(rel_list):
    body = "".join(
        '<Relationship Id="%s" Type="%s" Target="%s"/>'
        % (r["id"], r["type"], r["target"]) for r in rel_list)
    return (XML_DECL +
            '<Relationships xmlns="http://schemas.openxmlformats.org/'
            'package/2006/relationships">%s</Relationships>' % body)


# ---------------------------------------------------------------- 内容类型

def ensure_content_types(parts, new_overrides, new_defaults):
    ct = parts["[Content_Types].xml"].decode("utf-8")
    for ext, ctype in new_defaults.items():
        if ('<Default Extension="%s"' % ext) not in ct:
            ct = ct.replace("</Types>",
                            '<Default Extension="%s" ContentType="%s"/>'
                            "</Types>" % (ext, ctype))
    for part_name, ctype in new_overrides.items():
        if ('PartName="/%s"' % part_name) not in ct:
            ct = ct.replace("</Types>",
                            '<Override PartName="/%s" ContentType="%s"/>'
                            "</Types>" % (part_name, ctype))
    parts["[Content_Types].xml"] = ct.encode("utf-8")


def patch_presentation(parts, add_slide_rids, notes_master_rid=None,
                       drop_rids=None):
    """在 presentation.xml 中登记新页/备注母版，删除 drop 页；字符串级补丁。"""
    pres = parts["ppt/presentation.xml"].decode("utf-8")
    info = parse_presentation(parts)
    sid = info["max_sldid"]
    insert = ""
    for rid in add_slide_rids:
        sid += 1
        insert += '<p:sldId id="%d" r:id="%s"/>' % (sid, rid)
    if insert:
        if "</p:sldIdLst>" in pres:
            pres = pres.replace("</p:sldIdLst>", insert + "</p:sldIdLst>")
        elif "<p:sldIdLst/>" in pres:
            pres = pres.replace("<p:sldIdLst/>",
                                "<p:sldIdLst>%s</p:sldIdLst>" % insert)
        else:
            # sldIdLst 缺失：在 notesSz/sldSz 之前补一个（按 schema 顺序靠后放）
            m = re.search(r"<p:(notesSz|sldSz)\b", pres)
            if m:
                pres = (pres[:m.start()] + "<p:sldIdLst>%s</p:sldIdLst>"
                        % insert + pres[m.start():])
            else:
                pres = pres.replace("</p:presentation>",
                                    "<p:sldIdLst>%s</p:sldIdLst>"
                                    "</p:presentation>" % insert)
    if drop_rids:
        for rid in drop_rids:
            pres = re.sub(r'<p:sldId[^>]*r:id="%s"[^>]*/>' % re.escape(rid),
                          "", pres)
    if notes_master_rid and "notesMasterIdLst" not in pres:
        nm = ('<p:notesMasterIdLst><p:notesMasterId r:id="%s"/>'
              "</p:notesMasterIdLst>" % notes_master_rid)
        if "</p:sldMasterIdLst>" in pres:
            pres = pres.replace("</p:sldMasterIdLst>",
                                "</p:sldMasterIdLst>" + nm)
        else:
            m = re.search(r"<p:sldIdLst", pres)
            pres = pres[:m.start()] + nm + pres[m.start():]
    if "<p:notesSz" not in pres:
        m = re.search(r"(<p:sldSz[^>]*/>)", pres)
        if m:
            pres = pres.replace(m.group(1),
                                m.group(1) + '<p:notesSz cx="6858000" '
                                'cy="9144000"/>')
    parts["ppt/presentation.xml"] = pres.encode("utf-8")


def patch_app_props(parts, n_slides, n_notes):
    name = "docProps/app.xml"
    if name not in parts:
        return
    app = parts[name].decode("utf-8")
    app = re.sub(r"<Slides>\d+</Slides>", "<Slides>%d</Slides>" % n_slides,
                 app)
    if "<Notes>" in app:
        app = re.sub(r"<Notes>\d+</Notes>", "<Notes>%d</Notes>" % n_notes,
                     app)
    parts[name] = app.encode("utf-8")


# ---------------------------------------------------------------- 图框预设

def resolve_box(img, slide_cx, slide_cy):
    """把 plan 中的 box 预设或显式坐标解析为 EMU 框。"""
    presets = {
        "right": (0.53, 0.20, 0.43, 0.62),
        "left": (0.04, 0.20, 0.43, 0.62),
        "full": (0.08, 0.18, 0.84, 0.68),
        "bottom": (0.15, 0.48, 0.70, 0.45),
        "center": (0.20, 0.20, 0.60, 0.62),
    }
    if img.get("x") is not None and img.get("cx") is not None:
        return (int(img["x"]), int(img.get("y", 0)),
                int(img["cx"]), int(img.get("cy", 0)))
    name = img.get("box", "right")
    fx, fy, fcx, fcy = presets.get(name, presets["right"])
    return (int(slide_cx * fx), int(slide_cy * fy),
            int(slide_cx * fcx), int(slide_cy * fcy))


# ---------------------------------------------------------------- 主构建

def build(plan, template_path, deck_path, out_path, report_path):
    log = []
    warnings = []
    mode = plan.get("mode") or ("edit" if deck_path else "new")
    src = deck_path if mode == "edit" else template_path
    if not src or not os.path.isfile(src):
        raise BuildError("缺少模板/起始 deck：mode=%s, template=%s, deck=%s"
                         % (mode, template_path, deck_path))
    parts = read_parts(src)
    if "ppt/presentation.xml" not in parts:
        raise BuildError("%s 不是有效的 PPTX（缺 ppt/presentation.xml）" % src)

    # .potx 模板 -> 输出按 .pptx 登记
    ct_txt = parts["[Content_Types].xml"].decode("utf-8")
    if "presentationml.template.main+xml" in ct_txt:
        ct_txt = ct_txt.replace("presentationml.template.main+xml",
                                "presentationml.presentation.main+xml")
        parts["[Content_Types].xml"] = ct_txt.encode("utf-8")
        log.append("template .potx re-registered as .pptx")

    info = parse_presentation(parts)
    slide_cx, slide_cy = info["cx"], info["cy"]
    layouts = parse_layouts(parts)
    log.append("slide size: %d x %d EMU; layouts: %d"
               % (slide_cx, slide_cy, len(layouts)))

    pres_rels = list(info["rels"])
    next_rid = info["max_rid"] + 1
    slide_nums = [int(m.group(1)) for n in parts for m in
                  [re.match(r"ppt/slides/slide(\d+)\.xml$", n)] if m]
    notes_nums = [int(m.group(1)) for n in parts for m in
                  [re.match(r"ppt/notesSlides/notesSlide(\d+)\.xml$", n)]
                  if m]
    media_nums = []
    for n in parts:
        m = re.match(r"ppt/media/image(\d+)\.", n)
        if m:
            media_nums.append(int(m.group(1)))
    next_slide_num = max(slide_nums) + 1 if slide_nums else 1
    next_notes_num = max(notes_nums) + 1 if notes_nums else 1
    next_media_num = max(media_nums) + 1 if media_nums else 1

    # edit 模式：既有页顺序（sldIdLst 中 r:id -> 目标 part）
    rid2slide = {r["id"]: "ppt/" + r["target"]
                 for r in pres_rels if r["type"] == RT_SLIDE
                 and not r["target"].startswith("/")}
    pres_xml_now = info["pres_xml"]
    slide_order = re.findall(r'<p:sldId[^>]*r:id="([^"]+)"', pres_xml_now)
    existing_slides = [rid2slide[r] for r in slide_order if r in rid2slide]
    log.append("existing slides: %d (%s mode)"
               % (len(existing_slides), mode))

    new_overrides = {}
    new_defaults = {}
    added_pres_rids = []
    drop_pres_rids = []
    notes_master_needed = False
    slides_written = []
    notes_written = 0

    # 备注母版：若无则创建
    notes_master_part = None
    for r in pres_rels:
        if r["type"] == RT_NOTES_MASTER:
            notes_master_part = "ppt/" + r["target"]
    theme_part = None
    for n in parts:
        if re.match(r"ppt/theme/theme\d+\.xml$", n):
            theme_part = n
            break

    def ensure_notes_master():
        nonlocal notes_master_needed, notes_master_part, next_rid
        if notes_master_part:
            return notes_master_part
        notes_master_part = "ppt/notesMasters/notesMaster1.xml"
        parts[notes_master_part] = NOTES_MASTER_XML.encode("utf-8")
        rels = [{"id": "rId1", "type": RT_THEME,
                 "target": "../theme/" + os.path.basename(theme_part)}
                ] if theme_part else []
        parts["ppt/notesMasters/_rels/notesMaster1.xml.rels"] = \
            rels_xml(rels).encode("utf-8")
        new_overrides[notes_master_part] = CT_NOTES_MASTER
        pres_rels.append({"id": "rId%d" % next_rid, "type": RT_NOTES_MASTER,
                          "target": "notesMasters/notesMaster1.xml"})
        notes_master_needed = "rId%d" % next_rid
        next_rid += 1
        log.append("created minimal notesMaster1.xml")
        return notes_master_part

    def slide_shapes_xml(slide, layout, img_rids, shape_id_start=2):
        """生成一页的 spTree 形状 XML；返回 (xml, warnings)。"""
        shapes = []
        sid = shape_id_start
        tph = title_ph_of(layout)
        bphs = body_phs_of(layout)
        title = (slide.get("title") or "").strip()
        subtitle = (slide.get("subtitle") or "").strip()
        if len(title) > 60:
            warnings.append("slide %s: 标题 %d 字，超过 60 字上限，应精简"
                            % (slide.get("id"), len(title)))
        if tph and title:
            shapes.append(placeholder_sp_xml(
                sid, "Title", tph["type"], tph["idx"],
                para_xml(title)))
            sid += 1
        elif title:
            # 版式无标题占位符：显式文本框（记录警告）
            box = (int(slide_cx * 0.05), int(slide_cy * 0.04),
                   int(slide_cx * 0.90), int(slide_cy * 0.12))
            shapes.append(textbox_sp_xml(
                sid, "TitleText", box,
                para_xml(title, sz=2800)))
            sid += 1
            warnings.append("slide %s: 版式 %s 无标题占位符，标题改用文本框"
                            % (slide.get("id"), layout["part"]))
        # 副标题（title 版式）
        if subtitle:
            sub = None
            for p in bphs:
                if p["type"] == "subTitle":
                    sub = p
                    break
            if sub:
                shapes.append(placeholder_sp_xml(
                    sid, "Subtitle", "subTitle", sub["idx"],
                    para_xml(subtitle)))
                sid += 1
            else:
                box = (int(slide_cx * 0.10), int(slide_cy * 0.55),
                       int(slide_cx * 0.80), int(slide_cy * 0.15))
                shapes.append(textbox_sp_xml(sid, "SubtitleText", box,
                                             para_xml(subtitle, sz=1800)))
                sid += 1
        # 正文
        bullets = slide.get("bullets") or []
        body2 = slide.get("body2") or []
        main_bodies = [p for p in bphs if p["type"] != "subTitle"]
        if (bullets or body2) and main_bodies:
            merge_body2 = body2 and len(main_bodies) < 2
            paras = "".join(para_xml(b.get("text", ""), b.get("level", 0),
                                     sz=b.get("font_size"))
                            for b in bullets)
            if merge_body2:
                # 版式仅一个正文占位符：body2 并入正文末尾，不得丢内容
                warnings.append("slide %s: 版式仅 1 个正文占位符，body2 已"
                                "并入正文末尾" % slide.get("id"))
                paras += "".join(para_xml(b.get("text", ""),
                                          b.get("level", 0),
                                          sz=b.get("font_size"))
                                 for b in body2)
            if not paras:
                paras = para_xml("")   # txBody 至少一段，防空正文非法 XML
            shapes.append(placeholder_sp_xml(
                sid, "Content", "body", main_bodies[0]["idx"], paras))
            sid += 1
            if body2 and not merge_body2:
                paras2 = "".join(para_xml(b.get("text", ""),
                                          b.get("level", 0),
                                          sz=b.get("font_size"))
                                 for b in body2)
                shapes.append(placeholder_sp_xml(
                    sid, "Content2", "body", main_bodies[1]["idx"], paras2))
                sid += 1
        elif bullets or body2:
            if body2:
                warnings.append("slide %s: 版式无正文占位符，body2 随正文"
                                "并入显式文本框" % slide.get("id"))
            box = (int(slide_cx * 0.05), int(slide_cy * 0.17),
                   int(slide_cx * 0.90 if not img_rids else slide_cx * 0.48),
                   int(slide_cy * 0.75))
            paras = "".join(para_xml(b.get("text", ""), b.get("level", 0),
                                     sz=b.get("font_size"))
                            for b in (bullets + body2))
            shapes.append(textbox_sp_xml(sid, "ContentText", box, paras))
            sid += 1
        # 图片
        for img, rid, data in img_rids:
            box = resolve_box(img, slide_cx, slide_cy)
            sz_img = image_size(data)
            if sz_img:
                box = fit_box(sz_img[0], sz_img[1], box)
            else:
                warnings.append("slide %s: 无法解析图片尺寸 %s，按框拉伸"
                                % (slide.get("id"), img.get("file")))
            shapes.append(pic_xml(sid, os.path.basename(img["file"]),
                                  img.get("caption") or "", rid, box))
            sid += 1
            cap = (img.get("caption") or "").strip()
            if cap:
                cap_box = (box[0], box[1] + box[3] + int(slide_cy * 0.005),
                           box[2], int(slide_cy * 0.06))
                cap_paras = ('<a:p><a:pPr lvl="0"/>%s</a:p>'
                             % run_xml(cap, sz=1050, color_scheme="tx1"))
                shapes.append(textbox_sp_xml(sid, "Caption", cap_box,
                                             cap_paras))
                sid += 1
        return "".join(shapes)

    def make_notes(notes_text):
        paras = "".join(para_xml(line) for line in
                        (notes_text or "").split("\n") if line.strip()) \
            or para_xml("（本页无备注）")
        return (NOTES_TMPL % paras).encode("utf-8")

    def collect_images(slide):
        out = []
        for img in slide.get("images") or []:
            f = img.get("file")
            if not f or not os.path.isfile(f):
                warnings.append("slide %s: 图片缺失 %s（跳过，记入不确定性）"
                                % (slide.get("id"), f))
                continue
            with open(f, "rb") as fh:
                data = fh.read()
            ext = os.path.splitext(f)[1].lstrip(".").lower() or "png"
            out.append((img, data, ext))
        return out

    total_slides = len(existing_slides)
    for slide in plan.get("slides") or []:
        action = slide.get("action", "new")
        if action == "drop" and mode == "edit":
            tgt = slide.get("target_slide")
            if tgt and 1 <= tgt <= len(slide_order):
                drop_pres_rids.append(slide_order[tgt - 1])
                total_slides -= 1
                log.append("drop slide #%d" % tgt)
            continue
        if action == "keep":
            continue

        layout_hint = slide.get("layout", "content")
        layout = pick_layout(layout_hint, layouts, log)
        imgs = collect_images(slide)

        # 媒体文件登记：记录确切的媒体部件名，后续分支直接引用
        mime = {"png": "image/png", "jpg": "image/jpeg",
                "jpeg": "image/jpeg", "gif": "image/gif",
                "bmp": "image/bmp"}
        img_entries = []
        for img, data, ext in imgs:
            if ext not in mime:
                warnings.append("slide %s: 图片格式 %s 不支持（仅 png/jpg/"
                                "gif/bmp），已跳过" % (slide.get("id"), ext))
                continue
            mname = "ppt/media/image%d.%s" % (next_media_num, ext)
            parts[mname] = data
            new_defaults.setdefault(ext, mime[ext])
            img_entries.append({"img": img, "data": data, "media": mname})
            next_media_num += 1

        notes_text = (slide.get("notes") or "").strip()
        if not notes_text:
            warnings.append("slide %s: 缺讲解备注" % slide.get("id"))

        if action == "replace" and mode == "edit":
            tgt = slide.get("target_slide")
            if not tgt or not (1 <= tgt <= len(existing_slides)):
                warnings.append("slide %s: target_slide=%s 无效，改为 new"
                                % (slide.get("id"), tgt))
                action = "new"
            else:
                part = existing_slides[tgt - 1]
                base = os.path.basename(part)
                rels_name = "ppt/slides/_rels/%s.rels" % base
                old_rels = parts.get(rels_name, b"").decode("utf-8")
                kept, max_old = [], 0
                for rm in re.finditer(r"<Relationship\b[^>]*>", old_rels):
                    tag = rm.group(0)
                    rtype = re.search(r'Type="([^"]+)"', tag).group(1)
                    rid = re.search(r'Id="([^"]+)"', tag).group(1)
                    mnum = re.match(r"rId(\d+)$", rid)
                    if mnum:
                        max_old = max(max_old, int(mnum.group(1)))
                    if rtype in (RT_SLIDE_LAYOUT, RT_NOTES_SLIDE):
                        target = re.search(r'Target="([^"]+)"',
                                           tag).group(1)
                        kept.append({"id": rid, "type": rtype,
                                     "target": target})
                # replace 时使用该页原版式（保持模板一致性），除非显式指定
                if not slide.get("layout_explicit"):
                    for kr in kept:
                        if kr["type"] == RT_SLIDE_LAYOUT:
                            lpart = "ppt/slideLayouts/" + \
                                os.path.basename(kr["target"])
                            for lay in layouts:
                                if lay["part"] == lpart:
                                    layout = lay
                final_rids = []
                for i, entry in enumerate(img_entries):
                    rid = "rId%d" % (max_old + 1 + i)
                    kept.append({"id": rid, "type": RT_IMAGE,
                                 "target": "../media/" +
                                 os.path.basename(entry["media"])})
                    final_rids.append((entry["img"], rid, entry["data"]))
                shapes = slide_shapes_xml(slide, layout, final_rids)
                parts[part] = (SLIDE_TMPL % shapes).encode("utf-8")
                # 备注：重写既有 notesSlide 或新建
                notes_rel = [k for k in kept if k["type"] == RT_NOTES_SLIDE]
                if notes_rel:
                    npart = "ppt/notesSlides/" + \
                        os.path.basename(notes_rel[0]["target"])
                    parts[npart] = make_notes(notes_text)
                else:
                    ensure_notes_master()
                    npart = "ppt/notesSlides/notesSlide%d.xml" % \
                        next_notes_num
                    next_notes_num += 1
                    parts[npart] = make_notes(notes_text)
                    nbase = os.path.basename(npart)
                    parts["ppt/notesSlides/_rels/%s.rels" % nbase] = \
                        rels_xml([
                            {"id": "rId1", "type": RT_NOTES_MASTER,
                             "target": "../notesMasters/" +
                             os.path.basename(notes_master_part)},
                            {"id": "rId2", "type": RT_SLIDE,
                             "target": "../slides/" + base},
                        ]).encode("utf-8")
                    new_overrides[npart] = CT_NOTES
                    kept.append({"id": "rId%d" % (max_old + 1 +
                                                  len(img_entries)),
                                 "type": RT_NOTES_SLIDE,
                                 "target": "../notesSlides/" + nbase})
                    notes_written += 1
                parts[rels_name] = rels_xml(kept).encode("utf-8")
                slides_written.append(
                    {"id": slide.get("id"), "action": "replace",
                     "part": part, "layout": layout["part"],
                     "images": len(img_entries)})
                log.append("replace slide #%d -> %s" % (tgt, part))
                continue

        # action == new
        ensure_notes_master()
        num = next_slide_num
        next_slide_num += 1
        part = "ppt/slides/slide%d.xml" % num
        base = "slide%d.xml" % num
        layout_base = os.path.basename(layout["part"])
        local = [{"id": "rId1", "type": RT_SLIDE_LAYOUT,
                  "target": "../slideLayouts/" + layout_base}]
        final_rids = []
        for i, entry in enumerate(img_entries):
            rid = "rId%d" % (i + 2)
            local.append({"id": rid, "type": RT_IMAGE,
                          "target": "../media/" +
                          os.path.basename(entry["media"])})
            final_rids.append((entry["img"], rid, entry["data"]))
        notes_num = next_notes_num
        next_notes_num += 1
        npart = "ppt/notesSlides/notesSlide%d.xml" % notes_num
        local.append({"id": "rId%d" % (len(img_entries) + 2),
                      "type": RT_NOTES_SLIDE,
                      "target": "../notesSlides/notesSlide%d.xml"
                      % notes_num})
        shapes = slide_shapes_xml(slide, layout, final_rids)
        parts[part] = (SLIDE_TMPL % shapes).encode("utf-8")
        parts["ppt/slides/_rels/%s.rels" % base] = \
            rels_xml(local).encode("utf-8")
        parts[npart] = make_notes(notes_text)
        parts["ppt/notesSlides/_rels/notesSlide%d.xml.rels" % notes_num] = \
            rels_xml([
                {"id": "rId1", "type": RT_NOTES_MASTER,
                 "target": "../notesMasters/" +
                 os.path.basename(notes_master_part)},
                {"id": "rId2", "type": RT_SLIDE,
                 "target": "../slides/" + base},
            ]).encode("utf-8")
        new_overrides[part] = CT_SLIDE
        new_overrides[npart] = CT_NOTES
        prid = "rId%d" % next_rid
        next_rid += 1
        pres_rels.append({"id": prid, "type": RT_SLIDE,
                          "target": "slides/" + base})
        added_pres_rids.append(prid)
        total_slides += 1
        notes_written += 1
        slides_written.append({"id": slide.get("id"), "action": "new",
                               "part": part, "layout": layout["part"],
                               "images": len(img_entries)})
        log.append("new slide %s -> %s (layout %s)"
                   % (slide.get("id"), part, layout_base))

    # 登记 presentation 层
    parts["ppt/_rels/presentation.xml.rels"] = \
        rels_xml(pres_rels).encode("utf-8")
    patch_presentation(parts, added_pres_rids,
                       notes_master_rid=notes_master_needed or None,
                       drop_rids=drop_pres_rids or None)
    # 补丁核验：新增页必须真的进入了 sldIdLst（前缀异常时不得静默失败）
    pres_now = parts["ppt/presentation.xml"].decode("utf-8")
    for rid in added_pres_rids:
        if ('r:id="%s"' % rid) not in pres_now:
            raise BuildError(
                "presentation.xml 补丁失败：%s 未进入 sldIdLst"
                "（模板使用了非常规命名空间前缀？）" % rid)
    for rid in drop_pres_rids:
        if re.search(r'<p:sldId[^>]*r:id="%s"' % re.escape(rid), pres_now):
            raise BuildError(
                "presentation.xml 补丁失败：%s 未被移除" % rid)
    ensure_content_types(parts, new_overrides, new_defaults)
    n_notes_total = len([n for n in parts
                         if re.match(r"ppt/notesSlides/notesSlide\d+\.xml$",
                                     n)])
    patch_app_props(parts, total_slides, n_notes_total)

    write_parts(out_path, parts)
    report = {"mode": mode, "source": src, "out": out_path,
              "slides_written": slides_written,
              "total_slides": total_slides,
              "notes_written": notes_written,
              "notes_master_created": bool(notes_master_needed),
              "log": log, "warnings": warnings}
    if report_path:
        with open(report_path, "w", encoding="utf-8") as f:
            json.dump(report, f, ensure_ascii=False, indent=2)
    return report


def main(argv=None):
    ap = argparse.ArgumentParser(description="stdlib PPTX builder/editor")
    ap.add_argument("--plan", required=True, help="page_plan.json")
    ap.add_argument("--out", required=True, help="输出 deck.pptx")
    ap.add_argument("--template", help="模板 .pptx/.potx（new 模式）")
    ap.add_argument("--deck", help="起始 deck（edit 模式）")
    ap.add_argument("--report", help="build_log.json 输出路径")
    args = ap.parse_args(argv)
    with open(args.plan, "r", encoding="utf-8") as f:
        plan = json.load(f)
    try:
        report = build(plan, args.template, args.deck, args.out,
                       args.report)
    except BuildError as exc:
        print("BUILD-ERROR: %s" % exc, file=sys.stderr)
        return 2
    for w in report["warnings"]:
        print("WARN: %s" % w, file=sys.stderr)
    print("OK: %s (%d slides, %d notes)"
          % (args.out, report["total_slides"], report["notes_written"]))
    return 0


if __name__ == "__main__":
    sys.exit(main())
