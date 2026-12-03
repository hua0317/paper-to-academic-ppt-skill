#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""selfcheck.py — Skill 内置回归题集（修改任何脚本后必须先复跑）。

用例：
  pass-1  new 模式：合成模板 + 4 页计划（标题/正文/挂图/双栏）构建+核验通过
  pass-2  python-pptx 交叉验证（环境有 python-pptx 时）：能打开、页数对、
          备注在、图片在
  pass-3  edit 模式：replace 第 2 页 + drop 第 3 页，页数与备注正确
  det-1   证据闭合：引用不存在的 Figure 99 必须报错
  det-2   溢出估计：超长正文必须报 overflow
  det-3   页数超限：slide_limit=2 但 4 页必须报错
  det-4   模板保真：母版被改动必须报错（用篡改副本比对）
退出码：0 全部符合预期；1 有不符合项。
"""
import json
import os
import shutil
import struct
import sys
import tempfile
import zipfile
import zlib

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)

import pptx_build   # noqa: E402
import deck_check   # noqa: E402

XMLD = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n'
NS_A = pptx_build.NS_A
NS_P = pptx_build.NS_P
NS_R = pptx_build.NS_R


def make_image_pdf(path):
    """生成含一张内嵌位图的最小合法 PDF（stdlib，供幂等性回归）。"""
    rgb = bytes([200, 30, 30] * 4)          # 2x2 像素
    img = zlib.compress(rgb)
    content = b"q 100 0 0 100 50 500 cm /Im1 Do Q"
    objs = [
        b"<< /Type /Catalog /Pages 2 0 R >>",
        b"<< /Type /Pages /Kids [3 0 R] /Count 1 >>",
        b"<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] "
        b"/Resources << /XObject << /Im1 5 0 R >> >> /Contents 4 0 R >>",
        b"<< /Length %d >>\nstream\n" % len(content) + content
        + b"\nendstream",
        b"<< /Type /XObject /Subtype /Image /Width 2 /Height 2 "
        b"/ColorSpace /DeviceRGB /BitsPerComponent 8 "
        b"/Filter /FlateDecode /Length %d >>\nstream\n" % len(img)
        + img + b"\nendstream",
    ]
    out = b"%PDF-1.4\n"
    offsets = []
    for i, body in enumerate(objs, 1):
        offsets.append(len(out))
        out += b"%d 0 obj\n" % i + body + b"\nendobj\n"
    xref_pos = len(out)
    out += b"xref\n0 %d\n" % (len(objs) + 1)
    out += b"0000000000 65535 f \n"
    for off in offsets:
        out += b"%010d 00000 n \n" % off
    out += (b"trailer\n<< /Size %d /Root 1 0 R >>\nstartxref\n%d\n%%%%EOF"
            % (len(objs) + 1, xref_pos))
    with open(path, "wb") as f:
        f.write(out)


def make_png(w, h, rgb=(200, 30, 30)):
    """生成合法 PNG（纯色）。"""
    def chunk(tag, data):
        c = tag + data
        return struct.pack(">I", len(data)) + c + \
            struct.pack(">I", zlib.crc32(c) & 0xffffffff)
    ihdr = struct.pack(">IIBBBBB", w, h, 8, 2, 0, 0, 0)
    row = b"\x00" + bytes(rgb) * w
    raw = row * h
    return (b"\x89PNG\r\n\x1a\n" + chunk(b"IHDR", ihdr)
            + chunk(b"IDAT", zlib.compress(raw)) + chunk(b"IEND", b""))


THEME_XML = XMLD + (
    '<a:theme xmlns:a="%s" name="SelfCheck">'
    "<a:themeElements>"
    "<a:clrScheme name=\"Office\">"
    "<a:dk1><a:sysClr val=\"windowText\" lastClr=\"000000\"/></a:dk1>"
    "<a:lt1><a:sysClr val=\"window\" lastClr=\"FFFFFF\"/></a:lt1>"
    "<a:dk2><a:srgbClr val=\"44546A\"/></a:dk2>"
    "<a:lt2><a:srgbClr val=\"E7E6E6\"/></a:lt2>"
    "<a:accent1><a:srgbClr val=\"4472C4\"/></a:accent1>"
    "<a:accent2><a:srgbClr val=\"ED7D31\"/></a:accent2>"
    "<a:accent3><a:srgbClr val=\"A5A5A5\"/></a:accent3>"
    "<a:accent4><a:srgbClr val=\"FFC000\"/></a:accent4>"
    "<a:accent5><a:srgbClr val=\"5B9BD5\"/></a:accent5>"
    "<a:accent6><a:srgbClr val=\"70AD47\"/></a:accent6>"
    "<a:hlink><a:srgbClr val=\"0563C1\"/></a:hlink>"
    "<a:folHlink><a:srgbClr val=\"954F72\"/></a:folHlink>"
    "</a:clrScheme>"
    "<a:fontScheme name=\"Office\">"
    "<a:majorFont><a:latin typeface=\"Calibri Light\"/>"
    "<a:ea typeface=\"\"/><a:cs typeface=\"\"/></a:majorFont>"
    "<a:minorFont><a:latin typeface=\"Calibri\"/>"
    "<a:ea typeface=\"\"/><a:cs typeface=\"\"/></a:minorFont>"
    "</a:fontScheme>"
    "<a:fmtScheme name=\"Office\">"
    "<a:fillStyleLst>"
    "<a:solidFill><a:schemeClr val=\"phClr\"/></a:solidFill>"
    "<a:solidFill><a:schemeClr val=\"phClr\"/></a:solidFill>"
    "<a:solidFill><a:schemeClr val=\"phClr\"/></a:solidFill>"
    "</a:fillStyleLst>"
    "<a:lnStyleLst>"
    "<a:ln w=\"6350\"><a:solidFill><a:schemeClr val=\"phClr\"/></a:solidFill></a:ln>"
    "<a:ln w=\"12700\"><a:solidFill><a:schemeClr val=\"phClr\"/></a:solidFill></a:ln>"
    "<a:ln w=\"19050\"><a:solidFill><a:schemeClr val=\"phClr\"/></a:solidFill></a:ln>"
    "</a:lnStyleLst>"
    "<a:effectStyleLst><a:effectStyle><a:effectLst/></a:effectStyle>"
    "<a:effectStyle><a:effectLst/></a:effectStyle>"
    "<a:effectStyle><a:effectLst/></a:effectStyle></a:effectStyleLst>"
    "<a:bgFillStyleLst>"
    "<a:solidFill><a:schemeClr val=\"phClr\"/></a:solidFill>"
    "<a:solidFill><a:schemeClr val=\"phClr\"/></a:solidFill>"
    "<a:solidFill><a:schemeClr val=\"phClr\"/></a:solidFill>"
    "</a:bgFillStyleLst>"
    "</a:fmtScheme>"
    "</a:themeElements></a:theme>") % NS_A


def layout_xml(name, ltype, phs):
    """phs: [(type, idx, box|None)]"""
    shapes = []
    sid = 2
    for phtype, idx, box in phs:
        type_attr = ' type="%s"' % phtype if phtype != "body" else ""
        idx_attr = ' idx="%s"' % idx if idx not in (None, "0") else ""
        xf = ""
        if box:
            xf = ('<a:xfrm><a:off x="%d" y="%d"/>'
                  '<a:ext cx="%d" cy="%d"/></a:xfrm>' % box)
        shapes.append(
            "<p:sp><p:nvSpPr>"
            '<p:cNvPr id="%d" name="%s %d"/>'
            "<p:cNvSpPr><a:spLocks noGrp=\"1\"/></p:cNvSpPr>"
            "<p:nvPr><p:ph%s%s/></p:nvPr></p:nvSpPr>"
            "<p:spPr>%s</p:spPr>"
            "<p:txBody><a:bodyPr/><a:lstStyle/>"
            "<a:p><a:endParaRPr lang=\"zh-CN\"/></a:p></p:txBody>"
            "</p:sp>" % (sid, name, sid, type_attr, idx_attr, xf))
        sid += 1
    return XMLD + (
        '<p:sldLayout xmlns:a="%s" xmlns:r="%s" xmlns:p="%s" '
        'type="%s" preserve="1">'
        '<p:cSld name="%s"><p:spTree>'
        "<p:nvGrpSpPr><p:cNvPr id=\"1\" name=\"\"/>"
        "<p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>"
        "<p:grpSpPr><a:xfrm><a:off x=\"0\" y=\"0\"/>"
        "<a:ext cx=\"0\" cy=\"0\"/><a:chOff x=\"0\" y=\"0\"/>"
        "<a:chExt cx=\"0\" cy=\"0\"/></a:xfrm></p:grpSpPr>"
        "%s</p:spTree></p:cSld>"
        "<p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>"
        "</p:sldLayout>") % (NS_A, NS_R, NS_P, ltype, name, "".join(shapes))


def make_template(path):
    """合成最小但完整的模板：1 母版 + 4 版式（标题/内容/双栏/空白）。"""
    W, H = 12192000, 6858000
    layouts = [
        layout_xml("Title Slide", "title",
                   [("ctrTitle", "0", None), ("subTitle", "1", None)]),
        layout_xml("Title and Content", "obj",
                   [("title", "0", (685800, 152400, 10820400, 1143000)),
                    ("body", "1", (685800, 1524000, 10820400, 4572000))]),
        layout_xml("Two Content", "twoObj",
                   [("title", "0", (685800, 152400, 10820400, 1143000)),
                    ("body", "1", (685800, 1524000, 5300000, 4572000)),
                    ("body", "2", (6200000, 1524000, 5300000, 4572000))]),
        layout_xml("Blank", "blank", []),
    ]
    layout_ids = "".join('<p:sldLayoutId id="%d" r:id="rId%d"/>'
                         % (2147483649 + i, i + 1) for i in range(4))
    master = XMLD + (
        '<p:sldMaster xmlns:a="%s" xmlns:r="%s" xmlns:p="%s">'
        "<p:cSld><p:spTree>"
        "<p:nvGrpSpPr><p:cNvPr id=\"1\" name=\"\"/>"
        "<p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>"
        "<p:grpSpPr><a:xfrm><a:off x=\"0\" y=\"0\"/>"
        "<a:ext cx=\"0\" cy=\"0\"/><a:chOff x=\"0\" y=\"0\"/>"
        "<a:chExt cx=\"0\" cy=\"0\"/></a:xfrm></p:grpSpPr>"
        "</p:spTree></p:cSld>"
        '<p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" '
        'accent1="accent1" accent2="accent2" accent3="accent3" '
        'accent4="accent4" accent5="accent5" accent6="accent6" '
        'hlink="hlink" folHlink="folHlink"/>'
        "<p:sldLayoutIdLst>%s</p:sldLayoutIdLst>"
        "<p:txStyles>"
        "<p:titleStyle><a:lvl1pPr><a:defRPr sz=\"3200\"/></a:lvl1pPr>"
        "</p:titleStyle>"
        "<p:bodyStyle><a:lvl1pPr><a:defRPr sz=\"1800\"/></a:lvl1pPr>"
        "</p:bodyStyle>"
        "<p:otherStyle><a:lvl1pPr><a:defRPr sz=\"1800\"/></a:lvl1pPr>"
        "</p:otherStyle>"
        "</p:txStyles></p:sldMaster>") % (NS_A, NS_R, NS_P, layout_ids)
    master_rels = pptx_build.rels_xml(
        [{"id": "rId%d" % (i + 1), "type": pptx_build.RT_SLIDE_LAYOUT,
          "target": "../slideLayouts/slideLayout%d.xml" % (i + 1)}
         for i in range(4)] +
        [{"id": "rId5", "type": pptx_build.RT_THEME,
          "target": "../theme/theme1.xml"}])
    pres = XMLD + (
        '<p:presentation xmlns:a="%s" xmlns:r="%s" xmlns:p="%s">'
        "<p:sldMasterIdLst><p:sldMasterId id=\"2147483648\" "
        "r:id=\"rId1\"/></p:sldMasterIdLst>"
        "<p:sldIdLst></p:sldIdLst>"
        '<p:sldSz cx="%d" cy="%d" type="wide"/>'
        "</p:presentation>") % (NS_A, NS_R, NS_P, W, H)
    pres_rels = pptx_build.rels_xml([
        {"id": "rId1", "type": pptx_build.RT_SLIDE_MASTER,
         "target": "slideMasters/slideMaster1.xml"},
        {"id": "rId2", "type": pptx_build.RT_THEME,
         "target": "theme/theme1.xml"}])
    overrides = [
        ("/ppt/presentation.xml", pptx_build.CT_PRES),
        ("/ppt/slideMasters/slideMaster1.xml", pptx_build.CT_MASTER),
        ("/ppt/theme/theme1.xml", pptx_build.CT_THEME),
        ("/docProps/core.xml", pptx_build.CT_CORE),
        ("/docProps/app.xml", pptx_build.CT_APP),
    ] + [("/ppt/slideLayouts/slideLayout%d.xml" % (i + 1),
          pptx_build.CT_LAYOUT) for i in range(4)]
    ct = XMLD + ('<Types xmlns="http://schemas.openxmlformats.org/'
                 'package/2006/content-types">'
                 '<Default Extension="xml" ContentType="application/xml"/>'
                 '<Default Extension="rels" ContentType="application/vnd.'
                 'openxmlformats-package.relationships+xml"/>'
                 '<Default Extension="png" ContentType="image/png"/>')
    ct += "".join('<Override PartName="%s" ContentType="%s"/>' % o
                  for o in overrides)
    ct += "</Types>"
    root_rels = XMLD + (
        '<Relationships xmlns="http://schemas.openxmlformats.org/'
        'package/2006/relationships">'
        '<Relationship Id="rId1" Type="%s" Target="ppt/presentation.xml"/>'
        '<Relationship Id="rId2" Type="%s" Target="docProps/core.xml"/>'
        '<Relationship Id="rId3" Type="%s" Target="docProps/app.xml"/>'
        "</Relationships>") % (pptx_build.RT_OFFICE_DOC,
                               pptx_build.RT_CORE, pptx_build.RT_APP)
    core = XMLD + ('<cp:coreProperties xmlns:cp="http://schemas.openxml'
                   '.org/package/2006/metadata/core-properties" '
                   'xmlns:dc="http://purl.org/dc/elements/1.1/">'
                   "<dc:title>selfcheck template</dc:title>"
                   "</cp:coreProperties>")
    app = XMLD + ('<Properties xmlns="http://schemas.openxmlformats.org/'
                  'officeDocument/2006/extended-properties">'
                  "<Slides>0</Slides><Notes>0</Notes></Properties>")
    parts = {
        "[Content_Types].xml": ct.encode(),
        "_rels/.rels": root_rels.encode(),
        "ppt/presentation.xml": pres.encode(),
        "ppt/_rels/presentation.xml.rels": pres_rels.encode(),
        "ppt/slideMasters/slideMaster1.xml": master.encode(),
        "ppt/slideMasters/_rels/slideMaster1.xml.rels":
            master_rels.encode(),
        "ppt/theme/theme1.xml": THEME_XML.encode(),
        "docProps/core.xml": core.encode(),
        "docProps/app.xml": app.encode(),
    }
    for i, lx in enumerate(layouts, 1):
        parts["ppt/slideLayouts/slideLayout%d.xml" % i] = lx.encode()
        parts["ppt/slideLayouts/_rels/slideLayout%d.xml.rels" % i] = \
            pptx_build.rels_xml([{
                "id": "rId1", "type": pptx_build.RT_SLIDE_MASTER,
                "target": "../slideMasters/slideMaster1.xml"}]).encode()
    pptx_build.write_parts(path, parts)


def write_json(path, obj):
    with open(path, "w", encoding="utf-8") as f:
        json.dump(obj, f, ensure_ascii=False, indent=2)


def base_plan(img_path):
    return {
        "case_id": "selfcheck-01",
        "mode": "new",
        "slides": [
            {"id": "S01", "layout": "title", "title": "自检测试报告",
             "subtitle": "方法：合成模板；2026-12-02",
             "notes": "开场 30 秒：说明这是自检演示，引出主线。",
             "evidence": []},
            {"id": "S02", "layout": "content",
             "title": "问题：长文版面经常溢出",
             "bullets": [
                 {"text": "现状：段落直贴导致溢出", "level": 0},
                 {"text": "本文提出页级主张重写", "level": 0},
                 {"text": "证据见第 3 页", "level": 1}],
             "notes": "先讲痛点，再亮主张；被问细节时引用论文第 2 节。",
             "evidence": [{"type": "section", "ref": "Section 2",
                           "page": 2}]},
            {"id": "S03", "layout": "content",
             "title": "结果：准确率提升（Figure 2）",
             "bullets": [{"text": "准确率 92.3%（Table 1）", "level": 0}],
             "images": [{"file": img_path, "box": "right",
                         "caption": "Figure 2 总体结构（论文第 3 页）"}],
             "notes": "强调数值与单位逐字来自 Table 1；示意图不做数据讲。",
             "evidence": [
                 {"type": "figure", "ref": "Figure 2", "page": 3,
                  "quote": "Figure 2: Overall architecture."},
                 {"type": "table", "ref": "Table 1", "page": 4}]},
            {"id": "S04", "layout": "two_content",
             "title": "结论与限制",
             "bullets": [{"text": "结论：主线重写有效", "level": 0}],
             "body2": [{"text": "限制：仅英文论文验证", "level": 0}],
             "notes": "收束到贡献；主动交代限制，预示后续工作。",
             "evidence": [{"type": "section", "ref": "Section 5",
                           "page": 8}]},
        ],
    }


def main():
    results = []
    tmp = tempfile.mkdtemp(prefix="ppt_selfcheck_")
    try:
        tpl = os.path.join(tmp, "template.pptx")
        make_template(tpl)
        img = os.path.join(tmp, "fig.png")
        with open(img, "wb") as f:
            f.write(make_png(640, 360))
        caps = [{"kind": "figure", "label": "Figure 2", "page": 3,
                 "caption": "Figure 2: Overall architecture."},
                {"kind": "table", "label": "Table 1", "page": 4,
                 "caption": "Table 1: Main results."}]
        caps_path = os.path.join(tmp, "captions.json")
        write_json(caps_path, caps)
        fulltext = os.path.join(tmp, "fulltext.md")
        with open(fulltext, "w", encoding="utf-8") as f:
            f.write("<!-- p3 -->\nFigure 2: Overall architecture.\n"
                    "<!-- p4 -->\nTable 1: Main results. Our method "
                    "reaches accuracy 92.3 with 2026 models.\n")
        brief = os.path.join(tmp, "brief.json")
        write_json(brief, {"case_id": "selfcheck-01", "slide_limit": 8})

        # pass-1: 正向构建 + 核验
        plan = base_plan(img)
        plan_path = os.path.join(tmp, "plan.json")
        write_json(plan_path, plan)
        deck = os.path.join(tmp, "deck.pptx")
        rep = pptx_build.build(plan, tpl, None, deck,
                               os.path.join(tmp, "build_log.json"))
        rc, report = deck_check.check(deck, plan_path, caps_path, fulltext,
                                      brief, tpl, None,
                                      os.path.join(tmp, "check.json"))
        ok1 = (rc == 0 and rep["total_slides"] == 4
               and rep["notes_written"] == 4)
        results.append(("pass-1: new 模式构建+核验通过", ok1))

        # pass-2: python-pptx 交叉验证（可选）
        try:
            from pptx import Presentation
            prs = Presentation(deck)
            n = len(list(prs.slides))
            has_notes = all(s.has_notes_slide and
                            s.notes_slide.notes_text_frame.text.strip()
                            for s in prs.slides)
            pics = sum(1 for s in prs.slides for sh in s.shapes
                       if sh.shape_type == 13)
            ok2 = (n == 4 and has_notes and pics == 1)
            results.append(("pass-2: python-pptx 交叉验证（页数/备注/图片）",
                            ok2))
        except ImportError:
            results.append(("pass-2: python-pptx 交叉验证（跳过：未安装）",
                            True))

        # pass-3: edit 模式 replace + drop
        edit_plan = {
            "case_id": "selfcheck-01", "mode": "edit",
            "slides": [
                {"id": "E02", "action": "replace", "target_slide": 2,
                 "title": "改写后的问题页",
                 "bullets": [{"text": "改写要点", "level": 0}],
                 "notes": "这是改写后的新备注，解释为什么换主张。",
                 "evidence": [{"type": "section", "ref": "Section 2",
                               "page": 2}]},
                {"id": "E03", "action": "drop", "target_slide": 3},
            ],
        }
        edit_path = os.path.join(tmp, "edit_plan.json")
        write_json(edit_path, edit_plan)
        deck2 = os.path.join(tmp, "deck2.pptx")
        rep2 = pptx_build.build(edit_plan, None, deck, deck2,
                                os.path.join(tmp, "build_log2.json"))
        rc3, rep3 = deck_check.check(deck2, edit_path, caps_path, fulltext,
                                     brief, None, None, None)
        ok3 = (rep2["total_slides"] == 3 and rc3 == 0)
        results.append(("pass-3: edit 模式 replace+drop 正确", ok3))

        # det-1: 引用不存在的 Figure 99
        bad_plan = base_plan(img)
        bad_plan["slides"][2]["evidence"] = [
            {"type": "figure", "ref": "Figure 99", "page": 9}]
        bp = os.path.join(tmp, "bad_plan.json")
        write_json(bp, bad_plan)
        rc4, rep4 = deck_check.check(deck, bp, caps_path, fulltext, brief,
                                     None, None, None)
        ok4 = rc4 == 1 and any("Figure 99" in e for e in rep4["errors"])
        results.append(("det-1: 不存在的图表引用被检出", ok4))

        # det-2: 溢出正文
        ov_plan = {"case_id": "selfcheck-01", "mode": "new",
                   "slides": [{
                       "id": "OV1", "layout": "content", "title": "溢出测试",
                       "bullets": [{"text": "很长的要点" * 40, "level": 0}
                                   for _ in range(12)],
                       "notes": "备注说明这页正文严重超框，应拆分。",
                       "evidence": [{"type": "section", "ref": "S1",
                                     "page": 1}]}]}
        op = os.path.join(tmp, "ov_plan.json")
        write_json(op, ov_plan)
        ovdeck = os.path.join(tmp, "ov.pptx")
        pptx_build.build(ov_plan, tpl, None, ovdeck, None)
        rc5, rep5 = deck_check.check(ovdeck, op, caps_path, fulltext,
                                     brief, None, None, None)
        ok5 = rc5 == 1 and any("overflow" in e for e in rep5["errors"])
        results.append(("det-2: 文本溢出被检出", ok5))

        # det-3: 页数超限
        write_json(brief, {"case_id": "selfcheck-01", "slide_limit": 2})
        rc6, rep6 = deck_check.check(deck, plan_path, caps_path, fulltext,
                                     brief, None, None, None)
        ok6 = rc6 == 1 and any("slide_limit" in e for e in rep6["errors"])
        results.append(("det-3: 页数超限被检出", ok6))
        write_json(brief, {"case_id": "selfcheck-01", "slide_limit": 8})

        # det-4: 模板保真（篡改母版后比对）
        with zipfile.ZipFile(tpl, "r") as z:
            tampered = {n: z.read(n) for n in z.namelist()}
        tampered["ppt/slideMasters/slideMaster1.xml"] = b"<tampered/>"
        tpl2 = os.path.join(tmp, "template_tampered.pptx")
        pptx_build.write_parts(tpl2, tampered)
        rc7, rep7 = deck_check.check(deck, plan_path, caps_path, fulltext,
                                     brief, tpl2, None, None)
        ok7 = rc7 == 1 and any("template" in e for e in rep7["errors"])
        results.append(("det-4: 母版篡改被检出", ok7))

        # det-5: pdfimages -list 解析（page/num 列不得混淆，回归 12-02 缺陷）
        from pdf_extract import parse_pdfimages_list
        sample = ("page   num  type   width height color comp bpc  enc "
                  "interp  object ID x-ppi y-ppi size ratio\n"
                  "------------------------------------------\n"
                  "   2     0 image     496   331  rgb     3   8  image  no"
                  "        17  0   100   100  445K  93%\n"
                  "   5     1 smask     100   100  gray    1   8  image  no"
                  "        18  0   100   100   10K  90%\n")
        rows = parse_pdfimages_list(sample)
        ok8 = rows == [(2, "image"), (5, "smask")]
        results.append(("det-5: pdfimages -list 页码列解析正确", ok8))

        # pass-4: Fig./Figure 引用等价 + 跨行 quote 不误报
        caps2 = list(caps) + [{"kind": "figure", "label": "Fig. 7",
                               "page": 5, "caption": "Fig. 7: Ablation."}]
        write_json(caps_path, caps2)
        plan4 = base_plan(img)
        plan4["slides"][2]["evidence"] = [
            {"type": "figure", "ref": "Figure 7", "page": 5,
             "quote": "Figure 2: Overall\narchitecture."}]
        p4 = os.path.join(tmp, "plan4.json")
        write_json(p4, plan4)
        write_json(brief, {"case_id": "selfcheck-01", "slide_limit": "≤ 12"})
        rc9, rep9 = deck_check.check(deck, p4, caps_path, fulltext, brief,
                                     None, None, None)
        ok9 = (rc9 == 0
               and not any("quote" in w for w in rep9["warnings"])
               and not any("evidence" in e for e in rep9["errors"]))
        results.append(("pass-4: Fig./Figure 等价 + 跨行 quote + 字符串"
                        "页数上限不崩", ok9))
        write_json(caps_path, caps)
        write_json(brief, {"case_id": "selfcheck-01", "slide_limit": 8})

        # det-6: 备注复读页面文字必须被检出
        dup_text = "纯注意力架构取代循环结构实现完全并行训练效率显著提升"
        dup_plan = {"case_id": "selfcheck-01", "mode": "new",
                    "slides": [{
                        "id": "DUP1", "layout": "content",
                        "title": "复读测试",
                        "bullets": [{"text": dup_text, "level": 0},
                                    {"text": "位置编码提供序列顺序信息",
                                     "level": 0}],
                        "notes": dup_text + "位置编码提供序列顺序信息",
                        "evidence": [{"type": "section", "ref": "S1",
                                      "page": 1}]}]}
        dp = os.path.join(tmp, "dup_plan.json")
        write_json(dp, dup_plan)
        ddeck = os.path.join(tmp, "dup.pptx")
        pptx_build.build(dup_plan, tpl, None, ddeck, None)
        rc10, rep10 = deck_check.check(ddeck, dp, caps_path, fulltext,
                                       brief, None, None, None)
        ok10 = (rc10 == 0 and any("notes" in w and "重复" in w
                                  for w in rep10["warnings"]))
        results.append(("det-6: 备注复读页面文字被检出", ok10))

        # pass-5: 契约字段自动填充纯函数（含无渲染器时的诚实缺失）
        import build_result
        keys = ["presentation_file", "evidence_map", "render_pdf",
                "speaker_notes", "unknown_field"]
        f1, m1 = build_result.autofill_contract_fields(
            keys, deck_ok=True, render_pdf="deck.pdf")
        f2, m2 = build_result.autofill_contract_fields(
            keys, deck_ok=True, render_pdf=None)
        ok11 = (f1.get("presentation_file") == "deck.pptx"
                and "render" in f1.get("render_pdf", "")
                and "speaker_notes" in f1
                and m1 == ["unknown_field"]
                and "render_pdf" in m2 and "render_pdf" not in f2)
        results.append(("pass-5: 契约字段自动填充（含诚实缺失）", ok11))

        # pass-6: 重复提取幂等（images/pages 不因重跑翻倍错位）
        import pdf_extract
        if pdf_extract.which("pdftotext") and pdf_extract.which("pdfimages"):
            ipdf = os.path.join(tmp, "img.pdf")
            make_image_pdf(ipdf)
            counts = []
            for _round in range(2):
                w = []
                _m, _pt, imgs, _pv = pdf_extract.poppler_extract(
                    ipdf, tmp, 2, w)
                counts.append(len(imgs))
            ok12 = counts[0] >= 1 and counts[0] == counts[1]
        else:
            ok12 = True   # 无 poppler 环境时跳过
        results.append(("pass-6: 重复提取幂等（images 不翻倍）", ok12))

        # pass-7: 计划文本含 PDF 控制字符（\x0c/\x01）不产生非法 XML
        ctrl_plan = {"case_id": "selfcheck-01", "mode": "new",
                     "slides": [{
                         "id": "CTL1", "layout": "content",
                         "title": "控制字符测试\x0c",
                         "bullets": [{"text": "跨页引用\x0c含\x01控制符",
                                      "level": 0}],
                         "notes": "备注含\x0c分页符与\x07响铃，应被剔除后"
                                  "正常生成页面。",
                         "evidence": [{"type": "section", "ref": "S1",
                                       "page": 1}]}]}
        cp = os.path.join(tmp, "ctrl_plan.json")
        write_json(cp, ctrl_plan)
        cdeck = os.path.join(tmp, "ctrl.pptx")
        pptx_build.build(ctrl_plan, tpl, None, cdeck, None)
        rc13, rep13 = deck_check.check(cdeck, cp, caps_path, fulltext,
                                       brief, None, None, None)
        ok13 = (rc13 == 0
                and not any("XML" in e for e in rep13["errors"]))
        results.append(("pass-7: 控制字符被剔除，XML 合法", ok13))

        # pass-8: body2 在单正文版式并入正文末尾、bullets 为空时 body2
        # 单独成文——均不得丢内容
        m_plan = {"case_id": "selfcheck-01", "mode": "new",
                  "slides": [
                      {"id": "M1", "layout": "content", "title": "合并测试",
                       "bullets": [{"text": "第一栏要点甲", "level": 0}],
                       "body2": [{"text": "第二栏要点乙", "level": 0}],
                       "notes": "验证单正文版式下 body2 并入正文末尾的"
                                "回归用例说明。",
                       "evidence": [{"type": "section", "ref": "S1",
                                     "page": 1}]},
                      {"id": "M2", "layout": "content", "title": "仅body2",
                       "body2": [{"text": "只有第二栏内容丙", "level": 0}],
                       "notes": "验证 bullets 为空时 body2 单独成文的"
                                "回归用例说明。",
                       "evidence": [{"type": "section", "ref": "S1",
                                     "page": 1}]}]}
        mp = os.path.join(tmp, "m_plan.json")
        write_json(mp, m_plan)
        mdeck = os.path.join(tmp, "m.pptx")
        pptx_build.build(m_plan, tpl, None, mdeck, None)
        with zipfile.ZipFile(mdeck) as z:
            allxml = "".join(
                z.read(n).decode("utf-8", "replace")
                for n in z.namelist()
                if n.startswith("ppt/slides/slide"))
        ok14 = ("第二栏要点乙" in allxml and "只有第二栏内容丙" in allxml)
        results.append(("pass-8: body2 并入/独立均不丢内容", ok14))

        # det-7: 证据页码超出 PDF 总页数必须被检出
        meta_p = os.path.join(tmp, "meta.json")
        write_json(meta_p, {"pages": 15})
        pg_plan = base_plan(img)
        pg_plan["slides"][1]["evidence"] = [
            {"type": "section", "ref": "Section 9", "page": 99}]
        pgp = os.path.join(tmp, "pg_plan.json")
        write_json(pgp, pg_plan)
        rc15, rep15 = deck_check.check(deck, pgp, caps_path, fulltext,
                                       brief, None, None, None,
                                       meta_path=meta_p)
        ok15 = (rc15 == 0 and any("超出 PDF" in w
                                  for w in rep15["warnings"]))
        results.append(("det-7: 证据页码越界被检出", ok15))

        # 数值保真用例的全文：含真实数值 92.3 / 1,234,567，不含 97.8；
        # 数值集刻意 ≥20 个，走"严格 error"路径（小集合会降级警告）
        ft2 = os.path.join(tmp, "fulltext2.md")
        with open(ft2, "w", encoding="utf-8") as f:
            f.write("<!-- p3 -->\nFigure 2: Overall architecture.\n"
                    "<!-- p4 -->\nTable 1: Main results. accuracy 92.3 "
                    "on 1,234,567 pairs, 2014 edition. "
                    "Baselines score 88.1, 89.4, 90.2, 91.5, 85.7, 79.3, "
                    "81.6, 82.9, 84.0, 86.2, 87.5, 90.8, 91.1, 92.0, "
                    "93.4, 94.6, 95.2, 88.9, 89.1, 90.0 respectively "
                    "across 12 settings with 3 seeds each.\n")
        caps2 = os.path.join(tmp, "caps2.json")
        write_json(caps2, caps)

        # det-8: 页面数值 97.8 不在论文中 → error
        n_plan = base_plan(img)
        n_plan["slides"][2]["bullets"] = [
            {"text": "准确率 97.8%（Table 1）", "level": 0}]
        np_ = os.path.join(tmp, "num_plan.json")
        write_json(np_, n_plan)
        ndeck = os.path.join(tmp, "num.pptx")
        pptx_build.build(n_plan, tpl, None, ndeck, None)
        rc16, rep16 = deck_check.check(ndeck, np_, caps2, ft2, brief,
                                       None, None, None)
        ok16 = (rc16 == 1 and any("numbers" in e and "97.8" in e
                                  for e in rep16["errors"]))
        results.append(("det-8: 杜撰数值 97.8 被检出", ok16))

        # pass-9: 真实数值（含千分位/尾随.0 等价）+ 页码定位不误报
        g_plan = base_plan(img)
        g_plan["slides"][2]["bullets"] = [
            {"text": "准确率 92.3%，语料对 1234567 条", "level": 0},
            {"text": "详见第 4 页 Table 1", "level": 1}]
        gp = os.path.join(tmp, "good_num_plan.json")
        write_json(gp, g_plan)
        gdeck = os.path.join(tmp, "goodnum.pptx")
        pptx_build.build(g_plan, tpl, None, gdeck, None)
        rc17, rep17 = deck_check.check(gdeck, gp, caps2, ft2, brief,
                                       None, None, None)
        ok17 = (rc17 == 0 and not any("numbers" in e
                                      for e in rep17["errors"]))
        results.append(("pass-9: 真实数值与定位数字不误报", ok17))

        # pass-10: number_exemptions 豁免有理由的换算值（可审计）
        x_plan = base_plan(img)
        x_plan["slides"][2]["bullets"] = [
            {"text": "准确率 97.8%（换算自 Table 1）", "level": 0}]
        x_plan["number_exemptions"] = [
            {"value": "97.8", "reason": "由 92.3/0.944 换算"}]
        xp = os.path.join(tmp, "xnum_plan.json")
        write_json(xp, x_plan)
        xdeck = os.path.join(tmp, "xnum.pptx")
        pptx_build.build(x_plan, tpl, None, xdeck, None)
        rc18, rep18 = deck_check.check(xdeck, xp, caps2, ft2, brief,
                                       None, None, None)
        ok18 = (rc18 == 0 and not any("numbers" in e
                                      for e in rep18["errors"]))
        results.append(("pass-10: 有理由的数值豁免生效", ok18))

        # det-9: 全文数值集过小时降级为警告（不误伤正确内容）
        ft3 = os.path.join(tmp, "fulltext3.md")
        with open(ft3, "w", encoding="utf-8") as f:
            f.write("<!-- p4 -->\nTable 1: Main results, accuracy 92.3.\n")
        rc19, rep19 = deck_check.check(ndeck, np_, caps2, ft3, brief,
                                       None, None, None)
        ok19 = (rc19 == 0 and any("numbers" in w and "降级为警告" in w
                                  for w in rep19["warnings"])
                and not any("numbers" in e for e in rep19["errors"]))
        results.append(("det-9: 数值集过小降级警告不误伤", ok19))

        # pass-11: 本 Skill 自带的 JSON 资源必须可解析
        #（此前 page_plan.schema.json 曾因隐式字符串拼接写法语义出错）
        skill_dir = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
        bad_json = []
        for root_dir in (os.path.join(skill_dir, "assets"),
                         os.path.join(skill_dir, "examples")):
            if not os.path.isdir(root_dir):
                continue
            for fn in os.listdir(root_dir):
                if not fn.endswith(".json"):
                    continue
                fp = os.path.join(root_dir, fn)
                try:
                    with open(fp, encoding="utf-8") as f:
                        json.load(f)
                except Exception as exc:
                    bad_json.append("%s: %s" % (fn, str(exc)[:60]))
        ok20 = not bad_json
        results.append(("pass-11: 自带 JSON 资源可解析", ok20))
    finally:
        shutil.rmtree(tmp, ignore_errors=True)

    print("=" * 60)
    failed = 0
    for name, ok in results:
        print("%s %s" % ("PASS" if ok else "FAIL", name))
        if not ok:
            failed += 1
    print("selfcheck: %d/%d expectations met"
          % (len(results) - failed, len(results)))
    return 1 if failed else 0


if __name__ == "__main__":
    sys.exit(main())
