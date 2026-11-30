#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
合同法审助手 - 法审意见 Word 文档生成脚本

工作原理：以随 skill 分发的《法审意见模板.docx》为基础，用 python-docx 打开后，
按文本锚点定位并替换占位段落，从而 100% 保留模板的字体（仿宋_GB2312/楷体）、
字号（正文五号、脚注小五）、固定行距（570 twips = 28.5 磅）、一级标题自动编号
（一、二、三）、以及五类意见标题后的圈码脚注 ①②③④⑤ 和页眉页脚。

关键约束：绝不可触碰五个意见标题段落（"（一）否定型意见"等），因为它们携带
footnoteReference 脚注引用；本脚本只替换标题下面的正文占位段落。

用法：
    python generate_opinion.py --data data.json --output "关于《A公司与B公司XX合同》的法审意见.docx"

可选参数：
    --template  指定模板路径（默认使用 skill 自带的 assets/法审意见模板.docx）
    --company   落款单位名称（默认"南方新材料科技有限公司"）

数据文件 data.json 结构见 SKILL.md 与 references/workflow.md。
"""
import argparse
import json
import os
import re
import sys
import zipfile
from copy import deepcopy

from docx import Document
from docx.oxml.ns import qn

XML_SPACE = "{http://www.w3.org/XML/1998/namespace}space"

DEFAULT_TEMPLATE = os.path.join(
    os.path.dirname(os.path.dirname(os.path.abspath(__file__))),
    "assets", "法审意见模板.docx",
)


# ---------- 中文数字转换（法审依据条文号须用中文大写） ----------
_CN_DIGITS = "零一二三四五六七八九"


def int_to_cn(n):
    """把 0-9999 的整数转为中文小写数字（用于'第二十三条'这类条文序号）。"""
    n = int(n)
    if n == 0:
        return "零"
    if n < 10:
        return _CN_DIGITS[n]
    if n < 20:
        return "十" + ("" if n == 10 else _CN_DIGITS[n % 10])
    if n < 100:
        return _CN_DIGITS[n // 10] + "十" + ("" if n % 10 == 0 else _CN_DIGITS[n % 10])
    if n < 1000:
        s = _CN_DIGITS[n // 100] + "百"
        rem = n % 100
        if rem == 0:
            return s
        if rem < 10:
            return s + "零" + _CN_DIGITS[rem]
        return s + int_to_cn(rem)
    s = _CN_DIGITS[n // 1000] + "千"
    rem = n % 1000
    if rem == 0:
        return s
    if rem < 100:
        return s + "零" + int_to_cn(rem)
    return s + int_to_cn(rem)


def cn_article_numbers(text):
    """把'第143条'中的阿拉伯数字条文号统一替换为中文大写'第一百四十三条'。"""
    if text is None:
        return text
    text = str(text)
    # 匹配 第<数字>条 / 第<数字>款 / 第<数字>项 —— 法审依据主要是"条"
    text = re.sub(r"第\s*(\d+)\s*条", lambda m: "第" + int_to_cn(m.group(1)) + "条", text)
    return text


# 意见正文不应带的类型前缀（标题已标明意见类型），支持中英文冒号
_OPINION_PREFIX = re.compile(
    r"^\s*(提示|建议|说明|风险提示| legal|意见|审查意见|法律意见)\s*[：:]\s*"
)


def strip_opinion_prefix(text):
    """去除意见正文开头的类型前缀，如'提示：''建议：'，直接表述意见内容。"""
    if text is None:
        return text
    return _OPINION_PREFIX.sub("", str(text))


# ---------- 底层 XML 工具 ----------
def para_text(p):
    """返回段落的纯文本（拼接所有 w:t）。"""
    return "".join(t.text or "" for t in p._p.iter(qn("w:t")))


def set_para_text_xml(pel, text, normalize_articles=True):
    """替换段落文本，保留第一个 run 的字体/字号(rPr)与段落属性(pPr)。

    normalize_articles=True 时自动把"第143条"规范为"第一百四十三条"。
    """
    runs = pel.findall(qn("w:r"))
    target = None
    for r in runs:
        if r.find(qn("w:t")) is not None:
            target = r
            break
    if target is None and runs:
        target = runs[0]
    if target is None:
        target = pel.makeelement(qn("w:r"), {})
        pel.append(target)
    for child in list(target):
        if child.tag != qn("w:rPr"):
            target.remove(child)
    t = target.makeelement(qn("w:t"), {})
    val = "" if text is None else str(text)
    if normalize_articles:
        val = cn_article_numbers(val)
    t.text = val
    t.set(XML_SPACE, "preserve")
    target.append(t)
    for r in runs:
        if r is not target:
            pel.remove(r)


def find_para(doc, needle):
    """返回第一个文本包含 needle 的段落。"""
    for p in doc.paragraphs:
        if needle in para_text(p):
            return p
    return None


def fill_body(doc, anchor_text, lines, fallback=None):
    """
    找到标题锚点段落后，把其紧随的占位段落替换为 lines 中的多个段落。
    每段都复制占位段落的 XML，因此字体/字号/行距/缩进完全继承模板。
    """
    paras = doc.paragraphs
    ai = None
    for i, p in enumerate(paras):
        if anchor_text in para_text(p):
            ai = i
            break
    if ai is None:
        raise ValueError("未找到锚点标题：" + anchor_text)
    if ai + 1 >= len(paras):
        raise ValueError("锚点后无占位段落：" + anchor_text)
    ph = paras[ai + 1]
    pel = ph._p
    tmpl = deepcopy(pel)
    if not lines:
        lines = fallback if fallback is not None else [""]
    if isinstance(lines, str):
        lines = [lines]
    for line in lines:
        newp = deepcopy(tmpl)
        set_para_text_xml(newp, line)
        pel.addprevious(newp)
    parent = pel.getparent()
    if parent is not None:
        parent.remove(pel)


def replace_contains(doc, needle, text):
    """替换第一个文本包含 needle 的段落文本。"""
    p = find_para(doc, needle)
    if p is None:
        raise ValueError("未找到待替换段落：" + needle)
    set_para_text_xml(p._p, text)
    return p


# ---------- 各部分填充 ----------
SEC1 = [
    ("（一）主体身份调查", "sub1"),
    ("（二）经营资质调查", "sub2"),
    ("（三）履约能力调查", "sub3"),
    ("（四）关联交易调查", "sub4"),
]
SEC2 = [
    ("（一）合同名称审查", "sub1"),
    ("（二）合同条款审查", "sub2"),
    ("（三）签约要素审查", "sub3"),
    ("（四）合同附件审查", "sub4"),
    ("（五）补充协议审查", "sub5"),
]
SEC3 = [
    ("（一）否定型意见", "sub1"),
    ("（二）强制规范型意见", "sub2"),
    ("（三）建议型意见", "sub3"),
    ("（四）提示型意见", "sub4"),
    ("（五）无异议意见", "sub5"),
]


def fill_sections(doc, data):
    s1 = data.get("section1", {}) or {}
    s2 = data.get("section2", {}) or {}
    s3 = data.get("section3", {}) or {}
    for anchor, key in SEC1:
        fill_body(doc, anchor, s1.get(key, []), fallback=["（此项待补充审查情况）"])
    for anchor, key in SEC2:
        fill_body(doc, anchor, s2.get(key, []), fallback=["（此项待补充审查情况）"])
    for anchor, key in SEC3:
        # 未涉及的意见类型，按规范写明"本次法律合规审核不涉及此类意见"
        # 意见正文直接表述，自动去除"提示：""建议："等类型前缀
        lines = s3.get(key, [])
        lines = [strip_opinion_prefix(x) for x in lines] if lines else []
        fill_body(doc, anchor, lines,
                  fallback=["本次法律合规审核不涉及此类意见。"])


def fill_fixed(doc, data, company):
    if data.get("intro"):
        replace_contains(doc, "根据《", data["intro"])
    if data.get("conclusion"):
        replace_contains(doc, "综上，", data["conclusion"])
    # 落款单位：模板为南方新材料科技有限公司 / 法律合规部
    if company and company != "南方新材料科技有限公司":
        replace_contains(doc, "南方新材料科技有限公司", company)
    if data.get("date"):
        replace_contains(doc, "2026年XX月XX日", "                            " + data["date"].strip())
    if data.get("contact"):
        replace_contains(doc, "（联系人及方式：", "（联系人及方式：" + data["contact"] + "）")


def fill_legal_basis(doc, items):
    """替换'附相关法审依据：'之后的占位内容为实际依据；每个法规名只写一次，条文另起一行。"""
    anchor = find_para(doc, "附相关法审依据")
    if anchor is None:
        return
    # 依赖要求：另起一页列明依据
    anchor.paragraph_format.page_break_before = True

    paras = doc.paragraphs
    ai = None
    for i, p in enumerate(paras):
        if "附相关法审依据" in para_text(p):
            ai = i
            break
    tail = paras[ai + 1:]
    if not tail:
        return
    tmpl = deepcopy(tail[0]._p)

    # 生成依据行：法规名一行，条文逐行
    lines = []
    for item in items or []:
        if isinstance(item, str):
            lines.append(item)
            continue
        law = (item.get("law") or "").strip()
        if law:
            lines.append(law)
        for art in item.get("articles", []) or []:
            lines.append(str(art).strip())

    # 删除原占位段落
    for p in tail:
        parent = p._p.getparent()
        if parent is not None:
            parent.remove(p._p)

    body = doc.element.body
    sectPr = body.find(qn("w:sectPr"))
    for line in lines:
        newp = deepcopy(tmpl)
        set_para_text_xml(newp, line)
        if sectPr is not None:
            sectPr.addprevious(newp)
        else:
            body.append(newp)


def fix_footnote_numbering(path):
    """
    修正脚注编号样式与跨页连续性（在生成 docx 后原地处理 zip 内的 XML）：

    1) 模板 settings.xml 与 document.xml 的 sectPr 中 numFmt 原为
       decimalEnclosedCircleChinese（带圈中文数字 ㊀㊁㊂），改为
       decimalEnclosedCircle（①②③④⑤），符合公司要求。
    2) 显式写入 numStart=1、numRestart=continuous，保证跨页序号连续，
       脚注栏序号与正文标题右上角上标序号一致。
    3) 正文中脚注引用标记（footnoteReference）保持上标；脚注栏内引用标记
       在模板中已设 vertAlign=baseline（取消上标），此处不动，保持平行。
    """
    replacements = []

    # settings.xml: 在文档级 footnotePr 中修正 numFmt 并补充 numStart/numRestart
    def fix_settings(xml):
        # 修正编号样式
        xml = xml.replace('w:val="decimalEnclosedCircleChinese"',
                          'w:val="decimalEnclosedCircle"')
        # 在 footnotePr 块内注入连续编号设置（若尚无）
        def inject(m):
            block = m.group(0)
            if "numStart" not in block:
                block = block.replace("<w:numFmt w:val=\"decimalEnclosedCircle\"/>",
                                      "<w:numFmt w:val=\"decimalEnclosedCircle\"/>"
                                      "<w:numStart w:val=\"1\"/>")
            if "numRestart" not in block:
                block = block.replace("<w:numFmt w:val=\"decimalEnclosedCircle\"/>",
                                      "<w:numFmt w:val=\"decimalEnclosedCircle\"/>"
                                      "<w:numRestart w:val=\"continuous\"/>")
            return block
        xml = re.sub(r"<w:footnotePr>.*?</w:footnotePr>", inject, xml, flags=re.S)
        return xml

    # document.xml: 节级 sectPr 中的 footnotePr 同样修正
    def fix_document(xml):
        def block_fix(m):
            block = m.group(0)
            block = block.replace('w:val="decimalEnclosedCircleChinese"',
                                  'w:val="decimalEnclosedCircle"')
            if "numStart" not in block:
                block = block.replace("<w:numFmt w:val=\"decimalEnclosedCircle\"/>",
                                      "<w:numFmt w:val=\"decimalEnclosedCircle\"/>"
                                      "<w:numStart w:val=\"1\"/>")
            if "numRestart" not in block:
                if "<w:numFmt w:val=\"decimalEnclosedCircle\"/>" in block:
                    block = block.replace("<w:numFmt w:val=\"decimalEnclosedCircle\"/>",
                                          "<w:numFmt w:val=\"decimalEnclosedCircle\"/>"
                                          "<w:numRestart w:val=\"continuous\"/>")
                else:
                    block = block.replace("<w:footnotePr>",
                                          "<w:footnotePr><w:numStart w:val=\"1\"/>"
                                          "<w:numRestart w:val=\"continuous\"/>")
            return block
        return re.sub(r"<w:footnotePr>.*?</w:footnotePr>", block_fix, xml, flags=re.S)

    replacements.append(("word/settings.xml", fix_settings))
    replacements.append(("word/document.xml", fix_document))

    # 逐条重写 zip 内目标 part，其余原样复制
    tmp = path + ".tmp"
    with zipfile.ZipFile(path, "r") as zin, zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            for name, handler in replacements:
                if item.filename == name:
                    data = handler(data.decode("utf-8")).encode("utf-8")
                    break
            zout.writestr(item, data)
    os.replace(tmp, path)


def verify_footnotes(path):
    """保存后校验脚注是否完整保留（应有 5 条实质脚注）。"""
    with zipfile.ZipFile(path) as z:
        if "word/footnotes.xml" not in z.namelist():
            return False, 0
        xml = z.read("word/footnotes.xml").decode("utf-8", "ignore")
        cnt = xml.count("<w:footnote ")
        return True, cnt


def main():
    ap = argparse.ArgumentParser(description="合同法审助手 - 生成法审意见 Word 文档")
    ap.add_argument("--data", required=True, help="数据 JSON 文件路径")
    ap.add_argument("--output", required=True, help="输出 docx 路径")
    ap.add_argument("--template", default=DEFAULT_TEMPLATE, help="模板 docx 路径")
    ap.add_argument("--company", default="南方新材料科技有限公司", help="落款单位名称")
    args = ap.parse_args()

    with open(args.data, "r", encoding="utf-8") as f:
        data = json.load(f)

    if not os.path.exists(args.template):
        print("模板不存在：" + args.template, file=sys.stderr)
        sys.exit(2)

    doc = Document(args.template)
    fill_sections(doc, data)
    fill_fixed(doc, data, args.company)
    fill_legal_basis(doc, data.get("legal_basis", []))
    doc.save(args.output)

    # 修正脚注编号样式（①-⑤）与跨页连续编号
    fix_footnote_numbering(args.output)

    ok, cnt = verify_footnotes(args.output)
    print("已生成：" + args.output)
    print("脚注校验：" + ("保留" if ok else "缺失") + "，footnotes.xml 条目数=" + str(cnt))
    print("脚注编号样式已设为 decimalEnclosedCircle(①-⑤)，编号从1起且跨页连续(continuous)")


if __name__ == "__main__":
    main()
