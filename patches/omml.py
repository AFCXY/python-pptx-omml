"""OMML 公式支持模块（python-pptx 本地补丁）。

为 python-pptx 提供 Office 原生公式（OMML）的 识别 + 绘制 能力：

识别（读取）:
    omml_to_latex(el)     OMML 元素(lxml) -> LaTeX 文本
    omml_to_unicode(el)   OMML 元素(lxml) -> Unicode 友好文本
    配合 text.py 补丁：shape.text_frame.text 自动包含段落中 a14:m 公式(LaTeX)

绘制（生成）:
    mr / mr_auto          数学 run（按字符语义自动分类字体/斜体）
    ssub / ssup / frac / nary   下标/上标/分数/∑∫∏ 结构
    set_omath(shape, inner)     把形状文本框内容替换为公式
    om_math_tb(slide, ...)      新建整段公式文本框
    txt_omath_inline(slide, ...) 新建"文本+公式"混排文本框

用法示例:
    from pptx import Presentation
    from pptx.omml import ssub, frac, set_omath
    prs = Presentation(...)
    set_omath(shape, ssub('a','n') + ' = ' + frac('1','n'))
"""
from __future__ import annotations

import re
from lxml import etree
from pptx.oxml import parse_xml
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR

A_NS = 'http://schemas.openxmlformats.org/drawingml/2006/main'
A14_NS = 'http://schemas.microsoft.com/office/drawing/2010/main'
M_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/math'
A14_M_TAG = '{%s}m' % A14_NS
DARK = '1F3B73'  # 公式文字颜色（深蓝）——必须显式设置，否则渲染白色

# ═══════════════════════ 识别 ═══════════════════════

_CONTAINERS = {'oMath', 'oMathPara', 'e', 'num', 'den', 'sub', 'sup', 'deg',
               'fName', 'limLow', 'limUpp', 'sPre', 'func', 'm', 'mr', 'mt'}
_SKIP = {'naryPr', 'dPr', 'radPr', 'rPr', 'ctrlPr', 'argPr', 'oMathParaPr',
         'mPr', 'funcPr', 'accPr', 'barPr', 'groupChrPr', 'limLowPr',
         'limUppPr', 'sSubPr', 'sSupPr', 'sSubSupPr', 'sPrePr', 'matrixPr',
         'eqArrPr', 'style', 'naryPr2'}
_OP_MAP = {'∑': 'sum', '∫': 'int', '∏': 'prod'}
_SUB_UNI = str.maketrans('0123456789aeiounx', '₀₁₂₃₄₅₆₇₈₉ₐₑᵢₒᵤₙₓ')
_SUP_UNI = str.maketrans('0123456789+-=()in', '⁰¹²³⁴⁵⁶⁷⁸⁹⁺⁻⁼⁽⁾ⁱⁿ')


def _ln(e):
    return etree.QName(e).localname


def _child(e, tag):
    return e.find('{%s}%s' % (M_NS, tag))


def omml_to_latex(e) -> str:
    """递归解析 OMML 元素 -> LaTeX 文本。"""
    tag = _ln(e)
    if tag == 't':
        return e.text or ''
    if tag == 'r':
        t = _child(e, 't')
        return t.text or '' if t is not None else ''
    if tag == 'sSub':
        return '%s_{%s}' % (omml_to_latex(_child(e, 'e')),
                            omml_to_latex(_child(e, 'sub')))
    if tag == 'sSup':
        return '%s^{%s}' % (omml_to_latex(_child(e, 'e')),
                            omml_to_latex(_child(e, 'sup')))
    if tag == 'sSubSup':
        return '%s_{%s}^{%s}' % (omml_to_latex(_child(e, 'e')),
                                 omml_to_latex(_child(e, 'sub')),
                                 omml_to_latex(_child(e, 'sup')))
    if tag == 'f':
        return '\\frac{%s}{%s}' % (omml_to_latex(_child(e, 'num')),
                                   omml_to_latex(_child(e, 'den')))
    if tag == 'nary':
        ch = '∑'
        pr = _child(e, 'naryPr')
        if pr is not None:
            c = _child(pr, 'chr')
            if c is not None and c.get('{%s}val' % M_NS):
                ch = c.get('{%s}val' % M_NS)
        sb = omml_to_latex(_child(e, 'sub')) if _child(e, 'sub') is not None else ''
        sp = omml_to_latex(_child(e, 'sup')) if _child(e, 'sup') is not None else ''
        body = omml_to_latex(_child(e, 'e')) if _child(e, 'e') is not None else ''
        if ch in '∑∫∏':
            return '\\%s_{%s}^{%s} %s' % (_OP_MAP[ch], sb, sp, body)
        return '(%s)_{%s}^{%s}' % (body, sb, sp) if body else ''
    if tag == 'rad':
        d = _child(e, 'deg')
        deg = omml_to_latex(d) if d is not None and len(d) else ''
        body = omml_to_latex(_child(e, 'e'))
        return '\\sqrt[%s]{%s}' % (deg, body) if deg else '\\sqrt{%s}' % body
    if tag == 'd':
        return '(%s)' % omml_to_latex(_child(e, 'e'))
    if tag == 'func':
        return '%s(%s)' % (omml_to_latex(_child(e, 'fName')),
                           omml_to_latex(_child(e, 'e')))
    if tag == 'bar':
        return '\\overline{%s}' % omml_to_latex(_child(e, 'e'))
    if tag == 'acc':
        return '\\hat{%s}' % omml_to_latex(_child(e, 'e'))
    if tag == 'groupChr':
        return '{%s}' % omml_to_latex(_child(e, 'e'))
    if tag in ('matrix', 'eqArr'):
        return '[%s]' % ''.join(omml_to_latex(c) for c in e)
    if tag in _CONTAINERS:
        return ''.join(omml_to_latex(c) for c in e)
    if tag in _SKIP:
        return ''
    return ''.join(omml_to_latex(c) for c in e)


def omml_to_unicode(e) -> str:
    """递归解析 OMML 元素 -> Unicode 友好文本（人类可读）。"""
    tag = _ln(e)
    if tag == 't':
        return e.text or ''
    if tag == 'r':
        t = _child(e, 't')
        return t.text or '' if t is not None else ''
    if tag == 'sSub':
        sub = omml_to_unicode(_child(e, 'sub'))
        if all(ch in _SUB_UNI for ch in sub):
            return omml_to_unicode(_child(e, 'e')) + sub.translate(_SUB_UNI)
        return '%s[%s]' % (omml_to_unicode(_child(e, 'e')), sub)
    if tag == 'sSup':
        sup = omml_to_unicode(_child(e, 'sup'))
        if all(ch in _SUP_UNI for ch in sup):
            return omml_to_unicode(_child(e, 'e')) + sup.translate(_SUP_UNI)
        return '%s^(%s)' % (omml_to_unicode(_child(e, 'e')), sup)
    if tag == 'sSubSup':
        return omml_to_unicode(_child(e, 'e')) + '[%s|%s]' % (
            omml_to_unicode(_child(e, 'sub')), omml_to_unicode(_child(e, 'sup')))
    if tag == 'f':
        return '%s/%s' % (omml_to_unicode(_child(e, 'num')),
                          omml_to_unicode(_child(e, 'den')))
    if tag == 'nary':
        ch = '∑'
        pr = _child(e, 'naryPr')
        if pr is not None:
            c = _child(pr, 'chr')
            if c is not None and c.get('{%s}val' % M_NS):
                ch = c.get('{%s}val' % M_NS)
        sb = omml_to_unicode(_child(e, 'sub')) if _child(e, 'sub') is not None else ''
        sp = omml_to_unicode(_child(e, 'sup')) if _child(e, 'sup') is not None else ''
        body = omml_to_unicode(_child(e, 'e')) if _child(e, 'e') is not None else ''
        return '%s(%s..%s) %s' % (ch, sb, sp, body)
    if tag == 'rad':
        d = _child(e, 'deg')
        deg = omml_to_unicode(d) if d is not None and len(d) else ''
        body = omml_to_unicode(_child(e, 'e'))
        return '√%s' % body if not deg else '√[%s]%s' % (deg, body)
    if tag == 'd':
        return '(%s)' % omml_to_unicode(_child(e, 'e'))
    if tag in _CONTAINERS:
        return ''.join(omml_to_unicode(c) for c in e)
    if tag in _SKIP:
        return ''
    return ''.join(omml_to_unicode(c) for c in e)


def extract_omml(shape) -> list[str]:
    """返回形状内所有 a14:m 公式的 LaTeX 列表（不含位置）。"""
    out = []
    for m in shape._element.iter(A14_M_TAG):
        om = m.find('.//{%s}oMath' % M_NS)
        if om is not None:
            out.append(omml_to_latex(om))
    return out


# ═══════════════════════ 绘制 ═══════════════════════

def _mr_auto(text: str, sz: int = 1800, force_no_italic: bool = False) -> str:
    """数学 run：按字符语义自动分类字体/斜体（用户排版规范）。

    英文字母 -> Times New Roman 斜体；数字/汉字/标点 -> 正体；
    运算符(+-=∈∑×÷()等) -> Cambria Math 正体；上标内容 force_no_italic。
    """
    out = []
    for tok in re.findall(r'[A-Za-z]+|\d+|[+\-=×÷±∑∫∏∈*()（）]|[\u4e00-\u9fff]|.', text):
        if not tok:
            continue
        if re.fullmatch(r'[A-Za-z]+', tok):
            font, ital = 'Times New Roman', True
        elif re.fullmatch(r'\d+', tok):
            font, ital = 'Times New Roman', False
        elif tok in '+-=×÷±∑∫∏∈*()（）':
            font, ital = 'Cambria Math', False
        elif re.fullmatch(r'[\u4e00-\u9fff]', tok):
            font, ital = 'Times New Roman', False
        else:
            font, ital = 'Times New Roman', False
        if force_no_italic:
            ital = False
        out.append(_mr(tok, sz=sz, italic=ital, font=font))
    return ''.join(out)


def om(text: str, sz: int = 1800) -> str:
    """文本 -> 数学 run（OMML 中文本必须用 m:r 包裹，禁止裸文本拼接）。"""
    return _mr_auto(text, sz)


def _mr(text: str, sz: int = 1800, italic: bool = False, font: str = 'Times New Roman',
        color: str = DARK) -> str:
    """单个数学 run（带完整 a:rPr，防白色渲染）。"""
    fill = ('<a:solidFill><a:srgbClr val="%s"/></a:solidFill>' % color) if color else ''
    ital = ' i="1"' if italic else ''
    return (
        '<m:r><a:rPr lang="zh-CN" altLang="en-US" sz="%d"%s>%s<a:effectLst/>'
        '<a:latin typeface="%s"/><a:ea typeface="宋体"/><a:cs typeface="Times New Roman"/>'
        '</a:rPr><m:t xml:space="preserve">%s</m:t></m:r>'
        % (sz, ital, fill, font, text)
    )


def ssub(base: str, sub: str, sz: int = 1800) -> str:
    return '<m:sSub><m:e>%s</m:e><m:sub>%s</m:sub></m:sSub>' % (
        _mr_auto(base, sz), _mr_auto(sub, sz, force_no_italic=bool(re.fullmatch(r'\d+', sub))))


def ssup(base: str, sup: str, sz: int = 1800) -> str:
    return '<m:sSup><m:e>%s</m:e><m:sup>%s</m:sup></m:sSup>' % (
        _mr_auto(base, sz), _mr_auto(sup, sz, force_no_italic=True))


def frac(num: str, den: str, sz: int = 1800) -> str:
    return '<m:f><m:num>%s</m:num><m:den>%s</m:den></m:f>' % (
        _mr_auto(num, sz), _mr_auto(den, sz))


def nary(ch: str, sub: str, sup: str, e_xml: str, sz: int = 1800) -> str:
    return ('<m:nary><m:naryPr><m:chr m:val="%s"/><m:limLoc m:val="undOvr"/></m:naryPr>'
            '<m:sub>%s</m:sub><m:sup>%s</m:sup><m:e>%s</m:e></m:nary>'
            % (ch, _mr_auto(sub, sz, force_no_italic=True),
               _mr_auto(sup, sz, force_no_italic=True), e_xml))


def omml_inner_to_xml(xml_inner: str, align=None) -> str:
    """把公式内容包装为 a14:m 块（可 append 到 a:p）。"""
    al = ('<a:pPr algn="%s"/>' % align) if align else ''
    return (
        '<a14:m xmlns:a14="%s" xmlns:m="%s" xmlns:a="%s">'
        '<m:oMathPara><m:oMath>%s</m:oMath></m:oMathPara></a14:m>'
        % (A14_NS, M_NS, A_NS, xml_inner)
    )


def set_omath(shape, xml_inner: str, align=None):
    """把形状文本框内容整体替换为 OMML 公式（删除段落内所有旧内容，含旧公式）。"""
    tf = shape.text_frame
    for p in list(tf.paragraphs):
        for child in list(p._p):
            p._p.remove(child)
    para = tf.paragraphs[0]
    if align is not None:
        para.alignment = align
    para._p.append(parse_xml(omml_inner_to_xml(xml_inner, align)))


def om_math_tb(slide, x, y, w, h, xml_inner: str, align=PP_ALIGN.CENTER, size: int = 18):
    """新建"整段公式"文本框（纯公式内容）。"""
    from pptx.util import Inches
    tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = tb.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    para = tf.paragraphs[0]
    para.alignment = align
    para._p.append(parse_xml(omml_inner_to_xml(xml_inner)))
    return tb


def txt_omath_inline(slide, x, y, w, h, segments, size: int = 15, color: str = DARK,
                     align=PP_ALIGN.LEFT):
    """新建"文本+公式"混排文本框。

    segments: [('t', 文本) | ('m', omml_inner_xml), ...]
    文本段按 [A-Za-z]+|[^A-Za-z]+ 拆分 run（拉丁字母斜体），公式段内联 a14:m。
    """
    from pptx.util import Inches
    tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = tb.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    para = tf.paragraphs[0]
    para.alignment = align
    for kind, val in segments:
        if kind == 't':
            for tok in re.findall(r'[A-Za-z]+|[^A-Za-z]+', val):
                if not tok:
                    continue
                r = para.add_run()
                r.text = tok
                r.font.name = 'Times New Roman'
                r.font.size = __import__('pptx.util', fromlist=['Pt']).Pt(size)
                r.font.bold = True
                r.font.color.rgb = __import__('pptx.dml.color', fromlist=['RGBColor']).RGBColor.from_string(color)
                if tok[0].isalpha() and tok.isascii():
                    r.font.italic = True
                from pptx.oxml.ns import qn
                rPr = r._r.get_or_add_rPr()
                ea = rPr.find(qn('a:ea'))
                if ea is None:
                    ea = rPr.makeelement(qn('a:ea'), {})
                    rPr.append(ea)
                ea.set('typeface', '宋体')
        else:
            para._p.append(parse_xml(omml_inner_to_xml(val)))
    return tb
