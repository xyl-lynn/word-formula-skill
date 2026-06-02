"""
Word 原生公式插入工具

在 Word (.docx) 中插入可编辑的 OMML 数学公式，支持上下标。
公式在 Word 中可点击编辑，支持公式编辑器。

用法:
    from word_formula import new_doc, add_heading, add_para, add_formula

    doc = new_doc()
    add_heading(doc, "示例", level=1)
    add_para(doc, "正文内容")
    add_formula(doc, "h_{0}^{(9)} \u2208 R^{3072}")
    doc.save("output.docx")

公式语法:
    x_{n}       -> 下标 xₙ
    x^{n}       -> 上标 xⁿ
    x_{a}^{b}   -> 上下标 xₐᵇ
"""

from docx import Document
from docx.shared import Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from lxml import etree


def new_doc(font_name='宋体', font_size=Pt(12)):
    """创建新文档，设置默认字体"""
    doc = Document()
    style = doc.styles['Normal']
    style.font.name = font_name
    style.font.size = font_size
    style._element.rPr.rFonts.set(qn('w:eastAsia'), font_name)
    style.paragraph_format.line_spacing = 1.5
    return doc


def add_heading(doc, text, level=1):
    """添加标题（黑体）"""
    h = doc.add_heading(text, level=level)
    for run in h.runs:
        run.font.name = "黑体"
        run._element.rPr.rFonts.set(qn('w:eastAsia'), "黑体")
        run.font.color.rgb = RGBColor(0, 0, 0)
    return h


def add_para(doc, text, bold=False, font_size=Pt(12), first_line_indent=Cm(0.74)):
    """添加正文段落（宋体，小四，1.5倍行距，首行缩进）"""
    p = doc.add_paragraph()
    p.paragraph_format.line_spacing = 1.5
    p.paragraph_format.first_line_indent = first_line_indent
    run = p.add_run(text)
    run.font.name = "宋体"
    run._element.rPr.rFonts.set(qn('w:eastAsia'), "宋体")
    run.font.size = font_size
    run.font.bold = bold
    return p


def add_formula(doc, text, first_line_indent=Cm(1.5)):
    """
    添加 Word 原生公式（OMML）

    支持语法:
        x_{n}       -> 下标
        x^{n}       -> 上标
        x_{a}^{b}   -> 上下标

    参数:
        doc: Document 对象
        text: 公式文本，使用 ^{} 和 _{} 标记上下标
        first_line_indent: 首行缩进

    返回:
        paragraph 对象

    示例:
        add_formula(doc, "h_{0}^{(9)} \u2208 R^{3072}")
        add_formula(doc, "L_{Focal} = -\u03a3_{i} \u03b1_{c} (1-p_{ic})^{\u03b3}")
    """
    p = doc.add_paragraph()
    p.paragraph_format.line_spacing = 1.5
    p.paragraph_format.first_line_indent = first_line_indent

    def _add_mr(oMath, txt):
        """添加普通文本 run"""
        mr = etree.SubElement(oMath, qn('m:r'))
        mt = etree.SubElement(mr, qn('m:t'))
        mt.text = txt
        mt.set(qn('xml:space'), 'preserve')
        rPr = etree.SubElement(mr, qn('m:rPr'))
        scr = etree.SubElement(rPr, qn('m:scr'))
        scr.set(qn('m:val'), 'roman')
        sty = etree.SubElement(rPr, qn('m:sty'))
        sty.set(qn('m:val'), 'p')

    def _add_ssub(oMath, base, sub_text):
        """添加下标: base_{sub}"""
        sSub = etree.SubElement(oMath, qn('m:sSub'))
        e = etree.SubElement(sSub, qn('m:e'))
        r = etree.SubElement(e, qn('m:r'))
        t = etree.SubElement(r, qn('m:t'))
        t.text = base
        t.set(qn('xml:space'), 'preserve')
        sub = etree.SubElement(sSub, qn('m:sub'))
        r = etree.SubElement(sub, qn('m:r'))
        t = etree.SubElement(r, qn('m:t'))
        t.text = sub_text
        t.set(qn('xml:space'), 'preserve')

    def _add_ssup(oMath, base, sup_text):
        """添加上标: base^{sup}"""
        sSup = etree.SubElement(oMath, qn('m:sSup'))
        e = etree.SubElement(sSup, qn('m:e'))
        r = etree.SubElement(e, qn('m:r'))
        t = etree.SubElement(r, qn('m:t'))
        t.text = base
        t.set(qn('xml:space'), 'preserve')
        sup = etree.SubElement(sSup, qn('m:sup'))
        r = etree.SubElement(sup, qn('m:r'))
        t = etree.SubElement(r, qn('m:t'))
        t.text = sup_text
        t.set(qn('xml:space'), 'preserve')

    def _add_ssubsup(oMath, base, sub_text, sup_text):
        """添加上下标: base_{sub}^{sup}"""
        sSubSup = etree.SubElement(oMath, qn('m:sSubSup'))
        e = etree.SubElement(sSubSup, qn('m:e'))
        r = etree.SubElement(e, qn('m:r'))
        t = etree.SubElement(r, qn('m:t'))
        t.text = base
        t.set(qn('xml:space'), 'preserve')
        sub = etree.SubElement(sSubSup, qn('m:sub'))
        r = etree.SubElement(sub, qn('m:r'))
        t = etree.SubElement(r, qn('m:t'))
        t.text = sub_text
        t.set(qn('xml:space'), 'preserve')
        sup = etree.SubElement(sSubSup, qn('m:sup'))
        r = etree.SubElement(sup, qn('m:r'))
        t = etree.SubElement(r, qn('m:t'))
        t.text = sup_text
        t.set(qn('xml:space'), 'preserve')

    # 创建 OMML 公式容器
    oMathPara = etree.SubElement(p._element, qn('m:oMathPara'))
    oMath = etree.SubElement(oMathPara, qn('m:oMath'))

    # 第一步: 词法分析 - 将公式文本转为 token 列表
    tokens = []
    i = 0
    while i < len(text):
        if i + 1 < len(text) and text[i] == '_' and text[i + 1] == '{':
            end = text.find('}', i + 2)
            if end == -1:
                tokens.append(('text', '_'))
                i += 1
            else:
                sub_content = text[i + 2:end]
                # 检查是否紧跟 ^{
                j = end + 1
                if j + 1 < len(text) and text[j] == '^' and text[j + 1] == '{':
                    end2 = text.find('}', j + 2)
                    if end2 != -1:
                        sup_content = text[j + 2:end2]
                        tokens.append(('subsup', sub_content, sup_content))
                        i = end2 + 1
                    else:
                        tokens.append(('sub', sub_content))
                        i = end + 1
                else:
                    tokens.append(('sub', sub_content))
                    i = end + 1
        elif i + 1 < len(text) and text[i] == '^' and text[i + 1] == '{':
            end = text.find('}', i + 2)
            if end == -1:
                tokens.append(('text', '^'))
                i += 1
            else:
                tokens.append(('sup', text[i + 2:end]))
                i = end + 1
        else:
            j = i
            while j < len(text):
                if j + 1 < len(text) and text[j] in ('^', '_') and text[j + 1] == '{':
                    break
                j += 1
            tokens.append(('text', text[i:j]))
            i = j

    # 第二步: 语法分析 - 将上下标关联到基字符
    # 规则: 上下标的基字符从前一个 text token 的最后一个字符提取
    rendered = []
    idx = 0
    while idx < len(tokens):
        ttype = tokens[idx][0]
        if ttype == 'text':
            rendered.append(('text', tokens[idx][1]))
            idx += 1
        elif ttype in ('sub', 'sup', 'subsup'):
            base_char = ''
            if rendered and rendered[-1][0] == 'text':
                last_text = rendered[-1][1]
                if len(last_text) >= 1:
                    base_char = last_text[-1]
                    if len(last_text) == 1:
                        rendered.pop()
                    else:
                        rendered[-1] = ('text', last_text[:-1])
            if ttype == 'sub':
                rendered.append(('sub', base_char, tokens[idx][1]))
            elif ttype == 'sup':
                rendered.append(('sup', base_char, tokens[idx][1]))
            else:
                rendered.append(('subsup', base_char, tokens[idx][1], tokens[idx][2]))
            idx += 1
        else:
            idx += 1

    # 第三步: 生成 OMML XML
    for item in rendered:
        if item[0] == 'text':
            _add_mr(oMath, item[1])
        elif item[0] == 'sub':
            _add_ssub(oMath, item[1], item[2])
        elif item[0] == 'sup':
            _add_ssup(oMath, item[1], item[2])
        elif item[0] == 'subsup':
            _add_ssubsup(oMath, item[1], item[2], item[3])

    return p


# ============================================================
# 快速测试
# ============================================================
if __name__ == "__main__":
    doc = new_doc()
    add_heading(doc, "公式测试", level=1)

    add_para(doc, "下标示例：")
    add_formula(doc, "x_{n} + y_{n}")

    add_para(doc, "上标示例：")
    add_formula(doc, "R^{3072} \u2208 R^{d}")

    add_para(doc, "上下标示例：")
    add_formula(doc, "h_{0}^{(9)} + h_{0}^{(10)}")

    add_para(doc, "复杂公式示例：")
    add_formula(doc, "L_{Focal} = -\u03a3_{i} \u03a3_{c} \u03b1_{c} (1 - p_{ic})^{\u03b3} log(p_{ic})")

    add_para(doc, "注意力公式：")
    add_formula(doc, "score_{k}(h_{i}) = W_{k}^{T} \u00b7 h_{i}")

    add_para(doc, "Last4Layer 拼接：")
    add_formula(doc, "h_{concat} = [h_{0}^{(9)}; h_{0}^{(10)}; h_{0}^{(11)}; h_{0}^{(12)}] \u2208 R^{3072}")

    doc.save("test_formula.docx")
    print("测试文档已生成: test_formula.docx")
