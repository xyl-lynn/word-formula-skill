# Word Formula Skill

在 Word (.docx) 中插入可编辑的原生数学公式（OMML），支持上下标、分数、根号等。

## 安装

```bash
pip install python-docx lxml
```

## 使用

```python
from word_formula import new_doc, add_heading, add_para, add_formula

doc = new_doc()
add_heading(doc, "示例文档", level=1)
add_para(doc, "以下是公式：")
add_formula(doc, "h_{0}^{(9)} \u2208 R^{3072}")
doc.save("output.docx")
```

## 公式语法

| 语法 | 说明 | 示例 |
|------|------|------|
| `x_{n}` | 下标 | xₙ |
| `x^{n}` | 上标 | xⁿ |
| `x_{a}^{b}` | 上下标 | xₐᵇ |
| `\u2208` | 属于 ∈ | |
| `\u03a3` | 求和 Σ | |
| `\u03b1` | 希腊字母 α | |

## 示例

```python
# Focal Loss
add_formula(doc, "L_{Focal} = -\u03a3_{i} \u03a3_{c} \u03b1_{c} (1 - p_{ic})^{\u03b3} log(p_{ic})")

# Last4Layer 拼接
add_formula(doc, "h_{concat} = [h_{0}^{(9)}; h_{0}^{(10)}; h_{0}^{(11)}; h_{0}^{(12)}]")

# 多头注意力
add_formula(doc, "score_{k}(h_{i}) = W_{k}^{T} \u00b7 h_{i}")
```

## 原理

使用 python-docx 的 lxml 底层 API 直接写入 OMML (Office Math Markup Language) XML，生成 Word 原生公式对象。公式在 Word 中可点击编辑、支持公式编辑器。

### 核心元素

- `m:oMathPara` - 公式段落
- `m:oMath` - 公式容器
- `m:sSub` - 下标 (base_{sub})
- `m:sSup` - 上标 (base^{sup})
- `m:sSubSup` - 上下标 (base_{sub}^{sup})
- `m:r` / `m:t` - 文本 run

### 解析规则

1. 扫描公式文本，识别 `^{}` `_{}` 标记
2. 下标/上标的基字符从前一个文本 token 的末尾提取
3. 如果 `_{}` 后紧跟 `^{}`，合并为 `sSubSup` 元素
4. 生成对应的 OMML XML 结构
