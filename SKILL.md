---
name: word-formula
description: >-
  在 Word (.docx) 中插入可编辑的原生数学公式（OMML）。
  支持上下标、上下标组合，公式可被 Word 公式编辑器选中编辑。
  触发场景：Word 公式、docx 公式、数学公式、上下标、OMML、插入公式。
---

# Word 原生公式插入

## 功能

在 Word 文档中插入 Word 原生公式对象（OMML），而非格式化文本。公式可点击编辑、支持公式编辑器。

## 安装依赖

```bash
pip install python-docx lxml
```

## 核心函数

从 `scripts/word_formula.py` 导入：

```python
from word_formula import new_doc, add_heading, add_para, add_formula
```

### `add_formula(doc, text, first_line_indent=Cm(1.5))`

插入 Word 原生公式。

**公式语法：**

| 语法 | 说明 | 渲染结果 |
|------|------|---------|
| `x_{n}` | 下标 | xₙ |
| `x^{n}` | 上标 | xⁿ |
| `x_{a}^{b}` | 上下标 | xₐᵇ |

**解析规则：**
1. `_{}` 和 `^{}` 的基字符从前一个文本 token 的末尾字符提取
2. 如果 `_{}` 后紧跟 `^{}`，自动合并为 `sSubSup` 元素
3. 使用 `m:sSub`、`m:sSup`、`m:sSubSup` OMML 元素

## 使用示例

```python
from word_formula import new_doc, add_heading, add_para, add_formula

doc = new_doc()
add_heading(doc, "模型架构", level=1)

add_para(doc, "Last4Layer 拼接操作：")
add_formula(doc, "h_{concat} = [h_{0}^{(9)}; h_{0}^{(10)}] \u2208 R^{3072}")

add_para(doc, "Focal Loss 损失函数：")
add_formula(doc, "L_{Focal} = -\u03a3_{i} \u03a3_{c} \u03b1_{c} (1 - p_{ic})^{\u03b3} log(p_{ic})")

add_para(doc, "多头注意力得分：")
add_formula(doc, "score_{k}(h_{i}) = W_{k}^{T} \u00b7 h_{i}")

doc.save("output.docx")
```

## 常用 Unicode 符号

| 符号 | Unicode | 说明 |
|------|---------|------|
| ∈ | \u2208 | 属于 |
| Σ | \u03a3 | 求和 |
| α | \u03b1 | alpha |
| β | \u03b2 | beta |
| γ | \u03b3 | gamma |
| θ | \u03b8 | theta |
| · | \u00b7 | 点乘 |
| × | \u00d7 | 乘号 |
| √ | \u221a | 根号 |
| ≪ | \u226a | 远小于 |

## 完整文档生成示例

```python
from word_formula import new_doc, add_heading, add_para, add_formula
from docx.shared import Cm

doc = new_doc()

add_heading(doc, "数学公式汇总", level=1)

add_heading(doc, "1. 注意力机制", level=2)
add_para(doc, "公式 2-1：Q、K、V 线性变换")
add_formula(doc, "Q = X\u00b7W_{Q},  K = X\u00b7W_{K},  V = X\u00b7W_{V}")

add_para(doc, "公式 2-2：缩放点积注意力")
add_formula(doc, "Attention(Q, K, V) = softmax(Q\u00b7K^{T} / \u221a d_{k}) \u00b7 V")

add_heading(doc, "2. 损失函数", level=2)
add_para(doc, "公式 3-7：Focal Loss")
add_formula(doc, "L_{Focal} = -\u03a3_{i} \u03a3_{c} \u03b1_{c} (1 - p_{ic})^{\u03b3} log(p_{ic})")

doc.save("formulas.docx")
```

## 技术原理

使用 python-docx 的 lxml 底层 API 直接写入 OMML (Office Math Markup Language) XML：

1. 创建 `m:oMathPara` > `m:oMath` 容器
2. 词法分析：扫描 `^{}` `_{}` 标记
3. 语法分析：将上下标关联到基字符
4. 生成 `m:sSub` / `m:sSup` / `m:sSubSup` 元素

## 注意事项

- 公式字体自动使用 Cambria Math
- 基字符必须是单个字符（如 `h_{0}` 中的 `h`）
- 复杂公式建议拆分为多个 `add_formula` 调用
