# python-pptx-omml

[python-pptx](https://github.com/scanny/python-pptx) (v1.0.2) 的增强分支：为 python-pptx 增加 **Office 原生公式（OMML）的识别与绘制**能力。

> 原生 python-pptx 的 text API 读不到 OMML 公式（`shape.text` 对含公式的文本框返回空），导致含公式的形状被误判为"空框"。本分支直接在库层解决该问题，并补全公式生成能力。

## ✨ 特性

- **识别**：`shape.text` / `text_frame.text` 自动包含段落内 `a14:m` 公式（LaTeX 形式，按文档顺序混排）——含公式的文本框不再显示为空
- **绘制**：`from pptx.omml import om, ssub, ssup, frac, nary, set_omath, ...` 生成 Office 原生公式（下标/上标/分数/∑ 等，可编辑、PowerPoint 原生渲染）
- **零破坏**：不含公式的段落行为与原版完全一致；纯新增 `pptx/omml.py` + 仅修改 `_Paragraph.text` getter
- 完整保留 python-pptx 1.0.2 全部既有功能（文本/形状/表格/图表/图片/媒体）

## 📦 目录结构

```
python-pptx-omml/
├── pptx/                # 完整补丁版 python-pptx 包（含新增 pptx/omml.py）
├── patches/             # 补丁包：给"已安装官方 python-pptx"的环境打补丁
│   ├── omml.py          #   补丁模块
│   ├── apply_patch.py   #   自动打补丁脚本
│   └── README.md        #   补丁说明
├── pyproject.toml       # 包配置（可 pip install）
└── LICENSE              # MIT（保留 python-pptx 原始版权）
```

## 🚀 安装

### 方式一：完整安装（替代官方包，推荐）

```bash
pip install git+https://github.com/<your-name>/python-pptx-omml.git
# 或本地构建
pip install build && python -m build
pip install dist/python_pptx_omml-*.whl
```

> 注意：本包 import 名仍为 `pptx`，会与官方 python-pptx 冲突——安装前请先卸载官方版。

### 方式二：给现有 python-pptx 打补丁

```bash
python patches/apply_patch.py            # 自动定位 site-packages
python patches/apply_patch.py <site-packages路径>
```

脚本会：① 拷贝 `pptx/omml.py` 到安装目录；② 修改 `pptx/text/text.py` 的 `_Paragraph.text`。已打补丁的环境会跳过。

## 📖 用法

```python
from pptx import Presentation
from pptx.omml import set_omath, ssub, ssup, frac, nary, om

prs = Presentation('deck.pptx')

# 识别：读取已有公式（LaTeX 形式）
text = prs.slides[0].shapes[2].text
# -> 'a_{n} = \\frac{1}{n}（n = 1，2，…，7）'

# 绘制：生成公式（文本必须用 om() 包裹，禁止裸文本）
shape = prs.slides[0].shapes.add_textbox(1, 1, 6, 1)
set_omath(shape, ssub('a', 'n') + om(' = ') + frac('1', 'n'))
set_omath(shape, ssub('S', 'n') + om(' = ') + nary('∑', 'i=1', 'n', ssub('a', 'i')))
set_omath(shape, ssub('a', 'n') + om(' = ') + ssup('(-1)', 'n') + om('（n∈N*）'))
```

### pptx.omml API

| 函数 | 说明 |
|---|---|
| `omml_to_latex(el)` / `omml_to_unicode(el)` | OMML 元素 → LaTeX / Unicode 文本 |
| `om(text)` | 文本 → 数学 run（OMML 中文本必须 m:r 包裹） |
| `ssub(base, sub)` / `ssup(base, sup)` | 下标 / 上标 |
| `frac(num, den)` | 分数 |
| `nary(chr, sub, sup, e)` | ∑ / ∫ / ∏ 及上下限 |
| `set_omath(shape, xml_inner)` | 把形状文本框内容替换为公式 |
| `om_math_tb(slide, ...)` | 新建整段公式文本框 |
| `txt_omath_inline(slide, ...)` | 新建"文本+公式"混排文本框 |

## ⚠️ 注意事项

1. **禁止裸文本**：`ssub('a','n') + ' = ' + frac(...)` 中的 `' = '` 会丢失且非法——必须 `om(' = ')`
2. `text_frame.clear()` 只删 `a:r` 不删公式（python-pptx 原生行为）——清空含公式段落用 `set_omath(shape, '')`
3. 公式 run 必须带 `a:rPr`（solidFill 深蓝 + 字体声明），否则 PowerPoint/WPS 渲染成白色（`pptx.omml` 已内置）
4. 基于 python-pptx 1.0.2 验证（2024-08）；官方项目已两年无更新，补丁冲突风险低

## 📄 许可

MIT License。python-pptx 原始版权归 Steve Canny；OMML 扩展部分（`pptx/omml.py` 及 `text.py` 修改）版权归本仓库贡献者。详见 [LICENSE](LICENSE)。
