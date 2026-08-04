# 补丁包：给已安装的官方 python-pptx 增加 OMML 公式支持

如果您的环境已安装官方 python-pptx（1.0.x），无需替换整个包，用本补丁包即可：

## 使用

```bash
python apply_patch.py             # 自动定位 site-packages
python apply_patch.py <路径>      # 或手动指定 site-packages 目录
```

脚本做两件事：
1. 拷贝 `omml.py` → `<site-packages>/pptx/omml.py`
2. 修改 `<site-packages>/pptx/text/text.py` 的 `_Paragraph.text` getter：
   按文档顺序拼接 `a:r / a:br / a:fld / a14:m`，其中 OMML 公式输出为 LaTeX 文本

已打过补丁的环境会自动跳过（检测 `OMML 补丁` 标记）。

## 效果

- **识别**：`shape.text` 自动包含公式（如 `a_{n} = \frac{1}{n}`），含公式形状不再被误判为空框
- **绘制**：`from pptx.omml import set_omath, ssub, ssup, frac, nary, om`

```python
from pptx.omml import set_omath, ssub, om, frac
set_omath(shape, ssub('a', 'n') + om(' = ') + frac('1', 'n'))  # a_n = 1/n
```

> ⚠️ OMML 中文本必须用 `om()` 包裹（禁止裸文本拼接）。
> 基于 python-pptx 1.0.2 验证（2024-08）；升级 python-pptx 后需重新执行本脚本。
