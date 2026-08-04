# -*- coding: utf-8 -*-
"""给已安装的官方 python-pptx 打 OMML 补丁（方式二：不替换整个包）。

用法:
    python apply_patch.py                 # 自动定位 site-packages
    python apply_patch.py <site-packages> # 或手动指定

脚本执行:
    1. 拷贝本目录 omml.py 到 <site-packages>/pptx/omml.py
    2. 修改 <site-packages>/pptx/text/text.py 的 _Paragraph.text getter
       （按文档顺序拼接 a:r/a:br/a:fld/a14:m，公式输出 LaTeX）
已打补丁的环境会跳过（检测 'OMML 补丁' 标记）。

兼容: python-pptx 1.0.x（基于 1.0.2 验证）
"""
import os
import shutil
import sys

OLD = 'return "".join(elm.text for elm in self._element.content_children)'
NEW = (
    '# ---OMML 补丁：按文档顺序拼接文本 run / 换行 / 域 / 公式(a14:m)---\n'
    '        from pptx.oxml.ns import qn\n'
    '        from pptx.omml import omml_to_latex, A14_M_TAG\n'
    '        parts = []\n'
    '        for child in self._p:\n'
    '            tag = child.tag\n'
    '            if tag == qn("a:r") or tag == qn("a:br") or tag == qn("a:fld"):\n'
    '                parts.append(child.text)\n'
    '            elif tag == A14_M_TAG:\n'
    '                parts.append(omml_to_latex(child))\n'
    '        return "".join(parts)'
)


def find_site_packages():
    try:
        import pptx
        return os.path.dirname(os.path.dirname(pptx.__file__))
    except ImportError:
        return None


def patch_text_py(text_py):
    with open(text_py, encoding='utf-8') as f:
        src = f.read()
    if 'OMML 补丁' in src:
        print('[跳过] text.py 已打过补丁')
        return
    if OLD not in src:
        print('[警告] 未找到目标代码，可能不是 python-pptx 1.0.x，请手动修改 text.py')
        return
    with open(text_py, 'w', encoding='utf-8') as f:
        f.write(src.replace(OLD, NEW, 1))
    print('[完成] text.py 补丁已应用')


def main():
    base = sys.argv[1] if len(sys.argv) > 1 else find_site_packages()
    if not base or not os.path.isdir(os.path.join(base, 'pptx')):
        print('未找到 site-packages，请手动传入路径：python apply_patch.py <site-packages>')
        return
    here = os.path.dirname(os.path.abspath(__file__))
    # 1. 拷贝 omml.py
    dst = os.path.join(base, 'pptx', 'omml.py')
    if os.path.exists(dst):
        print('[跳过] omml.py 已存在')
    else:
        shutil.copy2(os.path.join(here, 'omml.py'), dst)
        print('[完成] omml.py 已安装到', dst)
    # 2. 修改 text.py
    patch_text_py(os.path.join(base, 'pptx', 'text', 'text.py'))
    print('补丁完成。验证：from pptx.omml import set_omath; 公式形状的 shape.text 应含 LaTeX')


if __name__ == '__main__':
    main()
