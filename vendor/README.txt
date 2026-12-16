exam-prepare 随包的纯 Python 依赖（免安装）。

环境里没有对应包时，本技能的脚本会把本目录加到 sys.path 末尾自动回退；环境里已装的包优先。
本目录只放纯 Python 包，二进制包（lxml、pywin32、Pillow）在 ../../wheels/ 里，由 doctor --fix 离线安装。

    docx/                 python-docx 1.2.0      MIT     生成与批改 Word
    typing_extensions.py  typing_extensions 4.16.0  PSF  python-docx 的依赖
    openpyxl/             openpyxl 3.1.5         MIT     考点清单.xlsx
    et_xmlfile/           et_xmlfile 2.0.0       MIT     openpyxl 的依赖
    latex2mathml/         latex2mathml 3.81.1    MIT     LaTeX -> MathML（公式第一步）

各包的许可见同目录的 *.dist-info。
重建方法（在本目录的上一级执行）：

    python -m pip install --target vendor --no-deps --no-compile \
        python-docx==1.2.0 typing_extensions==4.16.0 openpyxl==3.1.5 et_xmlfile==2.0.0 latex2mathml==3.81.1

然后删除 vendor/bin 与所有 __pycache__。
