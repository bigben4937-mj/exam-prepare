exam-prepare 随包的二进制依赖（离线安装用）。

这里的 wheel 绑定一个平台和一个 Python 版本：Windows x64、CPython 3.14。
Python 版本或平台不同的机器装不上它们，请改用  pip install -r requirements.txt  联网安装。

    lxml-6.2.1-cp314-cp314-win_amd64.whl          python-docx 的依赖；公式链路的 XSLT 引擎      必需
    python_docx-1.2.0-py3-none-any.whl            生成与批改 Word                               必需
    openpyxl-3.1.5-py2.py3-none-any.whl           考点清单.xlsx                                 必需
    latex2mathml-3.81.1-py3-none-any.whl          LaTeX -> MathML                              数理卷需要
    typing_extensions-4.16.0-py3-none-any.whl     python-docx 的依赖
    et_xmlfile-2.0.0-py3-none-any.whl             openpyxl 的依赖
    pywin32-312-cp314-cp314-win_amd64.whl         docx -> PDF 走 Word COM                       可选
    pillow-13.0.0-cp314-cp314-win_amd64.whl       思维导图 PNG                                  可选

安装方式（不联网）：

    python -m pip install --no-index --find-links <本目录> <包名>
    或  python "<技能目录>/scripts/exam_prepare.py" doctor --fix   （只装缺的）

纯 Python 的包已解包在 ../vendor/，不装也能用。
重建方法：

    python -m pip download -d wheels --only-binary=:all: --python-version 3.14 --platform win_amd64 \
        --implementation cp --abi cp314 \
        python-docx==1.2.0 typing_extensions==4.16.0 openpyxl==3.1.5 et_xmlfile==2.0.0 \
        latex2mathml==3.81.1 lxml==6.2.1 pywin32==312 pillow==13.0.0
