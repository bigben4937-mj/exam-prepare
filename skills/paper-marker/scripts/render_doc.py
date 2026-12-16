# -*- coding: utf-8 -*-
"""用 Word COM 把 docx 渲染为 PDF，供逐页核验红色标注与批注效果。

用法： python -I render_doc.py 批改后试卷.docx --outdir preview
需要 Windows + 已安装 Word（pywin32）。不可用时按提示改用环境内其他文档渲染工具。
"""
import argparse
import os
import sys


def main():
    import sys as _sys
    for _stream in (_sys.stdout, _sys.stderr):  # 中文 Windows 的管道默认 GBK：统一 UTF-8 输出，写不出的字符替换掉
        if hasattr(_stream, "reconfigure"):
            _stream.reconfigure(encoding="utf-8", errors="replace")
    ap = argparse.ArgumentParser()
    ap.add_argument("docx")
    ap.add_argument("--outdir", default=".")
    args = ap.parse_args()

    try:
        import win32com.client  # noqa
    except ImportError:
        print("需要 pywin32（pip install pywin32），或改用环境内的文档渲染工具核验。")
        sys.exit(2)

    import pythoncom
    pythoncom.CoInitialize()
    word = None
    try:
        try:  # 早绑定方法解析更稳，失败退回动态绑定
            word = win32com.client.gencache.EnsureDispatch("Word.Application")
        except Exception:
            word = win32com.client.DispatchEx("Word.Application")
        word.Visible = False
        doc = word.Documents.Open(os.path.abspath(args.docx), ReadOnly=True)
        os.makedirs(args.outdir, exist_ok=True)
        pdf = os.path.abspath(os.path.join(args.outdir,
                                           os.path.splitext(os.path.basename(args.docx))[0] + ".pdf"))
        doc.ExportAsFixedFormat(OutputFileName=pdf, ExportFormat=17)  # 17 = wdExportFormatPDF
        doc.Close(False)
        doc = None
        if os.path.exists(pdf):
            print(pdf)
        else:
            print("PDF 未生成，请检查 Word 导出权限。")
            sys.exit(1)
    finally:
        if word is not None:
            try:
                word.Quit()
            except Exception:
                print("提示：Word 进程退出异常（不影响已生成的 PDF），如有残留可手动关闭。")
        pythoncom.CoUninitialize()


if __name__ == "__main__":
    main()
