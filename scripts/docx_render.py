# -*- coding: utf-8 -*-
"""把 docx 渲染成 PDF（并逐页转 PNG），供出卷与批改后的页面核验。

用法： python docx_render.py 试卷.docx --outdir preview [--dpi 110] [--pdf-only] [--json]

渲染引擎按顺序尝试，哪个可用用哪个：
  word-pywin32   子技能 paper-marker 的 render_doc.py（Windows + Word + pywin32）
  word-powershell PowerShell 调 Word COM（Windows + Word，不需要 pywin32）
  libreoffice    soffice / libreoffice / zcode-soffice（无 Word 时；分页与字体可能与 Word 略有差异）
PDF 转 PNG：pdftoppm → PyMuPDF → pypdfium2，都没有时只出 PDF。
Word 渲染前会更新域，页脚的"共 Y 页"才是真实页数。输出 JSON：{ok, pdf, engine, pages, pngs, notes}。
"""
import argparse
import glob
import os
import re
import shutil
import sys
import tempfile

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from ep_core import run, sub_script, utf8_stdio  # noqa: E402

PS1 = r'''param([string]$src, [string]$dst)
$word = New-Object -ComObject Word.Application
$word.Visible = $false
$word.DisplayAlerts = 0
try {
  $doc = $word.Documents.Open($src, $false, $true)
  try { $doc.Fields.Update() | Out-Null } catch {}
  $doc.ExportAsFixedFormat($dst, 17)
  $doc.Close($false)
} finally { try { $word.Quit() } catch {} }
'''
SOFFICE_DIRS = [r'C:\Program Files\LibreOffice\program', r'C:\Program Files (x86)\LibreOffice\program',
                '/Applications/LibreOffice.app/Contents/MacOS', '/usr/lib/libreoffice/program']


def _word_pywin32(docx, outdir):
    rc, out, err = run([sys.executable, '-B', sub_script('paper-marker', 'render_doc.py'), docx, '--outdir', outdir],
                       timeout=300)
    pdf = os.path.join(outdir, os.path.splitext(os.path.basename(docx))[0] + '.pdf')
    if rc == 0 and os.path.isfile(pdf):
        return pdf, ''
    return None, (err or out).strip().splitlines()[-1][:120] if (err or out).strip() else 'render_doc.py 退出码 %s' % rc


def _word_powershell(docx, outdir):
    if os.name != 'nt':
        return None, '非 Windows'
    folder = tempfile.mkdtemp(prefix='ep_ps_')
    try:
        script = os.path.join(folder, 'to_pdf.ps1')
        with open(script, 'w', encoding='ascii') as f:
            f.write(PS1)
        pdf = os.path.abspath(os.path.join(outdir, os.path.splitext(os.path.basename(docx))[0] + '.pdf'))
        rc, out, err = run(['powershell', '-NoProfile', '-ExecutionPolicy', 'Bypass', '-File', script,
                            '-src', os.path.abspath(docx), '-dst', pdf], timeout=300)
        if os.path.isfile(pdf):
            return pdf, ''
        return None, (err or out).strip().splitlines()[-1][:120] if (err or out).strip() else 'PowerShell 未生成 PDF（本机没装 Word？）'
    finally:
        shutil.rmtree(folder, ignore_errors=True)


def _find_soffice():
    for name in ('soffice', 'libreoffice', 'zcode-soffice'):
        found = shutil.which(name)
        if found:
            return found
    for folder in SOFFICE_DIRS:
        for exe in ('soffice.exe', 'soffice'):
            cand = os.path.join(folder, exe)
            if os.path.isfile(cand):
                return cand
    return None


def _libreoffice(docx, outdir):
    exe = _find_soffice()
    if not exe:
        return None, '未找到 LibreOffice'
    rc, out, err = run([exe, '--headless', '--convert-to', 'pdf', '--outdir', os.path.abspath(outdir), os.path.abspath(docx)],
                       timeout=300)
    pdf = os.path.join(outdir, os.path.splitext(os.path.basename(docx))[0] + '.pdf')
    if os.path.isfile(pdf):
        return pdf, ''
    return None, (err or out).strip().splitlines()[-1][:120] if (err or out).strip() else 'LibreOffice 未生成 PDF'


ENGINES = (('word-pywin32', _word_pywin32), ('word-powershell', _word_powershell), ('libreoffice', _libreoffice))


def to_pdf(docx, outdir):
    """返回 (pdf 路径或 None, 引擎名或 '', [试过的引擎及失败原因])。"""
    os.makedirs(outdir, exist_ok=True)
    tried = []
    for name, fn in ENGINES:
        pdf, why = fn(os.path.abspath(docx), outdir)
        if pdf:
            return pdf, name, tried
        tried.append('%s：%s' % (name, why))
    return None, '', tried


def pdf_page_count(pdf):
    try:
        import fitz  # PyMuPDF
        with fitz.open(pdf) as doc:
            return doc.page_count
    except Exception:
        pass
    try:
        import pypdfium2 as pdfium
        return len(pdfium.PdfDocument(pdf))
    except Exception:
        pass
    info = shutil.which('pdfinfo')
    if info:
        rc, out, _err = run([info, pdf], timeout=60)
        m = re.search(r'Pages:\s+(\d+)', out)
        if rc == 0 and m:
            return int(m.group(1))
    try:
        with open(pdf, 'rb') as f:
            return len(re.findall(rb'/Type\s*/Page[^s]', f.read()))
    except OSError:
        return 0


def _ascii_copy(pdf):
    """poppler 在 Windows 上不认非 ASCII 路径：先复制到纯英文临时路径再转。"""
    folder = tempfile.mkdtemp(prefix='ep_pdf_')
    try:
        if all(ord(c) < 128 for c in os.path.abspath(pdf)):
            return pdf, None
        target = os.path.join(folder, 'in.pdf')
        shutil.copyfile(pdf, target)
        return target, folder
    except OSError:
        shutil.rmtree(folder, ignore_errors=True)
        return pdf, None


def to_pngs(pdf, outdir, dpi=110):
    """逐页 PNG，命名 <原名>-p01.png …。返回 (文件列表, 用的工具或 '')。"""
    os.makedirs(outdir, exist_ok=True)
    stem = os.path.splitext(os.path.basename(pdf))[0]
    try:
        import fitz  # PyMuPDF
        made = []
        with fitz.open(pdf) as doc:
            for i, page in enumerate(doc, 1):
                target = os.path.join(outdir, '%s-p%02d.png' % (stem, i))
                page.get_pixmap(dpi=dpi).save(target)
                made.append(target)
        return made, 'PyMuPDF'
    except Exception:
        pass
    exe = shutil.which('pdftoppm')
    if exe:
        src, folder = _ascii_copy(pdf)
        prefix = os.path.join(folder or outdir, 'page')
        rc, out, err = run([exe, '-r', str(dpi), '-png', src, prefix], timeout=600)
        made = []
        for i, path in enumerate(sorted(glob.glob(prefix + '-*.png')), 1):
            target = os.path.join(outdir, '%s-p%02d.png' % (stem, i))
            shutil.move(path, target)
            made.append(target)
        if folder:
            shutil.rmtree(folder, ignore_errors=True)
        if made:
            return made, 'pdftoppm'
    try:
        import pypdfium2 as pdfium
        made = []
        for i, page in enumerate(pdfium.PdfDocument(pdf), 1):
            target = os.path.join(outdir, '%s-p%02d.png' % (stem, i))
            page.render(scale=dpi / 72).to_pil().save(target)
            made.append(target)
        return made, 'pypdfium2'
    except Exception:
        pass
    return [], ''


def render(docx, outdir, dpi=110, pdf_only=False):
    notes = []
    pdf, engine, tried = to_pdf(docx, outdir)
    if not pdf:
        return {'ok': False, 'pdf': None, 'engine': '', 'pages': 0, 'pngs': [],
                'notes': ['没有可用的渲染器（需 Word 或 LibreOffice）：保留 DOCX，交付时如实说明"未完成页面核验"。'] + tried}
    notes.extend(tried)
    if engine == 'libreoffice':
        notes.append('LibreOffice 渲染：分页与字体可能与 Word 略有差异')
    pages = pdf_page_count(pdf)
    pngs = []
    if not pdf_only:
        pngs, tool = to_pngs(pdf, os.path.join(outdir, 'png'), dpi)
        if not pngs:
            notes.append('没有 PDF 转图工具（pdftoppm / PyMuPDF / pypdfium2）：PDF 已生成，可直接查看 PDF 逐页核验')
    return {'ok': True, 'pdf': pdf, 'engine': engine, 'pages': pages, 'pngs': pngs, 'notes': notes}


def main():
    utf8_stdio()
    ap = argparse.ArgumentParser(description='docx → PDF（→ 逐页 PNG）')
    ap.add_argument('docx', nargs='+')
    ap.add_argument('--outdir', default='preview')
    ap.add_argument('--dpi', type=int, default=110)
    ap.add_argument('--pdf-only', action='store_true')
    ap.add_argument('--json', action='store_true', help='只输出 JSON')
    args = ap.parse_args()
    import json
    results = []
    for docx in args.docx:
        if not os.path.isfile(docx):
            results.append({'ok': False, 'docx': docx, 'notes': ['文件不存在']})
            continue
        res = render(docx, args.outdir, args.dpi, args.pdf_only)
        res['docx'] = os.path.abspath(docx)
        results.append(res)
    if args.json:
        print(json.dumps(results[0] if len(results) == 1 else results, ensure_ascii=False, indent=1))
        return 0 if all(r['ok'] for r in results) else 1
    for res in results:
        if not res['ok']:
            print('FAIL %s' % res['docx'])
        else:
            print('PDF   %s（%d 页 · %s）' % (res['pdf'], res['pages'], res['engine']))
            for png in res['pngs']:
                print('PNG   ' + png)
        for note in res['notes']:
            print('提示  ' + note)
    return 0 if all(r['ok'] for r in results) else 1


if __name__ == '__main__':
    sys.exit(main())
