# -*- coding: utf-8 -*-
"""出卷排版工具箱：A4 卷面骨架、字体、页码域、题号/选项/答题区，以及 LaTeX → Word 原生公式（OMML）。

取自两次真实出卷（电脑卷、高数卷）构建脚本的公共部分：每份卷子的构建脚本只写"板块怎么排"，
字体、行距、页码域、选项表、答题区、公式都从这里取。答题区与选项表复用子技能的 word_components。

公式引擎两套，自动选择：
  xsl     latex2mathml → Office 自带 MML2OMML.XSL → OMML（高数卷验证过；cases 环境走手工 OMML）
  pandoc  pandoc 把 $...$ 转成带原生公式的 docx，再取出 m:oMath（没有 MS Office 的机器用）
写法：正文里用 $...$ 包住 LaTeX，交给 para_math / add_math_choices；JSON 里的 LaTeX 一律双反斜杠。
"""
import glob
import os
import re
import shutil
import tempfile
import zipfile

from ep_core import FIX_HINT, ensure, load_script, run, use_vendor

use_vendor()  # 环境里的 python-docx 优先，没装时用随包 vendor/
try:
    from docx import Document
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn
    from docx.shared import Cm, Mm, Pt, RGBColor
except ImportError as _error:  # 二进制依赖（lxml）缺失时 vendor 也救不了
    raise SystemExit('[paper_kit] 缺依赖（%s）：运行  %s' % (_error, FIX_HINT))

EAST, LATIN, SIZE = '宋体', 'Times New Roman', 12
M = 'http://schemas.openxmlformats.org/officeDocument/2006/math'
CASES_RE = re.compile(r'\\begin\{cases\}(.*?)\\end\{cases\}', re.S)


def ET_fromstring(data):
    import lxml.etree as ET
    return ET.fromstring(data)


_wc = load_script('word_components', 'exam-paper-word-edit')  # 子技能的答题区与选项表组件
add_answer_area, add_choices, _table, available_width_mm = (
    _wc.add_answer_area, _wc.add_choices, _wc._table, _wc.available_width_mm)


# ---------------------------------------------------------------- 字体与段落

def set_font(run, size=SIZE, bold=False, east=EAST, latin=LATIN, underline=False, color=None):
    """显式设置中西文字体并清掉主题字体覆盖（只设西文字体时中文会继承主题字体）。"""
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.underline = underline
    if color is not None:
        run.font.color.rgb = RGBColor.from_string(color)
    rpr = run._r.get_or_add_rPr()
    fonts = rpr.find(qn('w:rFonts'))
    if fonts is None:
        fonts = OxmlElement('w:rFonts')
        rpr.insert(0, fonts)
    for name in ('asciiTheme', 'hAnsiTheme', 'eastAsiaTheme', 'cstheme', 'csTheme'):
        fonts.attrib.pop(qn('w:' + name), None)
    fonts.set(qn('w:ascii'), latin)
    fonts.set(qn('w:hAnsi'), latin)
    fonts.set(qn('w:eastAsia'), east)
    fonts.set(qn('w:cs'), latin)
    lang = rpr.find(qn('w:lang'))
    if lang is None:
        lang = OxmlElement('w:lang')
        rpr.append(lang)
    lang.set(qn('w:val'), 'en-US')
    lang.set(qn('w:eastAsia'), 'zh-CN')
    return run


def _place(p, align, before, after, indent, hang, line):
    fmt = p.paragraph_format
    fmt.space_before = Pt(before)
    fmt.space_after = Pt(after)
    if line is not None:
        fmt.line_spacing = line
    if align is not None:
        fmt.alignment = align
    if indent:
        fmt.left_indent = Cm(indent)
    if hang:
        fmt.first_line_indent = Cm(-hang)
    return p


def para(doc, text='', size=SIZE, bold=False, align=None, before=0, after=6,
         indent=0.0, hang=0.0, line=1.25, underline=False, east=EAST, latin=LATIN):
    p = doc.add_paragraph()
    _place(p, align, before, after, indent, hang, line)
    if text:
        set_font(p.add_run(text), size=size, bold=bold, east=east, latin=latin, underline=underline)
    return p


def para_math(doc, text, size=SIZE, bold=False, align=None, before=0, after=6,
              indent=0.0, hang=0.0, line=1.25, formula=None):
    """含 $...$ 行内公式的段落；没有 $ 时与 para 相同。"""
    p = doc.add_paragraph()
    _place(p, align, before, after, indent, hang, line)
    (formula or default_formula()).rich(p, text, font_setter=lambda r: set_font(r, size=size, bold=bold))
    return p


def setup_doc(margins_cm=2.0, east=EAST, latin=LATIN, size=SIZE, landscape=False):
    """A4 纵向（或横向）、四边 2 厘米、正文样式中西文字体与 1.25 倍行距。"""
    doc = Document()
    sec = doc.sections[0]
    w, h = Cm(21), Cm(29.7)
    sec.page_width, sec.page_height = (h, w) if landscape else (w, h)
    for m in ('top_margin', 'bottom_margin', 'left_margin', 'right_margin'):
        setattr(sec, m, Cm(margins_cm))
    st = doc.styles['Normal']
    st.font.name = latin
    st.font.size = Pt(size)
    rpr = st.element.get_or_add_rPr()
    fonts = rpr.find(qn('w:rFonts'))
    if fonts is None:
        fonts = OxmlElement('w:rFonts')
        rpr.insert(0, fonts)
    for a in ('asciiTheme', 'hAnsiTheme', 'eastAsiaTheme', 'cstheme', 'csTheme'):
        fonts.attrib.pop(qn('w:' + a), None)
    fonts.set(qn('w:ascii'), latin)
    fonts.set(qn('w:hAnsi'), latin)
    fonts.set(qn('w:eastAsia'), east)
    fonts.set(qn('w:cs'), latin)
    lang = OxmlElement('w:lang')
    lang.set(qn('w:val'), 'en-US')
    lang.set(qn('w:eastAsia'), 'zh-CN')
    rpr.append(lang)
    st.paragraph_format.line_spacing = 1.25
    st.paragraph_format.space_after = Pt(6)
    return doc


def add_footer(doc, prefix='第 ', middle=' 页 共 ', suffix=' 页', size=10.5):
    """页脚居中页码域：PAGE / NUMPAGES（渲染前更新域后才是真实页数）。"""
    p = doc.sections[0].footer.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(0)

    def field(instr):
        run = p.add_run()
        begin = OxmlElement('w:fldChar')
        begin.set(qn('w:fldCharType'), 'begin')
        instr_el = OxmlElement('w:instrText')
        instr_el.set(qn('xml:space'), 'preserve')
        instr_el.text = instr
        end = OxmlElement('w:fldChar')
        end.set(qn('w:fldCharType'), 'end')
        run._r.append(begin)
        run._r.append(instr_el)
        run._r.append(end)
        set_font(run, size=size)

    set_font(p.add_run(prefix), size=size)
    field(' PAGE ')
    set_font(p.add_run(middle), size=size)
    field(' NUMPAGES ')
    set_font(p.add_run(suffix), size=size)
    return p


def header_block(doc, title, subtitle=None):
    """卷首：主标题宋体加粗 15 磅居中，可选副标题 14 磅。"""
    para(doc, title, size=15, bold=True, align=WD_ALIGN_PARAGRAPH.CENTER, after=6)
    if subtitle:
        para(doc, subtitle, size=14, bold=True, align=WD_ALIGN_PARAGRAPH.CENTER, after=6)


def section_header(doc, title, note='', before=12, after=6, size=SIZE):
    """大题标题 + 题型说明：标题加粗，说明常规，同一段。"""
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(before)
    p.paragraph_format.space_after = Pt(after)
    p.paragraph_format.line_spacing = 1.25
    p.paragraph_format.keep_with_next = True
    set_font(p.add_run(title), size=size, bold=True)
    if note:
        set_font(p.add_run(note), size=size)
    return p


def numbered(doc, no, stem, sep='．', hang=0.74, formula=None, **kw):
    """题号 + 题干，悬挂缩进让续行对齐；题干可含 $...$ 公式。"""
    kw.setdefault('after', 4)
    kw.setdefault('indent', hang)
    kw.setdefault('hang', hang)
    return para_math(doc, '%s%s%s' % (no, sep, stem), formula=formula, **kw)


def has_math(text):
    return '$' in str(text or '')


def blank(doc, size=6, after=0):
    return para(doc, '', size=size, after=after)


# ---------------------------------------------------------------- 选项与答题区

def add_math_choices(doc, options, columns=2, left_mm=7.4, stem_p=None, size=SIZE, formula=None):
    """选择题选项表（A．B．C．D．），选项可为纯文本或含 $...$ 公式；按内容选 1/2/4 列。"""
    rows = -(-len(options) // columns)
    width = available_width_mm(doc.sections[-1]) - left_mm
    table = _table(doc, rows, columns, width, left_mm, padding_mm=1)
    if stem_p is not None:
        stem_p.paragraph_format.keep_with_next = True
    kit = formula or default_formula()
    for idx, opt in enumerate(options):
        p = table.cell(idx // columns, idx % columns).paragraphs[0]
        p.paragraph_format.left_indent = Mm(6)
        p.paragraph_format.first_line_indent = Mm(-6)
        p.paragraph_format.space_before = Pt(1)
        p.paragraph_format.space_after = Pt(1)
        kit.rich(p, '%s．%s' % ('ABCDEFGH'[idx], opt), font_setter=lambda r: set_font(r, size=size))
    return table


def answer_block(doc, spec_list, formula=None):
    """按 answer_spaces 记录追加答题区，返回每条记录的实际配置（宽度、分配高度），供回填蓝图。"""
    configured = []
    for spec in spec_list or []:
        s = dict(spec)
        area = add_answer_area(doc, s)
        cfg = area['configured']
        s['width_mm'] = round(cfg['width_mm'], 1)
        s['allocated_height_mm'] = round(cfg.get('allocated_height_mm') or cfg.get('height_mm')
                                         or cfg['writing_lines'] * cfg['row_height_mm'], 1)
        configured.append(s)
    if not spec_list:
        blank(doc)
    return configured


def keep_component_tables_together(doc):
    """答题区/选项表的行之间保持同页（末行除外），避免一小片作答区孤零零留在页末。"""
    for table in doc.tables:
        try:
            name = table.style.name if table.style is not None else ''
        except Exception:
            name = ''
        if name != 'ExamPaperWordPlainComponent':
            continue
        rows = list(table.rows)
        for row in rows[:-1]:
            for cell in row.cells:
                for p in cell.paragraphs:
                    p.paragraph_format.keep_with_next = True


# ---------------------------------------------------------------- LaTeX → OMML

def find_xsl():
    """找 Office 自带的 MML2OMML.XSL；可用环境变量 EXAM_PREPARE_MML2OMML 直接指定。找不到返回 None。"""
    env = os.environ.get('EXAM_PREPARE_MML2OMML')
    cands = [env] if env else []
    for var in ('ProgramFiles', 'ProgramFiles(x86)', 'ProgramW6432'):
        root = os.environ.get(var)
        if root:
            for pattern in ('Microsoft Office/root/Office*/MML2OMML.XSL', 'Microsoft Office/Office*/MML2OMML.XSL'):
                cands.extend(glob.glob(os.path.join(root, *pattern.split('/'))))
    cands += ['/Applications/Microsoft Word.app/Contents/Resources/MML2OMML.XSL',
              '/opt/microsoft/office/root/Office16/MML2OMML.XSL']
    for cand in cands:
        if cand and os.path.isfile(cand):
            return cand
    return None


def find_pandoc():
    exe = shutil.which('pandoc')
    return exe or None


def pick_engine(prefer=None):
    """可用的公式引擎：'xsl' / 'pandoc' / None。prefer 指定时只用它。"""
    order = [prefer] if prefer else ['xsl', 'pandoc']
    for engine in order:
        if engine == 'xsl' and find_xsl():
            return 'xsl'
        if engine == 'pandoc' and find_pandoc():
            return 'pandoc'
    return None


_XSLT = []  # 编译好的 XSLT（全局只编译一次）
_DEFAULT = []  # 默认的 Formula 单例


def default_formula():
    if not _DEFAULT:
        _DEFAULT.append(Formula())
    return _DEFAULT[0]


class Formula(object):
    """LaTeX -> OMML。engine 缺省自动选择；两套都不可用时 omml() 报错并给出降级说明。"""

    def __init__(self, engine=None):
        self.engine = pick_engine(engine)

    def available(self):
        return self.engine is not None

    def _xsl(self):
        if not _XSLT:
            ensure('latex2mathml.converter')
            ET = ensure('lxml.etree')
            _XSLT.append(ET.XSLT(ET.parse(find_xsl())))
        return _XSLT[0]

    def _via_xsl(self, latex):
        from latex2mathml.converter import convert as to_mathml
        root = self._xsl()(ET_fromstring(to_mathml(latex).encode('utf-8'))).getroot()
        if root.tag == '{%s}oMathPara' % M:
            root = root[0]
        return root

    def _via_pandoc(self, latex):
        import lxml.etree as ET
        folder = tempfile.mkdtemp(prefix='ep_formula_')
        try:
            src, dst = os.path.join(folder, 'f.md'), os.path.join(folder, 'f.docx')
            with open(src, 'w', encoding='utf-8') as f:
                f.write('$%s$\n' % latex)
            rc, out, err = run([find_pandoc(), '-f', 'markdown', '-t', 'docx', '-o', dst, src], cwd=folder, timeout=120)
            if rc or not os.path.isfile(dst):
                raise ValueError('pandoc 转换失败：%s' % (err or out).strip()[:160])
            with zipfile.ZipFile(dst) as z:
                root = ET.fromstring(z.read('word/document.xml'))
            for el in root.iter('{%s}oMath' % M):
                return el
            raise ValueError('pandoc 没有生成公式（LaTeX 是否写对：%s）' % latex[:40])
        finally:
            shutil.rmtree(folder, ignore_errors=True)

    def omml(self, latex):
        """一段 LaTeX -> m:oMath 元素（lxml）。"""
        latex = latex.strip()
        if not latex:
            raise ValueError('空公式')
        if self.engine == 'xsl':
            return self._via_xsl(latex)
        if self.engine == 'pandoc':
            return self._via_pandoc(latex)
        raise SystemExit('[paper_kit] 没有可用的公式引擎：需要 MS Office（MML2OMML.XSL）或 pandoc。'
                         '两者都没有时公式改用图片渲染并在交付时说明（见 word-layout.md「LaTeX 与 Word 公式」）。')

    def _cases_omml(self, body):
        """latex2mathml 不支持 cases：手工构造 m:d（左花括号）+ m:eqArr，行分隔符 \\\\。"""
        import lxml.etree as ET
        omath = ET.Element('{%s}oMath' % M)
        d = ET.SubElement(omath, '{%s}d' % M)
        dpr = ET.SubElement(d, '{%s}dPr' % M)
        ET.SubElement(dpr, '{%s}begChr' % M).set('{%s}val' % M, '{')
        ET.SubElement(dpr, '{%s}endChr' % M).set('{%s}val' % M, '')
        eq = ET.SubElement(ET.SubElement(d, '{%s}e' % M), '{%s}eqArr' % M)
        for row in body.split('\\\\'):
            if not row.strip():
                continue
            cell = ET.SubElement(eq, '{%s}e' % M)
            for child in list(self._via_xsl(row.replace('&', '\\quad ').strip())):
                cell.append(child)
        return omath

    def rich(self, par, text, font_setter=None):
        """把含 $...$ 行内公式的文本写入段落：普通文字为 run，公式为 OMML。返回该段落。"""
        for i, part in enumerate(str(text).split('$')):
            if i % 2 == 0:
                if part:
                    run = par.add_run(part)
                    if font_setter:
                        font_setter(run)
                continue
            if self.engine == 'xsl':
                match = CASES_RE.search(part)
                if match:
                    pre, post = part[:match.start()], part[match.end():]
                    if pre.strip():
                        par._p.append(self._via_xsl(pre))
                    par._p.append(self._cases_omml(match.group(1)))
                    if post.strip():
                        par._p.append(self._via_xsl(post))
                    continue
            par._p.append(self.omml(part))
        return par


def formula_status():
    """doctor 用：返回 {engine, xsl, pandoc, detail}。"""
    xsl, pandoc = find_xsl(), find_pandoc()
    engine = pick_engine()
    detail = '无（数理卷公式需降级为图片并说明）'
    if engine == 'xsl':
        detail = 'Office XSL：%s' % xsl
    elif engine == 'pandoc':
        detail = 'pandoc：%s（无 MS Office，cases 等环境由 pandoc 处理）' % pandoc
    return {'engine': engine, 'xsl': xsl, 'pandoc': pandoc, 'detail': detail}


def save(doc, path):
    parent = os.path.dirname(os.path.abspath(path))
    if parent:
        os.makedirs(parent, exist_ok=True)
    doc.save(path)
    return os.path.abspath(path)
