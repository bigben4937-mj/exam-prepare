# -*- coding: utf-8 -*-
"""运行前自检（doctor）：用随包夹具把每个子技能真实跑一遍并核对结果，再印出分工与结论。

检查项（全部在临时目录里做，结束后删除，不碰用户文件）：
  A 课件→考点   powerfocus_example    全文提取（.pptx）/ 母版噪声过滤（.ppt 用真实样本另测）/ mm_engine 导图渲染
  B 考点→试卷   exam-paper-word-edit  蓝图 final / 作答空间 final / Word 组件 / 公式 OMML
  C 试卷→阅卷   paper-marker          抽卷 / 红色回写与批注 / PDF 与 PNG 渲染
  链路          exam-prepare          digest 骨架 / 补丁 / 题↔考点导出 / 考点清单 / 失分聚合 / 下轮重点 / 状态 / 交付 / 薄弱导图
状态：OK 通过 · DEGRADED 可用但降级 · FAIL 不可用（附修复指令）。
"""
import copy
import importlib
import json
import os
import re
import shutil
import sys
import tempfile
import time

import ep_chain
import ep_kp
from ep_core import FIXTURES, ROOT, SCRIPTS, VENDOR, VERSION, WHEELS, pillow_python, read_json, run, sub_script, use_vendor, write_json

DECK_NAME = '示例_数制与编码_教学课件.pptx'
STEM = '示例_数制与编码_教学课件'
DIVISION = ('A 精读课件全文并提炼考点（★ 分级只照抄课件），记下课件页码，不命题 → B 命题、排版、出考点清单，不判分 → '
            'C 判分与红色回写，不写学习建议 → D 用 C 的失分聚合和 A 的课件页写督学建议')
PIP_SPEC = {'lxml.etree': 'lxml', 'docx': 'python-docx', 'openpyxl': 'openpyxl', 'latex2mathml.converter': 'latex2mathml',
            'PIL.Image': 'pillow', 'win32com.client': 'pywin32'}
LABEL = {'lxml.etree': 'lxml', 'docx': 'python-docx', 'openpyxl': 'openpyxl', 'latex2mathml.converter': 'latex2mathml',
         'PIL.Image': 'pillow', 'win32com.client': 'pywin32'}
GROUPS = (('A', '课件→考点', 'powerfocus_example'), ('B', '考点→试卷', 'exam-paper-word-edit'),
          ('C', '试卷→阅卷', 'paper-marker'), ('链路', '全链路衔接', 'exam-prepare'))


def check(group, name, status, detail='', hint=''):
    return {'group': group, 'name': name, 'status': status, 'detail': detail, 'hint': hint}


def last_line(text, n=140):
    lines = [l for l in (text or '').strip().splitlines() if l.strip()]
    return lines[-1][:n] if lines else ''


class Report(object):
    def __init__(self):
        self.lines = []   # 检查项
        self.deps = {}    # 模块 -> 探测结果
        self.env = {}
        self.fix_notes = []
        self.seconds = 0.0


# ---------------------------------------------------------------- 依赖探测

DIST_NAME = {'lxml.etree': 'lxml', 'docx': 'python-docx', 'openpyxl': 'openpyxl', 'latex2mathml.converter': 'latex2mathml',
             'PIL.Image': 'pillow', 'win32com.client': 'pywin32'}
REQUIRED = ('lxml.etree', 'docx', 'openpyxl')  # 三个子技能都离不开的；其余按用途降级


def probe(module):
    use_vendor()
    try:
        importlib.import_module(module)
    except Exception as error:
        if module == 'win32com.client' and _win32com_in_fresh_process():
            return {'ok': True, 'where': '系统', 'version': _version(module)}  # pywin32 靠启动时的 .pth 注册 DLL 路径
        return {'ok': False, 'where': '', 'version': '', 'error': '%s: %s' % (type(error).__name__, str(error)[:90])}
    file = getattr(sys.modules[module], '__file__', '') or ''
    where = 'vendor' if file and os.path.abspath(file).startswith(os.path.abspath(VENDOR) + os.sep) else '系统'
    version = _version(module)
    if module == 'docx':
        from docx.document import Document as DocClass  # docx.Document 是工厂函数，批注 API 在文档对象上
        if not hasattr(DocClass, 'add_comment'):
            return {'ok': False, 'where': where, 'version': version,
                    'error': 'python-docx %s 过旧：批注 API 需 ≥1.2.0' % version}
    return {'ok': True, 'where': where, 'version': version}


def _version(module):
    try:
        return importlib.metadata.version(DIST_NAME[module])
    except Exception:
        mod = sys.modules.get(module)
        return str(getattr(mod, '__version__', '') or '') if mod else ''


def _win32com_in_fresh_process():
    rc, _out, _err = run([sys.executable, '-c', 'import win32com.client, win32api'], timeout=60)
    return rc == 0


def try_fix(report):
    """缺的依赖先从随包 wheels/ 离线装；装不上的留给人（需联网 pip）。"""
    for name, res in list(report.deps.items()):
        if res['ok']:
            continue
        spec = PIP_SPEC[name]
        rc, out, err = run([sys.executable, '-m', 'pip', 'install', '--no-index', '--find-links', WHEELS, '--quiet',
                            '--disable-pip-version-check', spec], timeout=600)
        if rc == 0:
            report.fix_notes.append('%s 已从随包 wheels/ 离线安装' % spec)
        else:
            report.fix_notes.append('%s 未能离线安装（wheels/ 里没有适配本机 Python %d.%d 与平台的包）：需联网执行  pip install %s'
                                    % (spec, sys.version_info[0], sys.version_info[1], spec))
    importlib.invalidate_caches()
    report.deps = {name: probe(name) for name in PIP_SPEC}


def dep_line(report):
    parts = []
    for name, res in report.deps.items():
        if res['ok']:
            parts.append('%s %s(%s)' % (LABEL[name], res['version'] or '?', res['where']))
        elif name in REQUIRED:
            parts.append('%s 缺' % LABEL[name])
        else:
            parts.append('%s 未装(可选)' % LABEL[name])
    return ' · '.join(parts)


def dep_hint(report):
    """只在必需依赖缺失且确有检查失败时给修复指令；可选依赖的降级写在各自检查项里。"""
    missing = [n for n in REQUIRED if n in report.deps and not report.deps[n]['ok']]
    if not missing:
        return ''
    return '缺 %s：运行  python "%s" doctor --fix  （用随包 wheels/ 离线安装）；仍不行再  pip install %s' % (
        '、'.join(LABEL[n] for n in missing), os.path.join(SCRIPTS, 'exam_prepare.py').replace('\\', '/'),
        ' '.join(PIP_SPEC[n] for n in missing))


# ---------------------------------------------------------------- A：powerfocus_example

def smoke_read_stage(tmp, quick):
    out = []
    src = os.path.join(FIXTURES, 'courseware')
    work = os.path.join(tmp, 'a')
    cw = os.path.join(work, 'courseware')
    os.makedirs(cw)
    for name in os.listdir(src):
        shutil.copy(os.path.join(src, name), cw)
    deck = os.path.join(cw, DECK_NAME)
    py, me = sys.executable, os.path.join(SCRIPTS, 'exam_prepare.py')
    expected = read_json(os.path.join(FIXTURES, 'expected.json'))

    rc, stdout, err = run([py, '-B', me, 'deck', '--work', work, '--deck', deck], cwd=work, timeout=300)
    txt = os.path.join(cw, STEM + '.txt')
    ok, detail = False, last_line(err or stdout)
    if os.path.isfile(txt):
        with open(txt, encoding='utf-8') as f:
            content = f.read()
        m = re.search(r'TOTAL_SLIDES=(\d+)', content)
        ok = (rc == 0 and m is not None and int(m.group(1)) == expected['deck']['pages']
              and ('===== SLIDE %d =====' % expected['deck']['pages']) in content)
        if ok:
            detail = 'TOTAL_SLIDES=%s，逐页 SLIDE 标记齐全，已落盘' % m.group(1)
    out.append(check('A', '全文提取（deck）', 'ok' if ok else 'fail', detail))
    if quick:
        return out, cw

    py2 = pillow_python()
    if py2 is None:
        out.append(check('A', '知识导图渲染（mm_engine）', 'degraded',
                         '本机没有 Pillow：课件知识导图与薄弱考点导图画不了，只交付考点摘要并说明',
                         'pip install pillow，或用自带 Pillow 的解释器（如 zcode-python）'))
        return out, cw
    spec = {'key': 'render_test', 'title': '渲染自检', 'subtitle': 'mm_engine 管线（双侧树 + 贝塞尔连线 + 超采样）',
            'root': '自检',
            'legend': '★ / 玫红 = 薄弱 ｜ 灰蓝 = 已掌握',
            'out': os.path.join(work, 'render-test.png'),
            'left': [['已掌握考点', 'g', [['例：得分率 100%（7/7）', []]]]],
            'right': [['★ 薄弱考点', 'e', [['例：得分率 30%（1.8/6）', []]]]]}
    spec_path = write_json(os.path.join(work, 'render-test.spec.json'), spec)
    rc, stdout, err = run([py2, '-B', os.path.join(SCRIPTS, 'render_map.py'), spec_path], timeout=300)
    if rc == 0 and os.path.isfile(spec['out']):
        out.append(check('A', '知识导图渲染（mm_engine）', 'ok',
                         'PNG 已生成（%s）' % ('本解释器' if py2 == py else os.path.basename(py2))))
    else:
        out.append(check('A', '知识导图渲染（mm_engine）', 'fail', last_line(err or stdout),
                         'Pillow 在 %s 里可用但渲染失败：查中文字体（微软雅黑 msyh.ttc）是否存在' % os.path.basename(py2)))
    return out, cw


# ---------------------------------------------------------------- B：exam-paper-word-edit

def formula_engines(kit):
    results = []
    for engine in ('xsl', 'pandoc'):
        formula = kit.Formula(engine)
        if not formula.available():
            continue
        try:
            ok = formula.omml(r'\frac{a}{b}').tag == '{%s}oMath' % kit.M
            if ok and engine == 'xsl':  # cases 走手工 OMML：外壳一个 m:e + 两行各一个 m:e
                ok = len(formula._cases_omml('x, & x>0 \\\\ 0, & x\\le 0').findall('.//{%s}e' % kit.M)) == 3
            results.append((engine, ok))
        except SystemExit:
            results.append((engine, False))
        except Exception:
            results.append((engine, False))
    return results


def smoke_paper(tmp):
    out = []
    work = os.path.join(tmp, 'b')
    os.makedirs(work)
    py = sys.executable
    bp = os.path.join(FIXTURES, 'chain', 'blueprint.json')
    for script, label in (('check_blueprint.py', '蓝图分值核对'), ('answer_space.py', '作答空间核对')):
        rc, stdout, err = run([py, '-B', sub_script('exam-paper-word-edit', script), bp, '--stage', 'final',
                               '--report', os.path.join(work, script + '.json')], cwd=work)
        ok = rc == 0 and '"ok": true' in stdout
        out.append(check('B', label, 'ok' if ok else 'fail', 'final 通过' if ok else last_line(err or stdout)))
    try:
        import paper_kit as kit
        doc = kit.setup_doc()
        kit.add_footer(doc)
        kit.header_block(doc, '自检卷')
        kit.section_header(doc, '一、选择题', '（每小题 3 分）')
        stem = kit.numbered(doc, 1, '自检题干 $x^2+1$：')
        kit.add_math_choices(doc, ['$1$', '$2$', '$3$', '$4$'], columns=2, stem_p=stem)
        kit.answer_block(doc, [{'id': '1', 'mode': 'blank', 'basis': '自检', 'estimated_lines': 3, 'line_height_mm': 10}])
        path = kit.save(doc, os.path.join(work, '自检卷.docx'))
        from docx import Document
        tables = len(Document(path).tables)
        out.append(check('B', 'Word 组件（选项表/答题区）', 'ok' if tables >= 2 else 'fail',
                         '%d 张表，存盘后可重开' % tables if tables >= 2 else '只生成 %d 张表' % tables))
        engines = formula_engines(kit)
        names = {'xsl': 'Office XSL', 'pandoc': 'pandoc'}
        good = [engine for engine, ok in engines if ok]
        if good:
            out.append(check('B', '公式 OMML（可编辑 Word 公式）', 'ok', ' + '.join(names[e] for e in good)))
        else:
            out.append(check('B', '公式 OMML（可编辑 Word 公式）', 'degraded',
                             '没有可用引擎：数理卷的公式须改为图片渲染，并在交付时说明',
                             '需要 MS Office（自带 MML2OMML.XSL）或 pandoc 之一；缺 latex2mathml 时先 doctor --fix'))
    except SystemExit as error:
        out.append(check('B', 'Word 组件（选项表/答题区）', 'fail', str(error)[:140]))
        out.append(check('B', '公式 OMML（可编辑 Word 公式）', 'fail', 'Word 组件不可用，公式同样不可用'))
    except Exception as error:
        out.append(check('B', 'Word 组件（选项表/答题区）', 'fail', '%s: %s' % (type(error).__name__, str(error)[:110])))
        out.append(check('B', '公式 OMML（可编辑 Word 公式）', 'fail', 'Word 组件不可用，公式同样不可用'))
    return out


# ---------------------------------------------------------------- C：paper-marker

def smoke_marker(tmp, quick):
    out = []
    work = os.path.join(tmp, 'c')
    os.makedirs(work)
    py = sys.executable
    src = os.path.join(FIXTURES, 'chain')
    student, marking = os.path.join(work, '示例学生卷.docx'), os.path.join(work, 'marking.json')
    for name in ('示例学生卷.docx', 'marking.json'):
        shutil.copy(os.path.join(src, name), work)
    expected = read_json(os.path.join(FIXTURES, 'expected.json'))

    rc, stdout, err = run([py, '-B', sub_script('paper-marker', 'extract_doc.py'), student,
                           '--out', os.path.join(work, 'extract.json')], cwd=work)
    try:
        with open(os.path.join(work, 'extract.json'), encoding='utf-8') as f:
            n_q = len(json.load(f)['questions'])
    except (OSError, ValueError, KeyError):
        n_q = -1
    ok = rc == 0 and n_q >= expected['extract']['questions_at_least']
    out.append(check('C', '抽卷与题号索引', 'ok' if ok else 'fail', '%d 个题号' % n_q if ok else last_line(err or stdout)))

    marked = os.path.join(work, '示例学生卷-批改.docx')
    rc, stdout, err = run([py, '-B', sub_script('paper-marker', 'mark_paper.py'), '--paper', student, '--plan', marking,
                           '--out', marked], cwd=work)
    try:
        res = json.loads(stdout)
    except ValueError:
        res = {'ok': False, 'error': last_line(err or stdout)}
    exp = expected['marking']
    problems = [] if res.get('ok') else [str(res.get('error'))[:140]]
    if res.get('annotated') != exp['annotated']:
        problems.append('标注题数 annotated=%s（应为 %s）' % (res.get('annotated'), exp['annotated']))
    if res.get('comments') != exp['comments']:
        problems.append('批注数 comments=%s（应为 %s）' % (res.get('comments'), exp['comments']))
    if len(res.get('warnings') or []) != exp['warnings']:
        problems.append('定位告警 warnings=%s（应为空）' % json.dumps(res.get('warnings'), ensure_ascii=False)[:160])
    try:
        from docx import Document
        n_comments = len(Document(marked).comments)
        if n_comments != exp['comments']:
            problems.append('重新打开后批注 %d 条（应为 %d）' % (n_comments, exp['comments']))
    except Exception as error:
        problems.append('重新打开批改卷失败：%s' % str(error)[:90])
    out.append(check('C', '红色回写与 Word 批注', 'ok' if not problems else 'fail',
                     '得分徽标 %s 题 · 批注 %s 条 · 重新打开核对无误' % (res.get('annotated'), res.get('comments'))
                     if not problems else '；'.join(problems[:2])))

    if quick:
        return out
    try:
        import docx_render
        result = docx_render.render(marked, os.path.join(work, 'preview'), dpi=60)
    except Exception as error:
        result = {'ok': False, 'notes': ['%s: %s' % (type(error).__name__, str(error)[:100])], 'pngs': []}
    if result['ok'] and result['pngs']:
        out.append(check('C', 'PDF 与逐页 PNG 渲染', 'ok', '%s · %d 页' % (result['engine'], result['pages'])))
    elif result['ok']:
        out.append(check('C', 'PDF 与逐页 PNG 渲染', 'degraded', 'PDF 已出（%s），但没有转图工具：直接看 PDF 核验' % result['engine']))
    else:
        out.append(check('C', 'PDF 与逐页 PNG 渲染', 'degraded', '；'.join(result['notes'])[:170],
                         '页面核验需要 Word（Windows）或 LibreOffice；都没有时保留 DOCX，交付时如实说明"未完成页面核验"'))
    return out


# ---------------------------------------------------------------- 链路：exam-prepare

def smoke_chain(tmp, quick, courseware):
    out = []
    py = sys.executable
    me = os.path.join(SCRIPTS, 'exam_prepare.py')
    expected = read_json(os.path.join(FIXTURES, 'expected.json'))
    chain_fix = os.path.join(FIXTURES, 'chain')

    # 1 骨架：A 段产物（全文 txt + 考点摘要 digest）→ 考点台账，考点自动带上 K 号与课件页
    work = os.path.join(tmp, 'skeleton')
    shutil.copytree(courseware, work)
    rc, stdout, err = run([py, '-B', me, 'kp', 'skeleton', '--work', work], cwd=work)
    exp = expected['skeleton']
    try:
        with open(os.path.join(work, 'kp.json'), encoding='utf-8') as f:
            sk = json.load(f)
        got = {'decks': len(sk['decks']), 'sections': len(sk['sections']), 'points': len(sk['points']),
               'draft': sum(1 for p in sk['points'] if p.get('status') == 'draft')}
        ok = (rc == 0 and got == exp and sk['decks'][0].get('pages') == expected['deck']['pages']
              and any(p.get('pages') == [5] for p in sk['points']))
    except (OSError, ValueError, KeyError, IndexError):
        got, ok = {}, False
    out.append(check('链路', '考点台账骨架（digest → K 号 + 课件页）', 'ok' if ok else 'fail',
                     '%d 个考点，页码取自 [pN]' % got.get('points', 0) if ok
                     else '得到 %s，应为 %s；%s' % (json.dumps(got, ensure_ascii=False), json.dumps(exp, ensure_ascii=False),
                                                 last_line(err or stdout))))

    # 2 补丁：板块改名/新增、改层级、改名、合并、删除、新增、确认
    try:
        kp = copy.deepcopy(sk)
        ep_kp.apply_patch(kp, {
            'sections': [{'id': 'S1', 'name': '数制与编码'}, {'name': '计算机系统'}],
            'set': [{'id': 'K01', 'name': '基数与位权'}, {'id': 'K03', 'level': '高频', 'evidence': '学习目标页列为掌握'},
                    {'id': 'K04', 'section': 'S2'}, {'id': 'K05', 'section': 'S2'}],
            'merge': [{'id': 'K02', 'into': 'K01'}], 'remove': ['K06'],
            'add': [{'name': '计算机五大部件', 'section': 'S2', 'deck': 'D1', 'pages': [8, 9], 'level': '重点',
                     'evidence': 'p8 正文与 p9 小结'}],
            'confirm_all': True})
        rep = ep_kp.validate_kp(kp)
        by_id = {p['id']: p for p in kp['points']}
        ok = (not rep['errors'] and rep['draft'] == 0 and len(kp['points']) == exp['points'] - 1
              and by_id['K01']['name'] == '基数与位权' and by_id['K01']['pages'] == [5]
              and by_id['K03']['level'] == '高频' and by_id['K04']['section'] == 'S2'
              and by_id['K02']['name'] == '计算机五大部件' and by_id['K02']['pages'] == [8, 9])
        out.append(check('链路', '台账补丁（kp apply）', 'ok' if ok else 'fail',
                         '改名/层级/合并/增删/确认全部生效' if ok else '；'.join(rep['errors'][:3]) or '结果与预期不符'))
    except Exception as error:
        out.append(check('链路', '台账补丁（kp apply）', 'fail', '%s: %s' % (type(error).__name__, str(error)[:110])))

    # 3 B→C：题号↔考点导出（含口径核对）与考点清单
    work = os.path.join(tmp, 'chain')
    os.makedirs(work)
    for name in os.listdir(chain_fix):
        shutil.copy(os.path.join(chain_fix, name), work)
    kp = read_json(os.path.join(work, 'kp.json'))
    blueprint = read_json(os.path.join(work, 'blueprint.json'))
    paper = ep_kp.build_paper_kp(blueprint, kp)
    pairs = sum(len(q['kp']) for q in paper['questions'])
    exp = expected['export']
    bad = ep_kp.build_paper_kp(dict(blueprint, allowed_topics=['数制与编码', '不存在的板块']), kp)
    ok = (not paper['errors'] and pairs == exp['main_pairs'] and len(paper['untouched']) == exp['untouched']
          and bool(bad['errors']))
    why = paper['errors'][:2] or ['题-考点对 %d（应为 %d）、未考 %d（应为 %d）、错误板块名检出 %s'
                                 % (pairs, exp['main_pairs'], len(paper['untouched']), exp['untouched'], bool(bad['errors']))]
    out.append(check('链路', '题↔考点导出与口径核对', 'ok' if ok else 'fail',
                     '%d 对 · 未考 %d · 能检出错误板块名' % (pairs, len(paper['untouched'])) if ok else '；'.join(why)))
    write_json(os.path.join(work, 'paper_kp.json'), paper)
    try:
        xlsx = os.path.join(work, '考点清单.xlsx')
        rows = ep_kp.write_xlsx(xlsx, paper, kp)
        errors = ep_kp.verify_xlsx(xlsx, paper)
        ok = rows == expected['xlsx']['rows'] and not errors
        out.append(check('链路', '考点清单.xlsx', 'ok' if ok else 'fail',
                         '%d 行 · 分值合计 %s 分 · 存盘后重开核对' % (rows, ep_kp.fmt(paper['total_marks'])) if ok
                         else '；'.join(errors) or '行数 %d' % rows))
    except SystemExit as error:
        out.append(check('链路', '考点清单.xlsx', 'fail', str(error)[:150]))
    except Exception as error:
        out.append(check('链路', '考点清单.xlsx', 'fail', '%s: %s' % (type(error).__name__, str(error)[:110])))

    # 4 C→D：逐考点失分聚合与下轮重点
    stats = ep_kp.compute_stats([(os.path.join(work, 'marking.json'), read_json(os.path.join(work, 'marking.json')))], paper, kp)
    exp = expected['stats']
    rates = {r['id']: r['rate'] for r in stats['kp']}
    weak = [r['id'] for r in stats['kp'] if r['status'] == 'weak']
    ok = (not stats['errors'] and stats['papers'][0]['total_score'] == exp['total_score']
          and all(abs(rates.get(k, -1) - v) < 0.006 for k, v in exp['rate'].items())
          and weak == exp['weak'] and len(stats['untouched']) == exp['untouched'])
    out.append(check('链路', '逐考点失分聚合', 'ok' if ok else 'fail',
                     '总分 %s · 薄弱 %s · 未考 %d' % (ep_kp.fmt(stats['papers'][0]['total_score']), '、'.join(weak), len(stats['untouched']))
                     if ok else '得分率 %s；薄弱 %s；%s' % (json.dumps(rates), weak, '；'.join(stats['errors'][:2]))))
    try:
        focus = ep_kp.next_focus(stats)
        n_weak = sum(1 for r in focus['points'] if r['status'] == 'weak')
        out.append(check('链路', '下轮命题重点', 'ok' if n_weak == len(exp['weak']) else 'fail',
                         '加强 %d · 本轮未考 %d' % (n_weak, len(focus['untouched']))))
    except Exception as error:
        out.append(check('链路', '下轮命题重点', 'fail', '%s: %s' % (type(error).__name__, str(error)[:110])))

    # 5 状态与交付：成品补齐后四段应全部判为完成；deliver 在新目录建交付文件夹
    try:
        stats_path = write_json(os.path.join(work, 'kp_stats.json'), stats)
        for name in ('试题卷.docx', '答案与评分标准.docx', '考点清单.xlsx', '示例学生卷-批改.docx', '批改报告.md', '督学建议.md'):
            open(os.path.join(work, name), 'a').close()
        os.utime(stats_path, None)
        _, rows = ep_chain.status_rows(work)
        states = [r['state'] for r in rows]
        out.append(check('链路', '链路状态核对（status）', 'ok' if states == ['done'] * 4 else 'fail',
                         '四段全部判为完成' if states == ['done'] * 4 else '状态为 %s' % states))
        os.makedirs(os.path.join(tmp, 'source'), exist_ok=True)  # 模拟课件所在的源文件夹
        target, copied, notes = ep_chain.deliver(work, 'paper', os.path.join(tmp, 'source'))
        ok = bool(target) and len(copied) == 3 and os.path.basename(target).startswith('试卷_')
        out.append(check('链路', '成品入交付目录（deliver）', 'ok' if ok else 'fail',
                         os.path.basename(target) if ok else '；'.join(notes) or '复制了 %d 个文件' % len(copied)))
    except Exception as error:
        out.append(check('链路', '链路状态核对（status）', 'fail', '%s: %s' % (type(error).__name__, str(error)[:110])))

    # 6 薄弱考点导图（可选）：失分考点高亮；不需要课件文件本体
    if not quick:
        try:
            rc, stdout, err = run([py, '-B', me, 'kp', 'weakmap', '--work', work, '--outdir', os.path.join(work, 'weakmap')],
                                  cwd=work, timeout=300)
            made = ep_chain.find(os.path.join(work, 'weakmap'), ['*.png'])
            out.append(check('链路', '薄弱考点导图（失分考点高亮）', 'ok' if rc == 0 and made else 'degraded',
                             '%d 张' % len(made) if made else last_line(err or stdout)))
        except Exception as error:
            out.append(check('链路', '薄弱考点导图（失分考点高亮）', 'degraded', '%s: %s' % (type(error).__name__, str(error)[:110])))
    return out


# ---------------------------------------------------------------- 汇总

def run_doctor(quick=False, do_fix=False):
    report = Report()
    report.env = {'python': '%d.%d.%d' % sys.version_info[:3], 'exe': sys.executable, 'os': os.name, 'version': VERSION}
    report.deps = {name: probe(name) for name in PIP_SPEC}
    if do_fix and any(not r['ok'] for r in report.deps.values()):
        try_fix(report)
    started = time.time()
    tmp = tempfile.mkdtemp(prefix='exam_prepare_doctor_')
    checks = []
    try:
        first, courseware = smoke_read_stage(tmp, quick)
        checks += first
        checks += smoke_paper(tmp)
        rc, out, err = run([sys.executable, '-B', os.path.join(ROOT, 'checks', 'check_pair.py')])
        checks.append(check('B', '基础卷与提高卷试组及交付', 'ok' if rc == 0 else 'fail',
                            '两份独立题解与清单，重复题和缺卷能检出' if rc == 0 else (err or out)[-300:]))
        checks += smoke_marker(tmp, quick)
        checks += smoke_chain(tmp, quick, courseware)
    finally:
        shutil.rmtree(tmp, ignore_errors=True)
    report.lines = checks
    report.seconds = time.time() - started
    return report


def verdict(report):
    overall = []
    for key, label, owner in GROUPS:
        items = [c for c in report.lines if c['group'] == key]
        state = 'FAIL' if any(c['status'] == 'fail' for c in items) else 'DEGRADED' if any(c['status'] == 'degraded' for c in items) else 'OK'
        overall.append((key, label, owner, state))
    return overall


def print_report(report, as_json=False):
    fails = [c for c in report.lines if c['status'] == 'fail']
    downs = [c for c in report.lines if c['status'] == 'degraded']
    overall = verdict(report)
    if as_json:
        print(json.dumps({'env': report.env, 'deps': report.deps, 'checks': report.lines, 'overall': overall,
                          'fix': report.fix_notes, 'division': DIVISION, 'seconds': round(report.seconds, 1)},
                         ensure_ascii=False, indent=1))
        return 1 if fails else 0
    env = report.env
    print('exam-prepare 自检 v%s · Python %s · %s' % (env['version'], env['python'], env['exe']))
    for key, label, owner, state in overall:
        good = ' · '.join(c['name'] + ' ✓' for c in report.lines if c['group'] == key and c['status'] == 'ok')
        print('%-4s%s  %-20s %-8s %s' % (key, label, owner, state, good))
        for c in report.lines:
            if c['group'] == key and c['status'] != 'ok':
                print('       [%s] %s：%s' % (c['status'], c['name'], c['detail']))
                if c['status'] == 'fail' and c['hint']:
                    print('           修复：' + c['hint'])
    print('依赖   ' + dep_line(report))
    if fails:
        hint = dep_hint(report)
        for h in ([hint] if hint else []) + list(dict.fromkeys(c['hint'] for c in fails if c['hint'])):
            print('修复   ' + h)
    for note in report.fix_notes:
        print('已处理 ' + note)
    print('分工   ' + DIVISION)
    passed = sum(1 for o in overall if o[3] != 'FAIL')
    if not fails and not downs:
        print('结论   %d/%d 组通过，全链路可用。从用户要的阶段开始（见 SKILL.md）；每段做完运行 status 看下一步。'
              % (passed, len(overall)))
    elif not fails:
        print('结论   %d/%d 组通过，全链路可用；%d 项降级（见上），用到时照实说明，不声称已核验。' % (passed, len(overall), len(downs)))
    else:
        dead = '、'.join(label for _, label, _, state in overall if state == 'FAIL')
        print('结论   %d/%d 组通过。「%s」暂不可用：按上面「修复」处理后重跑 doctor；只做不受影响的阶段，并如实告知用户。'
              % (passed, len(overall), dead))
    print('用时   %.1f 秒（自检在临时目录里做并已清理，未改动任何用户文件）' % report.seconds)
    return 1 if fails else 0
