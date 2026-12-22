"""基础卷、提高卷共用 A 段台账，各自沿用 B 段及后续阅卷的数据格式。"""
import hashlib
import json
import re
import shutil
import tempfile
from collections import Counter
from pathlib import Path
from xml.etree import ElementTree
from zipfile import BadZipFile, ZipFile

import ep_chain
import ep_kp
from ep_core import ensure, load_script, read_json, today, write_json

FORMS = ('基础卷', '提高卷')
PRODUCTS = ('试题卷.docx', '答案与评分标准.docx', '考点清单.xlsx')
CHECK_ERRORS = (OSError, ValueError, TypeError, KeyError, BadZipFile, ElementTree.ParseError)


def prepare(root, ledger):
    for name in FORMS:
        target = root / name
        if target.exists() and any(target.iterdir()):
            if not (target / 'kp.json').is_file() or read_json(target / 'kp.json') != ledger:
                raise ValueError('%s 已有其他内容或台账版本不同，请先核对工作目录' % target)
    for name in FORMS:
        target = root / name
        target.mkdir(exist_ok=True)
        if not (target / 'kp.json').exists():
            shutil.copy2(root / 'kp.json', target / 'kp.json')
    chain_file = root / 'chain.json'
    chain = read_json(chain_file) if chain_file.exists() else {'entry': 'paper', 'exam': root.name}
    if chain.get('paper_mode') != 'pair':
        chain['paper_mode'] = 'pair'
        write_json(chain_file, chain)
    print('分别编写 %s 和 %s 下的 blueprint.json。' % FORMS)


def profile(root, name, ledger, verbose):
    work = root / name
    if read_json(work / 'kp.json') != ledger:
        raise ValueError('%s 的 K 号台账与共享版本不同' % name)
    bp = read_json(work / 'blueprint.json')
    audit = load_script('check_blueprint', 'exam-paper-word-edit').audit(bp, 'final')
    paper = ep_kp.build_paper_kp(bp, ledger)
    if name not in paper['paper_title']:
        raise ValueError('%s 的 meta.paper_title 须包含卷别' % name)
    errors = audit['errors'] + paper['errors']
    if errors:
        raise ValueError('%s：%s' % (name, '；'.join(errors)))
    stems = set()
    levels = Counter()
    types = Counter()
    integrated = []
    for q in bp['questions']:
        stem = ''.join(str(q.get('stem') or '').split())
        if not stem or not isinstance(q.get('solution'), str) or not q['solution'].strip():
            raise ValueError('%s 题 %s 缺题干或解答' % (name, q['id']))
        stems.add(stem)
        types[q['type'], float(q['marks'])] += 1
        points = set()
        for u in q['units']:
            level = u['difficulty']
            if level not in ('易', '中', '难'):
                raise ValueError('双卷预计难度使用 易 / 中 / 难：%s' % level)
            levels[level] += float(u['marks'])
            points.update(k for k, v in u['kp_scores'].items() if float(v) > 0)
            points.update(u.get('kp_aux') or [])
        if len(points) >= 2 and isinstance(q.get('integration'), str) and q['integration'].strip():
            integrated.append(str(q['id']))
    if verbose:
        print('%s：易 %g 分，中 %g 分，难 %g 分；有解题依赖说明的综合题 %s' %
              (name, levels['易'], levels['中'], levels['难'], '、'.join(integrated) or '无'))
    structure = (bp['total_marks'], bp['duration_minutes'], set(bp['allowed_topics']), types)
    return structure, stems, levels, integrated, paper


def check(root, ledger, verbose=True):
    easy, hard = [profile(root, form, ledger, verbose) for form in FORMS]
    if easy[0] != hard[0]:
        raise ValueError('两卷的总分、时长、允许板块或题型分值结构不一致')
    if easy[1] & hard[1]:
        raise ValueError('两卷有重复题干，请检查题目与解法')
    if not (easy[2]['易'] > hard[2]['易'] and hard[2]['难'] > easy[2]['难']):
        raise ValueError('基础卷应有更多易题分值，提高卷应有更多难题分值')
    if not hard[3]:
        raise ValueError('提高卷缺少同时列出多个考点和 integration 解题依赖的题目')
    return easy[4], hard[4]


def version_of(bp):
    # 渲染后补录的实测容量不改变题面、答案或排版。
    snapshot = dict(bp, questions=[
        dict(q, answer_spaces=[{k: v for k, v in s.items() if k != 'observed'}
                               for s in q.get('answer_spaces', [])])
        for q in bp['questions']])
    data = json.dumps(snapshot, sort_keys=True, ensure_ascii=False).encode('utf-8')
    return 'exam-prepare-pair/' + hashlib.sha256(data).hexdigest()


def build(work, form, paper):
    """通用文字与公式卷排版。插图、材料附页或指定模板沿用 B 段专用构建脚本。"""
    import paper_kit as kit
    bp = read_json(work / 'blueprint.json')
    meta = bp.get('meta', {})
    title = meta.get('paper_title') or paper['exam']
    exam, answers = kit.setup_doc(), kit.setup_doc()
    for doc, heading in ((exam, title), (answers, title + ' · 答案与评分标准')):
        doc.core_properties.identifier = version_of(bp)
        kit.add_footer(doc)
        kit.header_block(doc, heading)
        if doc is answers or not meta.get('info_line'):
            kit.para(doc, '满分 %s 分　时间 %s 分钟' % (bp['total_marks'], bp['duration_minutes']))
    kit.para(exam, meta.get('info_line') or '姓名＿＿＿＿　班级＿＿＿＿　学号＿＿＿＿')
    if meta.get('note_line'):
        kit.para(exam, meta['note_line'])
    previous = None
    for q in bp['questions']:
        if q['type'] != previous:
            kit.section_header(exam, q['type'])
            previous = q['type']
        no = q.get('no') or q['id']
        p = kit.numbered(exam, no, '（%s 分）%s' % (q['marks'], q['stem']))
        if q.get('options'):
            kit.add_math_choices(exam, q['options'], columns=q.get('columns', 2), stem_p=p)
        kit.answer_block(exam, q.get('answer_spaces', []))
        kit.section_header(answers, '第 %s 题（%s 分）' % (no, q['marks']))
        if q.get('answer'):
            kit.para_math(answers, str(q['answer']))
        kit.para_math(answers, q['solution'])
        for unit in q['units']:
            for step in unit['rubric']:
                kit.para_math(answers, '%s（%s 分）' % (step['criterion'], step['marks']))
    for doc, name in zip((exam, answers), PRODUCTS):
        kit.keep_component_tables_together(doc)
        kit.save(doc, str(work / name))
    write_json(work / 'paper_kp.json', paper)
    if ep_kp.cmd_xlsx(str(work), ''):
        raise ValueError('%s 考点清单核验失败' % form)


def products(root, form, expected):
    work = root / form
    state = ep_chain.check_b(str(work), {'entry': 'paper'})
    if state['state'] != 'done':
        raise ValueError('%s：%s %s' % (form, state['summary'], '；'.join(state['problems'])))
    actual = read_json(work / 'paper_kp.json')
    if any(actual.get(k) != v for k, v in expected.items() if k != 'generated'):
        raise ValueError('%s 考点映射已过期，请重跑 kp export 和 kp xlsx' % form)
    files = [work / name for name in PRODUCTS]
    errors = ep_kp.verify_xlsx(files[2], expected)
    if errors:
        raise ValueError('；'.join(errors))
    wb = ensure('openpyxl').load_workbook(files[2], read_only=True)
    try:
        if expected['paper_title'] not in str(wb['考点清单']['A1'].value):
            raise ValueError('%s 考点清单的卷别不符' % form)
    finally:
        wb.close()
    current = version_of(read_json(work / 'blueprint.json'))
    for doc in files[:2]:
        with ZipFile(doc) as z:
            body = ElementTree.fromstring(z.read('word/document.xml'))
            tag = ElementTree.fromstring(z.read('docProps/core.xml')).findtext('{*}identifier') or ''
            if tag.startswith('exam-prepare-pair/') and tag != current:
                raise ValueError('%s 与当前蓝图不符，请重新构建并渲染' % doc)
        words = ''.join(body.itertext())
        if form not in words:
            raise ValueError('%s 缺卷别 %s' % (doc, form))
        pdf = work / 'preview' / doc.with_suffix('.pdf').name
        if pdf.is_file():
            if pdf.stat().st_mtime + 1 < doc.stat().st_mtime:
                raise ValueError('%s 早于 Word，请重新渲染' % pdf)
            files.append(pdf)
    return files


def command(action, work, source=None):
    root = Path(work).resolve()
    try:
        ledger = read_json(root / 'kp.json')
        if action == 'prepare':
            prepare(root, ledger)
            return 0
        papers = check(root, ledger)
        if action == 'check':
            return 0
        if action == 'build':
            for form, paper in zip(FORMS, papers):
                build(root / form, form, paper)
            print('已分卷生成 Word、考点映射及清单。请分别渲染，核对题解和实际作答空间。')
            return 0
        groups = [products(root, form, paper) for form, paper in zip(FORMS, papers)]
        chain = read_json(root / 'chain.json') if (root / 'chain.json').exists() else {}
        source = source or chain.get('source')
        if not source or not Path(source).is_dir():
            raise ValueError('请用 --source 指定已有的交付位置')
        title = re.sub(r'[\\/:*?"<>|]', '', str(chain.get('exam') or root.name)).strip()
        prefix = '双卷_%s_%s' % (title, today().replace('-', ''))
        with tempfile.TemporaryDirectory(dir=source) as tmp:
            staged = Path(tmp) / '双卷'
            for form, files in zip(FORMS, groups):
                dest = staged / form
                dest.mkdir(parents=True)
                for file in files:
                    shutil.copy2(file, dest / file.name)
            # Both forms become visible together. Concurrent publishers retry a new suffix.
            while True:
                dest = Path(ep_chain.next_dir(source, prefix))
                try:
                    staged.rename(dest)
                    break
                except OSError:
                    if not dest.is_dir():
                        raise
        print('双卷已交付：%s' % dest)
        return 0
    except CHECK_ERRORS as error:
        print('双卷检查未通过：%s' % error)
        return 1
