# -*- coding: utf-8 -*-
"""全链路状态：init 建工作目录，status 逐段核对交接物并给出下一步，deliver 把成品放进源文件夹的新建目录。

五个阶段与交接物（都在同一个工作目录里）：
  A 课件→考点   courseware/*（全文 txt / digest / 导图） → kp.json（考点台账）
  B 考点→试卷   blueprint.json → 试题卷.docx、答案与评分标准.docx、考点清单.xlsx + paper_kp.json
  C 试卷→阅卷   extract.json、marking.json → <学生>-批改.docx、批改报告.md
  D 阅卷→督学   kp_stats.json → 督学建议.md（+ next_focus.json、薄弱考点导图）
status 只读不写：每段的状态由文件是否存在、是否通过校验推断，不需要 Agent 另外记账。
"""
import os
import re
import shutil
import sys

import ep_kp
from ep_core import JSON_NOTES, VERSION, find, fmt, load_script, now, num, read_json, run, sub_script, today, write_json

CHAIN_SCHEMA = 'exam-prepare/chain@1'
ENTRIES = ('full', 'paper', 'marking')
STATE_ICON = {'done': '✔ 完成', 'doing': '● 进行中', 'issue': '✘ 有问题', 'todo': '○ 未开始', 'skip': '－ 跳过'}
STAGE_META = (('A', '课件→考点', 'powerfocus_example'), ('B', '考点→试卷', 'exam-paper-word-edit'),
              ('C', '试卷→阅卷', 'paper-marker'), ('D', '阅卷→督学', 'exam-prepare'))
HINTS = {
    ('A', 'start'): '运行  deck  提取课件全文（courseware/<课件名>.txt），通读后写考点摘要 courseware/<课件名>.digest.md'
                    '（★ 只照抄课件自己的 教学重点/能力要求/本章小结 分级，每条带 [pN]），需要导图按 powerfocus_example 的 Step 4 渲染',
    ('A', 'skeleton'): '运行  kp skeleton  从考点摘要生成考点台账（kp.json）',
    ('A', 'curate'): '运行  kp show  看一遍，写一个修改补丁用  kp apply  整理板块名/层级、合并删除，直到草稿清零',
    ('B', 'start'): '读 skills/exam-paper-word-edit/SKILL.md：写 blueprint.json（allowed_topics 用 kp.json 的板块名；units 里填 kp_scores / kp_aux）',
    ('B', 'finish'): '继续出题并修正蓝图列出的问题，直到 check_blueprint --stage final 与 answer_space --stage final 都通过',
    ('B', 'build'): '用 scripts/paper_kit.py 写构建脚本生成两卷 → docx_render.py 渲染核验 →  kp export  →  kp xlsx',
    ('C', 'start'): '读 skills/paper-marker/SKILL.md：extract_doc.py 抽卷 → 逐题判分写 marking.json（kp 填 K 号）',
    ('C', 'mark'): '运行 mark_paper.py 回写批注，再用 docx_render.py 渲染核验（红字、批注、得分徽标是否落在学生实际作答处）',
    ('C', 'report'): '运行  kp stats  印出逐题得分表与考点得分率表，据此写批改报告.md（卷面信息、判分说明、错题清单）',
    ('D', 'stats'): '运行  kp stats  做逐考点失分聚合（kp_stats.json）',
    ('D', 'advice'): '按 references/pipeline.md 的 D 段写督学建议.md（薄弱优先、指到课件页、错题重做与练习安排）',
    ('D', 'deliver'): '成品放进源文件夹：运行  deliver paper  与  deliver marking（已交付过会沿用原目录，不重复建）',
}


def chain_path(work):
    return os.path.join(work, 'chain.json')


def cmd_init(work, name, source, entry):
    work = os.path.abspath(work)
    os.makedirs(os.path.join(work, 'courseware'), exist_ok=True)
    path = chain_path(work)
    if os.path.isfile(path):
        print('工作目录已初始化，沿用现有 chain.json（不改）：%s' % path)
        return 0
    chain = {'schema': CHAIN_SCHEMA, 'exam': name or os.path.basename(work), 'entry': entry,
             'source': os.path.abspath(source) if source else '', 'created': now(), 'skill_version': VERSION,
             'deliveries': {}}
    write_json(path, chain)
    print('工作目录已就绪：%s' % work)
    print('  考试：%s · 入口：%s · 源文件夹：%s' % (chain['exam'], entry, chain['source'] or '（未指定，交付时用 --source 指定）'))
    print('  courseware/  放 A 段的课件全文（<课件名>.txt）、考点摘要（<课件名>.digest.md）、思维导图 PNG')
    print('  根目录       放 kp.json、blueprint.json、两份 docx、考点清单.xlsx、marking.json、批改卷、报告与督学建议')
    print('下一步：' + (HINTS[('A', 'start')] if entry != 'marking' else HINTS[('C', 'start')]))
    return 0


# ---------------------------------------------------------------- deliver

def next_dir(parent, base):
    """<parent>/<base>，已存在则追加 -2、-3；只返回一个尚不存在的路径，不创建、不覆盖。"""
    cand, n = os.path.join(parent, base), 2
    while os.path.exists(cand):
        cand = os.path.join(parent, '%s-%d' % (base, n))
        n += 1
    return cand


def deliver(work, kind, source=None):
    """把成品复制到源文件夹下新建的交付目录。返回 (目录或 None, [文件], [说明])。"""
    chain = read_json(chain_path(work)) if os.path.isfile(chain_path(work)) else {}
    source = os.path.abspath(source or chain.get('source') or '')
    notes = []
    if not source or not os.path.isdir(source):
        return None, [], ['找不到源文件夹（课件或试卷所在目录）：运行时加 --source <文件夹>，或先 kp/init 时指定']
    patterns = {'paper': ['*试题卷*.docx', '*答案*评分标准*.docx', '答案与评分标准*.docx', '*答案与评分标准*.docx',
                          '考点清单*.xlsx'],
                'marking': ['*批改*.docx', '*批改报告*.md', '*督学建议*.md', 'weakmap/*.png']}[kind]
    files = find(work, patterns)
    if kind == 'paper':
        for docx in list(files):
            pdf = os.path.join(work, 'preview', os.path.splitext(os.path.basename(docx))[0] + '.pdf')
            if os.path.isfile(pdf) and pdf not in files:
                files.append(pdf)
        if not find(work, ['*试题卷*.docx']):
            return None, [], ['工作目录里没有试题卷 docx（命名含"试题卷"）']
        if not find(work, ['*答案*.docx']):
            return None, [], ['工作目录里没有答案卷 docx（命名含"答案"与"评分标准"）']
    else:
        if not find(work, ['*批改*.docx']):
            return None, [], ['工作目录里没有批改后的试卷 docx（命名含"批改"）']
        if not find(work, ['*批改报告*.md']):
            return None, [], ['工作目录里没有批改报告.md']
    title = re.sub(r'[\\/:*?"<>|]', '', str(chain.get('exam') or os.path.basename(work))).strip() or '考试'
    prefix = '试卷' if kind == 'paper' else '批改'
    done = (chain.get('deliveries') or {}).get(kind)
    if done and os.path.isdir(done):
        target, notes = done, ['沿用已建好的交付目录（不重复新建）：%s' % done]
    else:
        target = next_dir(source, '%s_%s_%s' % (prefix, title, today().replace('-', '')))
    os.makedirs(target, exist_ok=True)
    copied = []
    for src in files:
        dst = os.path.join(target, os.path.basename(src))
        if os.path.abspath(src) == os.path.abspath(dst):
            continue
        if os.path.isfile(dst):
            notes.append('已存在同名文件，未覆盖：%s' % os.path.basename(dst))
            continue
        shutil.copy2(src, dst)
        copied.append(dst)
    if not done:
        chain.setdefault('deliveries', {})[kind] = target
        write_json(chain_path(work), chain)
    return target, copied, notes


def cmd_deliver(work, kind, source):
    if kind == 'paper' and os.path.isfile(chain_path(work)) and read_json(chain_path(work)).get('paper_mode') == 'pair':
        import ep_pair
        return ep_pair.command('deliver', work, source)
    target, copied, notes = deliver(work, kind, source)
    if not target:
        for note in notes:
            print('无法交付：' + note)
        return 1
    print('已交付到 %s（新建文件夹；未改动源文件夹里的其他文件）' % target)
    for path in copied:
        print('  ' + os.path.basename(path))
    for note in notes:
        print('提示：' + note)
    return 0


PPT_NOISE = (re.compile(r'单击此处编辑'), re.compile(r'^第[二三四五]级$'), re.compile(r'^\*$'))


def _filter_ppt_noise(text):
    """老版 .ppt 提取后的母版占位噪声（子技能 references 的过滤规则，等价于它的 sed）。"""
    out = []
    for line in text.splitlines():
        if any(p.search(line) for p in PPT_NOISE):
            continue
        out.append(line)
    return '\n'.join(out)


def cmd_deck(work, deck):
    """A 段机械步骤的封装：全文提取存 courseware/<课件名>.txt。
    由脚本落盘，不依赖 shell 重定向（Windows PowerShell 的 > 会存成 UTF-16 或 GBK）；
    通读、分级与写考点摘要仍由 Agent 做。"""
    work = os.path.abspath(work)
    deck = os.path.abspath(deck)
    if not os.path.isfile(deck):
        raise SystemExit('[chain] 找不到课件：%s' % deck)
    ext = os.path.splitext(deck)[1].lower()
    if ext not in ('.pptx', '.ppt', '.pptm', '.ppsx'):
        raise SystemExit('[chain] 不是课件文件（支持 .pptx / .ppt / .pptm / .ppsx）：%s' % os.path.basename(deck))
    legacy = ext == '.ppt'
    script = sub_script('powerfocus_example', 'ppt_bin_extract.py' if legacy else 'extract_text.py')
    cw = os.path.join(work, 'courseware')
    os.makedirs(cw, exist_ok=True)
    stem = os.path.splitext(os.path.basename(deck))[0]
    rc, out, err = run([sys.executable, '-B', script, deck], cwd=work, timeout=600)
    if rc != 0 or 'Traceback' in out:
        tail = (err or out).strip().splitlines()
        print('提取失败：%s' % (tail[-1][:140] if tail else '退出码 %s' % rc))
        return 1
    if legacy:
        out = _filter_ppt_noise(out)
    path = os.path.join(cw, stem + '.txt')
    with open(path, 'w', encoding='utf-8') as f:
        f.write(out.rstrip() + '\n')
    m = re.search(r'TOTAL_SLIDES=(\d+)', out)
    n = int(m.group(1)) if m else None
    lines = [l for l in out.splitlines() if l.strip()]
    body = [l for l in lines if not l.startswith('TOTAL_SLIDES=')]
    if not body:
        print('提取到 0 行正文：文件损坏或不是可读课件，检查后重试。')
        return 1
    print('%s | %s | 全文 %d 行已存 %s' % (os.path.basename(deck),
                                           ('%s 页' % n) if n else '页数未知（二进制 .ppt 无页边界）', len(body), path))
    print('（下文为开头预览；完整内容用文件工具读取该文件，必须通读后再写考点摘要）')
    for line in lines[:12]:
        print('  ' + line)
    if len(lines) > 12:
        print('  …')
    if legacy:
        print('[exam-prepare] 老版 .ppt：已过滤母版占位噪声；二进制提取没有页边界——digest 每条可不带 [pN]，'
              '骨架不记该课件的页码（status 会提示页数未知，督学建议按小节指路）。')
        print('[exam-prepare] 下一步：先读课件的 教学重点/能力要求/本章小结 页定 ★ 分级（只照抄课件，不自定），'
              '通读全文后写 %s' % os.path.join(cw, stem + '.digest.md'))
        print('[exam-prepare] 格式：`## 小节标题` 分组，每条 `- ★? 关键词：属性`；写完运行 kp skeleton。')
        return 0
    print('[exam-prepare] 下一步：先读课件的 教学重点/能力要求/本章小结 页定 ★ 分级（只照抄课件，不自定），'
          '通读全文后写 %s' % os.path.join(cw, stem + '.digest.md'))
    print('[exam-prepare] 格式：`## 小节标题` 分组，每条 `- ★? 关键词：属性 [pN]`（[pN] 取自提取文本的 SLIDE 标记）；'
          '写完运行 kp skeleton。')
    return 0


# ---------------------------------------------------------------- status

def _row(stage, state, summary, problems=(), hint=''):
    meta = next(m for m in STAGE_META if m[0] == stage)
    return {'stage': stage, 'name': meta[1], 'owner': meta[2], 'state': state, 'summary': summary,
            'problems': list(problems), 'hint': hint}


def check_a(work, chain):
    entry = chain.get('entry', 'full')
    kp_file = ep_kp.kp_path(work)
    if not os.path.isfile(kp_file):
        digests = find(work, ['courseware/*.digest.md', 'courseware/*digest*.md', '*.digest.md'])
        if entry == 'marking' and not digests:
            return _row('A', 'skip', '只批改：不提炼课件考点；考点信息取自试卷的考点清单或批改时归纳', hint=HINTS[('C', 'start')])
        if digests:
            return _row('A', 'todo', '考点摘要 %d 份已就绪，考点台账未生成' % len(digests), hint=HINTS[('A', 'skeleton')])
        extracts = find(work, ['courseware/*.txt'])
        if extracts:
            return _row('A', 'todo', '课件全文已提取 %d 份，尚未写考点摘要（digest）' % len(extracts), hint=HINTS[('A', 'start')])
        decks = find(work, ['courseware/*.pptx', 'courseware/*.ppt', 'courseware/*.pptm', 'courseware/*.ppsx'])
        return _row('A', 'todo', '未开始（课件 %d 份）' % len(decks) if decks else '未开始', hint=HINTS[('A', 'start')])
    kp = read_json(kp_file)
    report = ep_kp.validate_kp(kp)
    summary = '课件 %d · 板块 %d · 考点 %d（%s）· 草稿 %d' % (
        report['decks'], report['sections'], report['points'], ep_kp.level_text(report), report['draft'])
    if report['errors']:
        return _row('A', 'issue', summary, report['errors'][:5], 'kp.json 有错误：改好后运行  kp validate')
    if report['draft']:
        return _row('A', 'issue', summary, ['%d 个考点仍是骨架自动带入的草稿，尚未确认' % report['draft']] + report['warnings'][:3],
                    HINTS[('A', 'curate')])
    return _row('A', 'done', summary, report['warnings'][:2])


def check_b(work, chain):
    if chain.get('paper_mode') == 'pair':
        import ep_pair
        from pathlib import Path
        root = Path(work)
        try:
            papers = ep_pair.check(root, read_json(root / 'kp.json'), verbose=False)
            for form, paper in zip(ep_pair.FORMS, papers):
                ep_pair.products(root, form, paper)
        except FileNotFoundError as error:
            return _row('B', 'doing', '双卷待完成', [str(error)], '分别完成两份蓝图、构建与核验，再运行 pair deliver')
        except ep_pair.CHECK_ERRORS as error:
            return _row('B', 'issue', '双卷检查未通过', [str(error)], '修正对应卷后重新核验')
        return _row('B', 'done', '基础卷与提高卷均已生成，通过分值、考点及卷别核对')
    bp = os.path.join(work, 'blueprint.json')
    if not os.path.isfile(bp):
        if chain.get('entry', 'full') == 'marking':
            return _row('B', 'skip', '只批改：不命题；判分依据是用户给的答案卷', hint=HINTS[('C', 'start')])
        return _row('B', 'todo', '未开始（blueprint.json 不存在）', hint=HINTS[('B', 'start')])
    try:
        blueprint = read_json(bp)
        plan = load_script('check_blueprint', 'exam-paper-word-edit').audit(blueprint, 'plan')
        final = load_script('check_blueprint', 'exam-paper-word-edit').audit(blueprint, 'final')
        space = load_script('answer_space', 'exam-paper-word-edit').audit_spaces(blueprint, 'final')
    except (ValueError, TypeError, KeyError, AttributeError, OSError) as error:
        return _row('B', 'issue', 'blueprint.json 结构有问题', [str(error)[:160]], '按 references/chain-format.md 的蓝图结构修正')
    n_q = len(blueprint.get('questions') or [])
    summary = '%s 分 · %d 题 · 蓝图 final %s · 作答空间 %s' % (
        fmt(blueprint.get('total_marks')), n_q, '✓' if final['ok'] else '✗', '✓' if space['ok'] else '✗')
    problems = []
    kp_file = ep_kp.kp_path(work)
    paper = None
    if os.path.isfile(kp_file):
        paper = ep_kp.build_paper_kp(blueprint, read_json(kp_file))
        problems += paper['errors'][:4]
    docs = find(work, ['*试题卷*.docx']), find(work, ['*答案*.docx']), find(work, ['考点清单*.xlsx'])
    missing = [label for label, found in zip(('试题卷 docx', '答案卷 docx', '考点清单.xlsx'), docs) if not found]
    if not final['ok']:
        return _row('B', 'doing', summary, (final['errors'] or plan['errors'] or plan['warnings'])[:4], HINTS[('B', 'finish')])
    if not space['ok'] or problems:
        return _row('B', 'issue', summary, (space['errors'][:3] + problems), HINTS[('B', 'finish')])
    if missing:
        return _row('B', 'issue', summary + ' · 缺成品：' + '、'.join(missing), hint=HINTS[('B', 'build')])
    if not os.path.isfile(os.path.join(work, 'paper_kp.json')):
        return _row('B', 'issue', summary + ' · 缺 paper_kp.json（B→C 交接物）', hint=HINTS[('B', 'build')])
    return _row('B', 'done', summary, (paper or {}).get('warnings', [])[:2])


def check_c(work, chain):
    markings = find(work, ['marking.json', '*/marking.json', 'marking/*.json'])
    if not markings:
        state = 'skip' if chain.get('entry', 'full') == 'paper' else 'todo'
        return _row('C', state, '只出卷，不批改' if state == 'skip' else '未开始（marking.json 不存在）', hint=HINTS[('C', 'start')])
    paper_file = os.path.join(work, 'paper_kp.json')
    paper = read_json(paper_file) if os.path.isfile(paper_file) else None
    nos = {str(q.get('no')) for q in (paper or {}).get('questions', [])}
    problems, total, full = [], 0.0, 0.0
    for path in markings:
        plan = read_json(path)
        questions = plan.get('questions') or []
        got = sum(num(q.get('got'), 0.0) for q in questions)
        top = sum(num(q.get('full'), 0.0) for q in questions)
        total, full = total + got, full + top
        if num(plan.get('total_score')) is not None and abs(num(plan.get('total_score')) - got) > 1e-6:
            problems.append('%s：total_score %s ≠ 逐题得分合计 %s' % (os.path.basename(path), fmt(plan.get('total_score')), fmt(got)))
        if num(plan.get('full_score')) is not None and abs(num(plan.get('full_score')) - top) > 1e-6:
            problems.append('%s：full_score %s ≠ 逐题满分合计 %s' % (os.path.basename(path), fmt(plan.get('full_score')), fmt(top)))
        if paper and nos:
            lost = [str(q.get('no')) for q in questions if str(q.get('no')) not in nos]
            if lost:
                problems.append('%s：题号 %s 不在 paper_kp.json 里（题号口径不一致）' % (os.path.basename(path), '、'.join(lost[:6])))
    summary = '批改计划 %d 份 · %s / %s 分' % (len(markings), fmt(total), fmt(full))
    if problems:
        return _row('C', 'issue', summary, problems[:5], '按列出的问题改 marking.json（题号与 K 号对齐 paper_kp.json）')
    marked = find(work, ['*批改*.docx', '*/*批改*.docx'])
    if not marked:
        return _row('C', 'issue', summary + ' · 尚未回写批注', hint=HINTS[('C', 'mark')])
    if not find(work, ['*批改报告*.md']):
        return _row('C', 'issue', summary + ' · 缺批改报告.md', hint=HINTS[('C', 'report')])
    return _row('C', 'done', summary + ' · 批改卷 %d 份 · 批改报告 ✓' % len(marked))


def check_d(work, chain):
    entry = chain.get('entry', 'full')
    if entry == 'paper':
        return _row('D', 'skip', '只出卷，不批改也就没有督学建议')
    markings = find(work, ['marking.json', '*/marking.json', 'marking/*.json'])
    stats_file = os.path.join(work, 'kp_stats.json')
    if not os.path.isfile(stats_file):
        return _row('D', 'todo', '未开始（kp_stats.json 不存在）' if markings else '未开始（先完成 C 段的批改计划）',
                    hint=HINTS[('D', 'stats')])
    stats = read_json(stats_file)
    if markings and os.path.getmtime(stats_file) < max(os.path.getmtime(m) for m in markings) - 1:
        return _row('D', 'issue', 'kp_stats.json 早于最新的 marking.json，已过期', hint=HINTS[('D', 'stats')])
    if stats.get('errors'):
        return _row('D', 'issue', '失分聚合有错误', stats['errors'][:4], '按错误修正 marking.json 后重新运行  kp stats')
    counts = {'weak': 0, 'review': 0, 'mastered': 0}
    for r in stats.get('kp', []):
        counts[r.get('status', 'review')] = counts.get(r.get('status', 'review'), 0) + 1
    summary = '有分考点 %d（薄弱 %d · 待巩固 %d · 保持 %d）· 未考 %d%s' % (
        len(stats.get('kp', [])), counts['weak'], counts['review'], counts['mastered'], len(stats.get('untouched', [])),
        ' · 未关联台账 %d' % len(stats['unlinked']) if stats.get('unlinked') else '')
    if not find(work, ['*督学建议*.md']):
        return _row('D', 'issue', summary + ' · 缺督学建议.md', hint=HINTS[('D', 'advice')])
    return _row('D', 'done', summary)


def status_rows(work):
    work = os.path.abspath(work)
    if not os.path.isdir(work):
        raise SystemExit('[chain] 工作目录不存在：%s（先运行  init --work <目录>）' % work)
    chain = read_json(chain_path(work)) if os.path.isfile(chain_path(work)) else {'entry': 'full', 'exam': os.path.basename(work)}
    return chain, [check_a(work, chain), check_b(work, chain), check_c(work, chain), check_d(work, chain)]


def cmd_status(work, as_json=False):
    chain, rows = status_rows(work)
    if as_json:
        import json
        print(json.dumps({'work': os.path.abspath(work), 'chain': chain, 'stages': rows}, ensure_ascii=False, indent=1))
        return 0
    print('exam-prepare 链路状态 · %s' % os.path.abspath(work))
    print('考试：%s · 入口：%s · 源文件夹：%s' % (chain.get('exam', '（未命名）'), chain.get('entry', 'full'),
                                              chain.get('source') or '（未指定）'))
    for row in rows:
        print('%s  %-9s %-22s %s  %s' % (row['stage'], row['name'], row['owner'], STATE_ICON[row['state']], row['summary']))
        for problem in row['problems'][:4]:
            print('     - ' + str(problem))
    active = [r for r in rows if r['state'] != 'skip']
    nxt = next((r for r in active if r['state'] != 'done'), None)
    if nxt:
        print('下一步：' + (nxt['hint'] or '修正上面列出的问题后重跑  status'))
    else:
        print('下一步：' + HINTS[('D', 'deliver')])
    for note in JSON_NOTES[:3]:
        print('提示：' + note)
    return 1 if any(r['state'] == 'issue' for r in active) else 0
