# -*- coding: utf-8 -*-
"""考点台账（kp.json）与全链路交接。

考点 ID（K01…）从课件阶段一路带到督学阶段，五个阶段靠它对齐：
  kp.json（A 考点台账）
    → blueprint.json（B 蓝图：units[].kp_scores / kp_aux）
    → paper_kp.json + 考点清单.xlsx（B→C：题号 ↔ 考点 ↔ 分值）
    → marking.json（C 批改计划：kp 填 K 号）
    → kp_stats.json（C→D：逐考点失分聚合）
    → 督学建议.md / next_focus.json（D，也是下一轮命题的输入）
脚本只做校验、汇总与文件生成；考点是不是重点、题目怎么出、分怎么判，由 Agent 决定。
"""
import glob
import os
import re
from collections import OrderedDict

from ep_core import SCRIPTS, ensure, find, fmt, now, num, pillow_python, read_json, run, today, write_json

KP_SCHEMA = 'exam-prepare/kp@1'
PAPER_SCHEMA = 'exam-prepare/paper-kp@1'
STATS_SCHEMA = 'exam-prepare/kp-stats@1'
NEXT_SCHEMA = 'exam-prepare/next-focus@1'
LEVELS = ('高频', '重点', '常规')
LEVEL_WEIGHT = {'高频': 1.0, '重点': 0.9, '常规': 0.7}  # 督学排序用的经验权重，不是测量结论
EPS = 1e-6
DECK_EXTS = ('.pptx', '.ppt', '.pptm', '.ppsx')


def kp_path(work):
    return os.path.join(work, 'kp.json')


def load_kp(work):
    path = kp_path(work)
    if not os.path.isfile(path):
        raise SystemExit('[kp] 没有 %s：先做 A 段（kp skeleton），或直接按 references/chain-format.md 写一份。' % path)
    return read_json(path)


def new_ledger(exam='', source='courseware'):
    return {'schema': KP_SCHEMA, 'exam': exam, 'source': source, 'created': today(),
            'decks': [], 'sections': [], 'points': [], 'excluded': []}


def chain_meta(work):
    """chain.json 里与台账相关的信息（没有就返回空字典）。"""
    path = os.path.join(work, 'chain.json')
    return read_json(path) if os.path.isfile(path) else {}


# ---------------------------------------------------------------- 校验与展示

def validate_kp(kp):
    errors, warnings = [], []
    decks, sections, points = kp.get('decks') or [], kp.get('sections') or [], kp.get('points') or []
    deck_ids = {}
    for d in decks:
        did = str(d.get('id') or '').strip()
        if not did:
            errors.append('decks 里有缺 id 的课件')
            continue
        if did in deck_ids:
            errors.append('课件 id 重复：%s' % did)
        deck_ids[did] = d
        if not str(d.get('file') or '').strip():
            warnings.append('课件 %s 没有文件名（file）' % did)
        if num(d.get('pages')) is None:
            warnings.append('课件 %s 未知总页数，考点页码无法核对（在 decks 里补 pages）' % did)
    sec_ids, sec_names = {}, {}
    for s in sections:
        sid, name = str(s.get('id') or '').strip(), str(s.get('name') or '').strip()
        if not sid:
            errors.append('sections 里有缺 id 的板块')
            continue
        if sid in sec_ids:
            errors.append('板块 id 重复：%s' % sid)
        sec_ids[sid] = s
        if not name:
            errors.append('板块 %s 缺 name' % sid)
        elif name in sec_names:
            errors.append('板块名重复：%s' % name)
        else:
            sec_names[name] = sid
    pt_ids, by_level, draft, no_pages, used_secs = {}, {}, 0, 0, set()
    for p in points:
        pid = str(p.get('id') or '').strip()
        if not pid:
            errors.append('考点缺 id：%s' % str(p.get('name'))[:20])
            continue
        if pid in pt_ids:
            errors.append('考点 id 重复：%s' % pid)
        pt_ids[pid] = p
        if not str(p.get('name') or '').strip():
            errors.append('考点 %s 缺 name' % pid)
        sid = str(p.get('section') or '').strip()
        if sid not in sec_ids:
            errors.append('考点 %s 的板块「%s」不存在' % (pid, sid or '空'))
        else:
            used_secs.add(sid)
        level = str(p.get('level') or '常规').strip()
        if level not in LEVELS:
            errors.append('考点 %s 的 level「%s」不合法（只能是 高频/重点/常规）' % (pid, level))
        else:
            by_level[level] = by_level.get(level, 0) + 1
        if str(p.get('status') or '').strip() == 'draft':
            draft += 1
        pages = p.get('pages') or []
        if not pages:
            no_pages += 1
            if did:
                warnings.append('考点 %s 没有课件页码（在 digest 里补 [pN]，督学建议将指不到课件页）' % pid)
        did = str(p.get('deck') or '').strip()
        if did and did not in deck_ids:
            errors.append('考点 %s 引用的课件 %s 不存在' % (pid, did))
        total = num(deck_ids.get(did, {}).get('pages')) if did else None
        for pg in pages:
            v = num(pg)
            if v is None or v < 1 or v != int(v):
                errors.append('考点 %s 的页码 %s 不是正整数' % (pid, pg))
                break
            if total and v > total:
                errors.append('考点 %s 的页码 p%d 超出课件 %s 的总页数 %d' % (pid, int(v), did, int(total)))
                break
    for sid, s in sec_ids.items():
        if sid not in used_secs:
            warnings.append('板块「%s」下没有考点' % (s.get('name') or sid))
    if not sections:
        errors.append('kp.json 没有 sections（板块）')
    if not points:
        errors.append('kp.json 没有 points（考点）')
    if not str(kp.get('exam') or '').strip():
        warnings.append('kp.json 没写 exam（考试名）')
    return {'errors': errors, 'warnings': warnings, 'decks': len(decks), 'sections': len(sections),
            'points': len(points), 'by_level': by_level, 'draft': draft, 'without_pages': no_pages}


def level_text(report):
    by = report['by_level']
    return '高频 %d / 重点 %d / 常规 %d' % (by.get('高频', 0), by.get('重点', 0), by.get('常规', 0))


def pages_text(pages):
    """[3,4,5,9] -> 'p3-5, p9'"""
    out, ps, i = [], sorted(set(int(num(p, 0)) for p in pages or [])), 0
    while i < len(ps):
        j = i
        while j + 1 < len(ps) and ps[j + 1] == ps[j] + 1:
            j += 1
        out.append('p%d' % ps[i] if j == i else 'p%d-%d' % (ps[i], ps[j]))
        i = j + 1
    return ', '.join(out)


def show_lines(kp, report=None):
    sec_name = {str(s.get('id')): s.get('name', '') for s in kp.get('sections', [])}
    deck_file = {str(d.get('id')): os.path.splitext(str(d.get('file') or ''))[0] for d in kp.get('decks', [])}
    lines = ['考点台账「%s」· %s' % (kp.get('exam') or '未命名', level_text(report or validate_kp(kp))), '',
             '| K号 | 考点 | 板块 | 层级 | 课件页 | 章节 | 状态 |', '|---|---|---|---|---|---|---|']
    for p in kp.get('points', []):
        deck = deck_file.get(str(p.get('deck') or ''), '')
        where = ('%s %s' % (deck, pages_text(p.get('pages')))).strip() if deck else pages_text(p.get('pages')) or '-'
        lines.append('| %s | %s | %s | %s | %s | %s | %s |' % (
            p.get('id', ''), p.get('name', ''), sec_name.get(str(p.get('section') or ''), p.get('section', '')),
            p.get('level', '常规'), where or '-', p.get('topic', '') or '-',
            '草稿' if str(p.get('status') or '') == 'draft' else '已确认'))
    return lines


# ---------------------------------------------------------------- A 段：从考点摘要（digest）生成骨架

BULLET = re.compile(r'^\s*[-*+]\s+(.*)$')
REFS_TAIL = re.compile(r'\s*\[([^\[\]]*)\]\s*$')


def _split_ref_pages(body):
    """叶子尾部 [pN] / [p5-6] / [p5, p8] -> (正文, [页码])。没有页码引用时返回 (正文, [])。"""
    m = REFS_TAIL.search(body)
    if not m or not re.search(r'\d', m.group(1)):
        return body.strip(), []
    inner = m.group(1)
    pages = []
    for a, b, c in re.findall(r'(\d+)\s*[-–—~]\s*(?:p\s*)?(\d+)|(\d+)', inner):
        lo, hi = int(a or c), int(b) if b else int(a or c)
        pages.extend(range(min(lo, hi), max(lo, hi) + 1))
    if not pages:
        return body.strip(), []
    return body[:m.start()].strip(), sorted(set(pages))


def _walk_digest(text):
    """考点摘要 -> [(小节标题, 是否★, 关键词, 属性, [页码]), …]。

    格式（见 references/chain-format.md）：`## 小节` 分组；每条 `- ★? 关键词：属性 [pN]`。
    ★ 是照抄课件自身分级（教学重点/能力要求/本章小结）的掌握项，骨架预判为"重点"。
    """
    out, topic = [], ''
    for raw in text.splitlines():
        line = raw.strip()
        if not line or line.startswith('```'):
            continue
        if line.startswith('## ') and not line.startswith('## #'):
            topic = line[3:].lstrip('#').strip()
            continue
        m = BULLET.match(line)
        if not m:
            continue
        body = m.group(1).strip()
        star = body.startswith('★')
        body = body.lstrip('★').strip()
        body, pages = _split_ref_pages(body)
        name, attr = _leaf(body)
        out.append((topic, star, name, attr, pages))
    return out


def _leaf(text):
    """`关键词：属性` -> (关键词, 属性)；没有冒号时整条当关键词。"""
    t = text.replace('**', '').strip()
    m = re.match(r'^([^：:]{1,24})[：:](.+)$', t, re.S)
    if m:
        return m.group(1).strip(), m.group(2).strip()
    return (t[:40] or '（未命名）'), ''


def _stem(path):
    """X.digest.md / X-digest.md -> X"""
    base = os.path.splitext(os.path.basename(path))[0]
    return re.sub(r'[._-]digest$', '', base)


def _pages_from_extract(path):
    """提取文本首行的 TOTAL_SLIDES=N。兼容被 shell 重定向成 UTF-16 的文件（Windows PowerShell 的 >）。"""
    try:
        with open(path, 'rb') as f:
            raw = f.read(4000)
    except OSError:
        return None
    if raw.startswith(b'\xff\xfe') or raw.startswith(b'\xfe\xff'):
        head = raw.decode('utf-16', 'replace')
    elif b'\x00' in raw[:200]:
        head = raw.decode('utf-16-le', 'replace')
    else:
        head = raw.decode('utf-8-sig', 'replace')
    m = re.search(r'TOTAL_SLIDES=(\d+)', head)
    return int(m.group(1)) if m else None


def build_skeleton(files, source=None, exam=''):
    kp = new_ledger(exam)
    folder = os.path.abspath(source) if source else ''
    for path in files:
        with open(path, encoding='utf-8-sig') as f:
            leaves = _walk_digest(f.read())
        if not leaves:
            continue
        work_dir = os.path.dirname(os.path.abspath(path))
        stem = _stem(path)
        deck = {'id': 'D%d' % (len(kp['decks']) + 1), 'file': stem, 'path': '', 'pages': None}
        for base in (work_dir, folder):
            for ext in DECK_EXTS:
                cand = os.path.join(base, stem + ext)
                if os.path.isfile(cand):
                    deck['file'], deck['path'] = os.path.basename(cand), cand
                    break
            if deck['path']:
                break
        txt = os.path.join(work_dir, stem + '.txt')
        if os.path.isfile(txt):
            deck['pages'] = _pages_from_extract(txt)
        sid = 'S%d' % (len(kp['sections']) + 1)
        kp['decks'].append(deck)
        kp['sections'].append({'id': sid, 'name': deck['file'] and os.path.splitext(deck['file'])[0] or stem})
        for topic, star, name, attr, pages in leaves:
            kp['points'].append({
                'id': 'K%02d' % (len(kp['points']) + 1), 'name': name, 'section': sid, 'deck': deck['id'],
                'pages': pages, 'topic': topic,
                'level': '重点' if star else '常规',
                'evidence': '课件 ★：教学重点/能力要求/本章小结的掌握分级' if star else '',
                'note': attr[:60], 'status': 'draft'})
    return kp


def cmd_skeleton(work, patterns, force, exam):
    files = []
    for pattern in (patterns or ['courseware/*.digest.md', 'courseware/*digest*.md', '*.digest.md']):
        files.extend(p for p in glob.glob(os.path.join(work, pattern)) if os.path.isfile(p))
    files = sorted(set(os.path.abspath(p) for p in files))
    if not files:
        raise SystemExit('[kp] 在 %s 下没找到考点摘要（courseware/*.digest.md）。A 段每个课件先运行  deck  提取全文、'
                         '通读后写 digest，或用 --digest 指定。' % work)
    if os.path.isfile(kp_path(work)) and not force:
        raise SystemExit('[kp] kp.json 已存在，未覆盖（里面有已整理的考点）。确认要重建用 --force。')
    meta = chain_meta(work)
    kp = build_skeleton(files, meta.get('source'), exam or meta.get('exam', ''))
    write_json(kp_path(work), kp)
    report = validate_kp(kp)
    print('kp.json 已生成：%s' % kp_path(work))
    print('课件 %d · 板块 %d · 考点 %d（%s）· 全部为草稿（骨架自动带入，页码来自 digest 的 [pN]）'
          % (report['decks'], report['sections'], report['points'], level_text(report)))
    for w in report['warnings'][:6]:
        print('提示：' + w)
    print('下一步：kp show 看一遍 → 写一个修改补丁（kp apply）整理板块名、层级、合并/删除 → 草稿清零后再进 B 段。')


# ---------------------------------------------------------------- A 段：批量修改补丁

SET_FIELDS = ('name', 'section', 'deck', 'pages', 'level', 'evidence', 'status', 'topic', 'note')


def apply_patch(kp, patch):
    """按补丁就地修改台账。补丁格式见 references/chain-format.md。返回说明列表；有问题直接报错不改。"""
    done = []
    for key in ('exam', 'source', 'note'):
        if key in patch:
            kp[key] = patch[key]
    if isinstance(patch.get('excluded'), list):
        kp['excluded'] = patch['excluded']
    for d in patch.get('decks') or []:
        if not str(d.get('id') or '').strip():
            raise SystemExit('[kp] decks 补丁每项都要有 id：%s' % d)
    for s in patch.get('sections') or []:
        if not str(s.get('name') or '').strip():
            raise SystemExit('[kp] sections 补丁每项都要有 name：%s' % s)
    for item in patch.get('add') or []:
        if not str(item.get('name') or '').strip() or not str(item.get('section') or '').strip():
            raise SystemExit('[kp] add 每项都要有 name 和 section：%s' % item)
    decks = OrderedDict((str(d.get('id')), d) for d in kp.get('decks', []))
    secs = OrderedDict((str(s.get('id')), s) for s in kp.get('sections', []))
    pts = OrderedDict((str(p.get('id')), p) for p in kp.get('points', []))

    def next_id(prefix, existing, wide=True):
        """下一个空闲编号：考点 K07（两位），板块 S3（一位），与骨架生成的编号格式一致。"""
        n = 1
        while ((('%s%02d' % (prefix, n)) if wide else ('%s%d' % (prefix, n)))) in existing:
            n += 1
        return ('%s%02d' % (prefix, n)) if wide else ('%s%d' % (prefix, n))

    for d in patch.get('decks') or []:
        did = str(d['id'])
        if did in decks:
            decks[did].update({k: v for k, v in d.items() if k != 'id'})
        else:
            decks[did] = dict(d)
            if 'pages' not in decks[did]:
                decks[did]['pages'] = None
            if 'path' not in decks[did]:
                decks[did]['path'] = ''
            if 'file' not in decks[did]:
                decks[did]['file'] = did
        done.append('课件 %s：%s' % (did, decks[did].get('file', '')))
    for s in patch.get('sections') or []:
        sid = str(s.get('id') or '').strip()
        if sid and sid in secs:
            old = secs[sid].get('name')
            secs[sid].update({k: v for k, v in s.items() if k != 'id'})
            done.append('板块 %s 更名：%s → %s' % (sid, old, secs[sid].get('name')))
        elif not sid:
            sid = next_id('S', secs, wide=False)
            secs[sid] = {'id': sid, 'name': s['name']}
            done.append('新增板块 %s：%s' % (sid, s['name']))
        else:
            secs[sid] = dict(s)
            done.append('新增板块 %s：%s' % (sid, s['name']))
    for item in patch.get('move') or []:
        src, dst = str(item.get('from') or ''), str(item.get('to') or '')
        if src not in secs or dst not in secs:
            raise SystemExit('[kp] move 的板块不存在：%s' % item)
        n = 0
        for p in pts.values():
            if str(p.get('section')) == src:
                p['section'] = dst
                n += 1
        done.append('板块 %s 的 %d 个考点移到 %s' % (src, n, dst))
    for sid in patch.get('remove_sections') or []:
        sid = str(sid)
        if sid not in secs:
            continue
        left = [p['id'] for p in pts.values() if str(p.get('section')) == sid]
        if left:
            raise SystemExit('[kp] 板块 %s 下还有考点 %s，先把它们 set/move 到别的板块或 remove。' % (sid, '、'.join(left[:6])))
        done.append('删除空板块 %s：%s' % (sid, secs.pop(sid).get('name')))
    removed = patch.get('remove') or []
    if patch.get('confirm_all'):
        for p in pts.values():
            p['status'] = 'confirmed'
        done.append('全部考点设为已确认')
    for item in patch.get('set') or []:
        pid = str(item.get('id') or '')
        if pid not in pts:
            raise SystemExit('[kp] set 的考点 %s 不存在' % pid)
        changes = []
        for key, value in item.items():
            if key == 'id' or key not in SET_FIELDS:
                continue
            if key == 'level' and str(value) not in LEVELS:
                raise SystemExit('[kp] level 只能是 高频/重点/常规：%s' % value)
            if key == 'section' and str(value) not in secs:
                raise SystemExit('[kp] set：考点 %s 要归到的板块 %s 不存在（板块 id 见 kp show；新板块先写进 sections）' % (pid, value))
            if key == 'deck' and str(value) and str(value) not in decks:
                raise SystemExit('[kp] set：考点 %s 引用的课件 %s 不存在（课件 id 见 kp.json 的 decks）' % (pid, value))
            if key == 'pages' and value:
                value = sorted(set(int(num(v, 0)) for v in value))
            if key == 'status':
                value = 'draft' if str(value) == 'draft' else 'confirmed'
            if pts[pid].get(key) != value:
                changes.append('%s=%s' % (key, value if key != 'evidence' else str(value)[:24]))
                pts[pid][key] = value
        if changes:
            done.append('%s：%s' % (pid, '，'.join(changes)))
    for item in patch.get('merge') or []:
        src, dst = str(item.get('id') or ''), str(item.get('into') or '')
        if src not in pts or dst not in pts or src == dst:
            raise SystemExit('[kp] merge 的考点不存在或相同：%s' % item)
        pts[dst]['pages'] = sorted(set(pts[dst].get('pages') or []) | set(pts[src].get('pages') or []))
        if pts[src].get('evidence'):
            pts[dst]['evidence'] = '；'.join(x for x in (pts[dst].get('evidence'), pts[src]['evidence']) if x)
        if pts[src].get('deck') and not pts[dst].get('deck'):
            pts[dst]['deck'] = pts[src]['deck']
        del pts[src]
        done.append('考点 %s 并入 %s（%s）' % (src, dst, pts[dst].get('name')))
    for pid in removed:
        pid = str(pid)
        if pid in pts:
            done.append('删除考点 %s：%s' % (pid, pts.pop(pid).get('name')))
    for item in patch.get('add') or []:
        pid = next_id('K', pts)
        rec = {'id': pid, 'name': str(item['name']).strip(), 'section': str(item['section']).strip(),
               'deck': str(item.get('deck') or '').strip(), 'pages': sorted(set(int(num(v, 0)) for v in item.get('pages') or [])),
               'topic': str(item.get('topic') or ''), 'level': item.get('level') or '常规',
               'evidence': str(item.get('evidence') or ''), 'note': '', 'status': 'confirmed'}
        if rec['level'] not in LEVELS:
            raise SystemExit('[kp] level 只能是 高频/重点/常规：%s' % rec['level'])
        if rec['section'] not in secs:
            raise SystemExit('[kp] add：板块 %s 不存在；新板块先写进补丁的 sections' % rec['section'])
        if rec['deck'] and rec['deck'] not in decks:
            raise SystemExit('[kp] add：课件 %s 不存在' % rec['deck'])
        pts[pid] = rec
        done.append('新增考点 %s：%s（%s）' % (pid, rec['name'], rec['level']))
    kp['decks'], kp['sections'], kp['points'] = list(decks.values()), list(secs.values()), list(pts.values())
    kp['updated'] = today()
    return done


def cmd_apply(work, patch_file):
    kp = load_kp(work)
    patch = read_json(patch_file)
    if not isinstance(patch, dict):
        raise SystemExit('[kp] 补丁必须是一个 JSON 对象：%s' % patch_file)
    before = len(kp.get('points', []))
    done = apply_patch(kp, patch)
    write_json(kp_path(work), kp)
    report = validate_kp(kp)
    print('kp.json 已更新（%s）：%s' % (patch_file, kp_path(work)))
    for line in done:
        print('  - ' + line)
    print('考点 %d → %d · %s · 草稿 %d' % (before, report['points'], level_text(report), report['draft']))
    for e in report['errors']:
        print('错误：' + e)
    for w in report['warnings'][:8]:
        print('提示：' + w)
    return 1 if report['errors'] else 0


# ---------------------------------------------------------------- B→C：题号 ↔ 考点 ↔ 分值

def build_paper_kp(blueprint, kp):
    """从最终蓝图反算每题的主要/辅助考点与分值；同时核对考点口径、板块口径、单位分值三者一致。"""
    errors, warnings = [], []
    sec_by_id = {str(s.get('id')): s for s in kp.get('sections', [])}
    sec_by_name = {str(s.get('name')): s for s in kp.get('sections', []) if s.get('name')}
    pts = {str(p.get('id')): p for p in kp.get('points', [])}
    if not pts:
        errors.append('考点台账 kp.json 是空的：先完成 A 段，或在 kp.json 里直接写 sections 与 points。')
    meta = blueprint.get('meta') if isinstance(blueprint.get('meta'), dict) else {}
    for topic in blueprint.get('allowed_topics') or []:
        if str(topic) not in sec_by_name:
            errors.append('blueprint.allowed_topics 的「%s」不是 kp.json 里的板块名（两边名称必须一致）' % topic)
    questions, total = [], 0.0
    for q in blueprint.get('questions') or []:
        no = str(q.get('no') or q.get('id') or '?')
        marks = num(q.get('marks'), 0.0)
        total += marks
        main, aux, rubric, diffs = OrderedDict(), [], [], []
        for u in q.get('units') or []:
            diffs.append(str(u.get('difficulty') or ''))
            unit_marks = num(u.get('marks'), 0.0)
            scores = u.get('kp_scores') or {}
            if not isinstance(scores, dict):
                errors.append('题%s 评分单位 %s：kp_scores 必须是 {考点K号: 分值} 对象' % (no, u.get('id')))
                scores = {}
            if scores and abs(sum(num(v, 0.0) for v in scores.values()) - unit_marks) > EPS:
                errors.append('题%s 评分单位 %s：kp_scores 合计 %s ≠ 该单位分值 %s'
                              % (no, u.get('id'), fmt(sum(num(v, 0.0) for v in scores.values())), fmt(unit_marks)))
            by_sec = {}
            for kid, value in scores.items():
                kid = str(kid)
                point = pts.get(kid)
                if point is None:
                    errors.append('题%s：考点 %s 不在 kp.json 里' % (no, kid))
                    continue
                main[kid] = main.get(kid, 0.0) + num(value, 0.0)
                by_sec[str(point.get('section'))] = by_sec.get(str(point.get('section')), 0.0) + num(value, 0.0)
            topic_scores = u.get('topic_scores') or {}
            for sid, value in by_sec.items():
                name = str(sec_by_id.get(sid, {}).get('name'))
                declared = num(topic_scores.get(name), 0.0)
                if abs(declared - value) > EPS:
                    errors.append('题%s 评分单位 %s：板块「%s」topic_scores 记 %s，挂在它名下的考点分值合计却是 %s'
                                  % (no, u.get('id'), name or sid, fmt(declared), fmt(value)))
            for kid in u.get('kp_aux') or []:
                if str(kid) not in pts:
                    errors.append('题%s：辅助考点 %s 不在 kp.json 里' % (no, kid))
                else:
                    aux.append(str(kid))
            rubric.extend({'unit': str(u.get('id') or ''), 'criterion': str(r.get('criterion') or r),
                           'marks': num(r.get('marks'), 0.0)} for r in (u.get('rubric') or []) if isinstance(r, dict))
        aux = [k for k in OrderedDict.fromkeys(aux) if k not in main]
        if not main:
            warnings.append('题%s 没有挂主要考点（units[].kp_scores 为空）：考点清单里不会有它的分值' % no)
        questions.append({'no': no, 'id': str(q.get('id') or ''), 'type': str(q.get('type') or ''), 'marks': marks,
                          'difficulty': '，'.join(dict.fromkeys(d for d in diffs if d)),
                          'kp': [{'id': k, 'name': pts[k]['name'], 'marks': m} for k, m in main.items() if k in pts],
                          'aux': aux, 'rubric': rubric})
    declared_total = num(blueprint.get('total_marks'))
    if declared_total is not None and abs(total - declared_total) > EPS:
        errors.append('各题分值合计 %s ≠ total_marks %s' % (fmt(total), fmt(declared_total)))
    covered = set()
    for q in questions:
        covered.update(k['id'] for k in q['kp'])
        covered.update(q['aux'])
    return {'schema': PAPER_SCHEMA, 'generated': now(), 'exam': kp.get('exam') or meta.get('course', ''),
            'paper_title': meta.get('paper_title', ''), 'course': meta.get('course', ''),
            'total_marks': total, 'questions': questions,
            'untouched': [{'id': k, 'name': p.get('name')} for k, p in pts.items() if k not in covered],
            'errors': errors, 'warnings': warnings}


def load_paper_kp(work):
    path = os.path.join(work, 'paper_kp.json')
    if not os.path.isfile(path):
        raise SystemExit('[kp] 没有 paper_kp.json：先运行  kp export  从最终蓝图生成。')
    return read_json(path)


def cmd_export(work, blueprint_file, quiet=False):
    kp = load_kp(work)
    blueprint = read_json(blueprint_file or os.path.join(work, 'blueprint.json'))
    paper = build_paper_kp(blueprint, kp)
    write_json(os.path.join(work, 'paper_kp.json'), paper)
    main_n = sum(len(q['kp']) for q in paper['questions'])
    print('paper_kp.json 已生成：%s' % os.path.join(work, 'paper_kp.json'))
    print('题量 %d · 总分 %s · 主要考点 %d 个（题-考点对 %d）· 辅助考点对 %d · 未考考点 %d'
          % (len(paper['questions']), fmt(paper['total_marks']),
             len({k['id'] for q in paper['questions'] for k in q['kp']}), main_n,
             sum(len(q['aux']) for q in paper['questions']), len(paper['untouched'])))
    for e in paper['errors']:
        print('错误：' + e)
    for w in paper['warnings']:
        print('提示：' + w)
    return 1 if paper['errors'] else 0


# ---------------------------------------------------------------- B：考点清单.xlsx

def _row_cells(ws, row, values, font=None, fill=None, border=None, align=None, number_formats=None):
    from openpyxl.styles import Alignment
    for col, value in enumerate(values, 1):
        cell = ws.cell(row=row, column=col, value=value)
        if font:
            cell.font = font
        if fill:
            cell.fill = fill
        if border:
            cell.border = border
        if align:
            cell.alignment = align
    if number_formats:
        for col, fmt_text in number_formats.items():
            ws.cell(row=row, column=col).number_format = fmt_text


def write_xlsx(path, paper, kp):
    """从 paper_kp.json + kp.json 生成考点清单.xlsx（真实 Excel）。返回写入的考点行数。"""
    openpyxl = ensure('openpyxl')
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    sec_name = {str(s.get('id')): str(s.get('name') or s.get('id')) for s in kp.get('sections', [])}
    sec_order = {str(s.get('id')): i for i, s in enumerate(kp.get('sections', []))}
    deck_file = {str(d.get('id')): os.path.splitext(str(d.get('file') or d.get('id')))[0] for d in kp.get('decks', [])}
    pts = {str(p.get('id')): p for p in kp.get('points', [])}
    main_of, main_q, aux_q = {}, {}, {}
    for q in paper.get('questions', []):
        for k in q.get('kp', []):
            key = k['id']
            main_of[key] = main_of.get(key, 0.0) + num(k.get('marks'), 0.0)
            main_q.setdefault(key, []).append(str(q['no']))
        for key in q.get('aux', []):
            aux_q.setdefault(key, []).append(str(q['no']))
    rows = []
    for key, point in pts.items():
        if key not in main_of and key not in aux_q:
            continue
        marks = main_of.get(key, 0.0)
        rows.append((sec_order.get(str(point.get('section')), 99), -marks, key, [
            sec_name.get(str(point.get('section')), point.get('section')),
            point.get('name', key), point.get('level', '常规'),
            '主要' if key in main_of and key not in aux_q else '辅助' if key not in main_of else '主要·辅助',
            '、'.join(main_q.get(key, [])), '、'.join(aux_q.get(key, [])),
            int(marks) if abs(marks - round(marks)) < EPS else round(marks, 2),
            (marks / paper['total_marks']) if paper.get('total_marks') else 0.0, pages_text(point.get('pages')), key]))
    rows.sort(key=lambda r: (r[0], r[1], r[2]))
    total = num(paper.get('total_marks'), 0.0)
    title = '%s 考点清单' % (paper.get('paper_title') or paper.get('exam') or '试卷')
    by_level = {}
    for _, _, key, _r in rows:
        by_level[pts[key].get('level', '常规')] = by_level.get(pts[key].get('level', '常规'), 0) + 1

    font = Font(name='等线', size=11)
    bold = Font(name='等线', size=11, bold=True)
    thin = Side(style='thin', color='808080')
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    center = Alignment(horizontal='center', vertical='center', wrap_text=True)
    left = Alignment(horizontal='left', vertical='center', wrap_text=True)
    head_fill = PatternFill('solid', fgColor='D9E1F2')
    level_fill = {'高频': PatternFill('solid', fgColor='FFC7CE'), '重点': PatternFill('solid', fgColor='FFEB9C')}

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = '考点清单'
    heads = ['板块', '考点', '层级', '属性', '题号（主要）', '题号（辅助）', '分值', '占比', '课件页', '考点ID']
    widths = [18, 30, 8, 11, 18, 18, 7, 8, 26, 9]
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[openpyxl.utils.get_column_letter(i)].width = w
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(heads))
    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=len(heads))
    ws.cell(row=1, column=1, value=title).font = Font(name='等线', size=14, bold=True)
    ws.cell(row=1, column=1).alignment = Alignment(horizontal='center', vertical='center')
    ws.cell(row=2, column=1, value='总分 %s · 题量 %d · 考点 %d（高频 %d · 重点 %d · 常规 %d）· 从最终试卷反算，分值口径同答案卷采分点 · 生成 %s'
            % (fmt(total), len(paper.get('questions', [])), len(rows), by_level.get('高频', 0), by_level.get('重点', 0),
               by_level.get('常规', 0), today())).font = Font(name='等线', size=10, color='595959')
    ws.cell(row=2, column=1).alignment = Alignment(horizontal='left', vertical='center')
    ws.row_dimensions[1].height, ws.row_dimensions[2].height = 26, 18
    _row_cells(ws, 4, heads, bold, head_fill, border, center)
    r = 5
    for _, _, key, values in rows:
        _row_cells(ws, r, values, font, None, border, center if values[6] else left,
                   {8: '0.0%'} if isinstance(values[7], float) else None)
        ws.cell(row=r, column=3).fill = level_fill.get(values[2], head_fill)
        r += 1
    _row_cells(ws, r, ['合计', '', '', '', '', '', int(total) if abs(total - round(total)) < EPS else round(total, 2), 1 if total else 0, '', ''],
               bold, head_fill, border, center, {8: '0.0%'})

    ws2 = wb.create_sheet('题目索引')
    heads2 = ['题号', '题型', '分值', '难度', '主要考点（分值）', '辅助考点']
    for i, w in enumerate([10, 14, 8, 10, 52, 22], 1):
        ws2.column_dimensions[openpyxl.utils.get_column_letter(i)].width = w
    _row_cells(ws2, 1, heads2, bold, head_fill, border, center)
    r = 1
    for q in paper.get('questions', []):
        r += 1
        value = num(q.get('marks'), 0.0)
        _row_cells(ws2, r, [str(q['no']), q.get('type', ''), int(value) if abs(value - round(value)) < EPS else round(value, 2),
                            q.get('difficulty', ''),
                            '；'.join('%s（%s）' % (k.get('name', k['id']), fmt(k.get('marks', 0))) for k in q.get('kp', [])),
                            '、'.join(pts.get(a, {}).get('name', a) for a in q.get('aux', []))],
                   font, None, border, center, {3: '0.##'})
        ws2.cell(row=r, column=5).alignment = left
    ws2.freeze_panes = 'A2'

    ws3 = wb.create_sheet('板块汇总')
    heads3 = ['板块', '考点数', '分值', '占比', '高频', '重点', '常规']
    for i, w in enumerate([22, 10, 8, 10, 8, 8, 8], 1):
        ws3.column_dimensions[openpyxl.utils.get_column_letter(i)].width = w
    _row_cells(ws3, 1, heads3, bold, head_fill, border, center)
    agg, order = OrderedDict(), []
    for _, _, key, values in rows:
        name = values[0]
        if name not in agg:
            agg[name] = {'n': 0, 'marks': 0.0, 'by': dict.fromkeys(LEVELS, 0)}
            order.append(name)
        agg[name]['n'] += 1
        agg[name]['marks'] += main_of.get(key, 0.0)
        agg[name]['by'][pts[key].get('level', '常规')] += 1
    r = 1
    for name in sorted(order, key=lambda n: next((sec_order[sid] for sid, nm in sec_name.items() if nm == n), 99)):
        a = agg[name]
        r += 1
        _row_cells(ws3, r, [name, a['n'], int(a['marks']) if abs(a['marks'] - round(a['marks'])) < EPS else round(a['marks'], 2),
                            (a['marks'] / total) if total else 0, a['by']['高频'], a['by']['重点'], a['by']['常规']],
                   font, None, border, center, {4: '0.0%'})
    _row_cells(ws3, r + 1, ['合计', len(rows), int(total) if abs(total - round(total)) < EPS else round(total, 2), 1 if total else 0,
                            by_level.get('高频', 0), by_level.get('重点', 0), by_level.get('常规', 0)],
               bold, head_fill, border, center, {4: '0.0%'})
    ws.freeze_panes = 'A5'
    os.makedirs(os.path.dirname(os.path.abspath(path)) or '.', exist_ok=True)
    wb.save(path)
    return len(rows)


def verify_xlsx(path, paper):
    """重新打开核对：行数与分值合计。返回错误列表。"""
    openpyxl = ensure('openpyxl')
    errors = []
    wb = openpyxl.load_workbook(path, data_only=True)
    ws = wb['考点清单']
    body = [row for row in ws.iter_rows(min_row=5, values_only=True) if row[0] and row[0] != '合计']
    marks = sum(num(row[6], 0.0) for row in body)
    total = num(paper.get('total_marks'), 0.0)
    if abs(marks - total) > EPS:
        errors.append('考点清单分值合计 %s ≠ 试卷总分 %s' % (fmt(marks), fmt(total)))
    return errors


def cmd_xlsx(work, out):
    kp = load_kp(work)
    paper = load_paper_kp(work)
    path = out or os.path.join(work, '考点清单.xlsx')
    if paper.get('errors'):
        print('paper_kp.json 带有未解决的错误，先修蓝图再出清单：')
        for e in paper['errors']:
            print('错误：' + e)
        return 1
    n = write_xlsx(path, paper, kp)
    errors = verify_xlsx(path, paper)
    print('考点清单已生成：%s（考点 %d 行 · 总分 %s · 3 个工作表：考点清单 / 题目索引 / 板块汇总）'
          % (os.path.abspath(path), n, fmt(paper.get('total_marks'))))
    for e in errors:
        print('错误：' + e)
    return 1 if errors else 0


# ---------------------------------------------------------------- C→D：逐考点失分聚合

def _resolve(ref, pts, by_name):
    """批改计划里的一个考点引用 -> 台账 K 号；找不到返回 None。"""
    s = str(ref or '').strip()
    if s in pts:
        return s
    if s in by_name:
        return by_name[s]
    hits = [k for k, name in by_name.items() if name and (name in s or s in name)]
    return hits[0] if len(hits) == 1 else None


def compute_stats(markings, paper, kp, weak=0.6, mastered=0.8):
    """marking.json（一份或多份）+ paper_kp.json + kp.json -> 逐考点得分率。
    每题的得分怎么拆到考点记录在 mode 里：explicit（kp_got 明写）/ single（单考点）/ proportional（按分值估摊）/ names（无清单，按名均摊）。"""
    errors, warnings = [], []
    pts = {str(p.get('id')): p for p in kp.get('points', [])}
    by_name = {str(p.get('id')): str(p.get('name') or '') for p in kp.get('points', [])}
    paper = paper or {}
    pq = {str(q.get('no')): q for q in paper.get('questions', [])}
    pq_by_id = {str(q.get('id')): q for q in paper.get('questions', []) if q.get('id')}
    agg, unlinked = OrderedDict(), OrderedDict()
    if paper and not isinstance(paper, dict):
        paper = {}

    def bucket(kid):
        return agg.setdefault(kid, {'marks': 0.0, 'got': 0.0, 'questions': [], 'papers': [], 'proportional': 0})

    def add_unlinked(ref, marks, got, no, student):
        b = unlinked.setdefault(ref, {'name': ref, 'marks': 0.0, 'got': 0.0, 'questions': [], 'papers': []})
        b['marks'] += marks
        b['got'] += got
        if got < marks - EPS:
            b['questions'].append(no)
            b['papers'].append(student)

    no_paper_note = not paper
    papers_out = []
    for source, plan in markings:
        student = str(plan.get('student') or plan.get('paper') or os.path.splitext(os.path.basename(source))[0])
        qs = plan.get('questions') or []
        full_sum = sum(num(q.get('full'), 0.0) for q in qs)
        got_sum = sum(num(q.get('got'), 0.0) for q in qs)
        for label, declared, actual in (('full_score', num(plan.get('full_score')), full_sum),
                                        ('total_score', num(plan.get('total_score')), got_sum)):
            if declared is not None and abs(declared - actual) > EPS:
                errors.append('%s：%s 记的是 %s，逐题合计却是 %s' % (student, label, fmt(declared), fmt(actual)))
        rows = []
        for q in qs:
            no = str(q.get('no') or '?')
            full, got = num(q.get('full'), 0.0), num(q.get('got'), 0.0)
            if got > full + EPS or got < -EPS:
                errors.append('%s 题%s：得分 %s 超出 [0, %s]' % (student, no, fmt(got), fmt(full)))
            alloc, unresolved = [], []
            entry = pq.get(no) or pq_by_id.get(str(q.get('no')))
            marks_by_k = {str(k['id']): num(k.get('marks'), 0.0) for k in (entry or {}).get('kp', [])}
            explicit = q.get('kp_got') if isinstance(q.get('kp_got'), dict) else {}
            if entry and marks_by_k:
                if abs(num(entry.get('marks'), full) - full) > EPS:
                    warnings.append('%s 题%s：满分 %s 与考点清单的 %s 不一致，按批改计划的算' % (student, no, fmt(full), fmt(entry.get('marks'))))
                if explicit:
                    used = 0.0
                    for ref, g in explicit.items():
                        kid = _resolve(ref, pts, by_name)
                        if kid in marks_by_k:
                            alloc.append([kid, marks_by_k[kid], num(g, 0.0), 'explicit'])
                            used += num(g, 0.0)
                        else:
                            unresolved.append(str(ref))
                    if abs(used - got) > EPS:
                        errors.append('%s 题%s：kp_got 合计 %s ≠ 该题得分 %s' % (student, no, fmt(used), fmt(got)))
                    for kid in [k for k in marks_by_k if k not in {a[0] for a in alloc}]:
                        alloc.append([kid, marks_by_k[kid], marks_by_k[kid], 'explicit'])  # 没列出的考点按满分
                elif len(marks_by_k) == 1:
                    kid = next(iter(marks_by_k))
                    alloc.append([kid, marks_by_k[kid], got, 'single'])
                else:
                    for kid, m in marks_by_k.items():
                        alloc.append([kid, m, got * m / full if full else 0.0, 'proportional'])
                for ref in q.get('kp') or []:
                    kid = _resolve(ref, pts, by_name)
                    if kid is None or kid not in marks_by_k:
                        warnings.append('%s 题%s：批改计划里的考点「%s」不在该题的考点清单里，按未关联考点计入' % (student, no, ref))
                        unresolved.append(str(ref))
                for ref in unresolved:
                    add_unlinked(ref, full / len(unresolved) if unresolved else 0.0, got / len(unresolved) if unresolved else 0.0, no, student)
            else:
                if not entry and not no_paper_note:
                    warnings.append('%s 题%s：不在 paper_kp.json 里（题号口径不一致或清单过期），改用批改计划自带的考点名' % (student, no))
                names = [str(x) for x in (q.get('kp') or [])]
                if not names:
                    warnings.append('%s 题%s：没有考点信息，失分无法归到考点' % (student, no))
                share_m, share_g = (full / len(names) if names else 0.0), (got / len(names) if names else 0.0)
                for ref in names:
                    kid = _resolve(ref, pts, by_name)
                    g = num(explicit.get(ref), None)
                    mode = 'explicit' if g is not None else 'names'
                    g = share_g if g is None else g
                    if kid:
                        alloc.append([kid, share_m, g, mode])
                    else:
                        unresolved.append(ref)
                        add_unlinked(ref, share_m, g, no, student)
            for kid, m, g, mode in alloc:
                b = bucket(kid)
                b['marks'] += m
                b['got'] += max(0.0, min(m, g))
                if mode == 'proportional':
                    b['proportional'] += 1
                if g < m - EPS:
                    if no not in b['questions']:
                        b['questions'].append(no)
                    if student not in b['papers']:
                        b['papers'].append(student)
            rows.append({'no': no, 'full': full, 'got': got, 'verdict': str(q.get('verdict') or ''),
                         'kp': [{'id': k, 'name': pts.get(k, {}).get('name', k), 'marks': m, 'got': g, 'mode': mode}
                                for k, m, g, mode in alloc],
                         'unresolved': unresolved})
        papers_out.append({'source': source, 'student': student, 'full_score': full_sum, 'total_score': got_sum,
                           'rate': (got_sum / full_sum) if full_sum else 0.0, 'questions': rows})
    if no_paper_note and markings:
        warnings.append('没有 paper_kp.json：全部按批改计划自带的考点名聚合，归入"未关联台账"（分数在考点间均摊，是近似值）')

    sec_name = {str(s.get('id')): str(s.get('name') or s.get('id')) for s in kp.get('sections', [])}
    deck_file = {str(d.get('id')): os.path.splitext(str(d.get('file') or d.get('id')))[0] for d in kp.get('decks', [])}
    kp_rows = []
    for kid, b in agg.items():
        p = pts.get(kid, {})
        rate = b['got'] / b['marks'] if b['marks'] else 0.0
        level = p.get('level', '常规')
        kp_rows.append({
            'id': kid, 'name': p.get('name', kid), 'section': p.get('section', ''), 'section_name': sec_name.get(str(p.get('section')), ''),
            'level': level, 'deck': p.get('deck', ''), 'deck_name': deck_file.get(str(p.get('deck')), ''),
            'pages': p.get('pages') or [], 'topic': p.get('topic', ''),
            'marks': round(b['marks'], 4), 'got': round(b['got'], 4), 'lost': round(b['marks'] - b['got'], 4),
            'rate': round(rate, 4), 'status': 'weak' if rate < weak - EPS else 'mastered' if rate >= mastered - EPS else 'review',
            'wrong_papers': len(b['papers']), 'questions': b['questions'],
            'priority': round((1.0 - rate) * LEVEL_WEIGHT.get(level, 0.7), 4),
            'estimated_split': b['proportional']})
    kp_rows.sort(key=lambda r: (-r['priority'], -r['lost'], r['id']))
    in_paper = set(agg)
    for q in paper.get('questions', []):
        in_paper.update(str(k['id']) for k in q.get('kp', []))
        in_paper.update(str(a) for a in q.get('aux', []))
    unlinked_rows = []
    for name, b in unlinked.items():
        unlinked_rows.append({'name': name, 'marks': round(b['marks'], 4), 'got': round(b['got'], 4),
                              'lost': round(b['marks'] - b['got'], 4),
                              'rate': round(b['got'] / b['marks'], 4) if b['marks'] else 0.0,
                              'questions': list(dict.fromkeys(b['questions'])), 'papers': list(dict.fromkeys(b['papers']))})
    unlinked_rows.sort(key=lambda r: (r['rate'], -r['lost']))
    totals = [p['total_score'] for p in papers_out]
    stats = {
        'schema': STATS_SCHEMA, 'generated': now(), 'exam': paper.get('exam') or kp.get('exam', ''),
        'paper_title': paper.get('paper_title', ''), 'full_score': paper.get('total_marks'),
        'thresholds': {'weak': weak, 'mastered': mastered},
        'papers': papers_out,
        'class': {'papers': len(papers_out), 'avg': round(sum(totals) / len(totals), 2) if totals else 0.0,
                  'max': max(totals) if totals else 0.0, 'min': min(totals) if totals else 0.0} if len(papers_out) > 1 else None,
        'kp': kp_rows,
        'untouched': [{'id': k, 'name': p.get('name', k)} for k, p in pts.items() if k not in in_paper],
        'unlinked': unlinked_rows, 'errors': errors, 'warnings': warnings}
    return stats


def stats_markdown(stats):
    verdict_icon = {'correct': '✓ 对', 'partial': '△ 部分对', 'wrong': '✗ 错'}
    papers = stats['papers']
    lines = []
    head = stats.get('paper_title') or stats.get('exam') or '本卷'
    if len(papers) == 1:
        p = papers[0]
        lines.append('逐题得分（%s）：总分 %s / %s（%.1f%%）' % (p['student'], fmt(p['total_score']), fmt(p['full_score']), p['rate'] * 100))
        lines.append('')
        lines.append('| 题号 | 满分 | 得分 | 判定 | 考点 |')
        lines.append('|---|---|---|---|---|')
        for q in p['questions']:
            names = '、'.join(k['name'] + {'proportional': '（估摊）', 'names': '（均摊）'}.get(k['mode'], '') for k in q['kp']) \
                or '、'.join(dict.fromkeys(q['unresolved'])) or '（无考点信息）'
            lines.append('| %s | %s | %s | %s | %s |' % (q['no'], fmt(q['full']), fmt(q['got']),
                                                        verdict_icon.get(q['verdict'], q['verdict'] or '-'), names))
        lines.append('')
    else:
        lines.append('各卷总分（%d 份）：平均 %s / %s' % (len(papers), fmt(stats['class']['avg']), fmt(stats.get('full_score'))))
        lines.append('')
        lines.append('| 学生卷 | 总分 | 满分 | 得分率 |')
        lines.append('|---|---|---|---|')
        for p in papers:
            lines.append('| %s | %s | %s | %.1f%% |' % (p['student'], fmt(p['total_score']), fmt(p['full_score']), p['rate'] * 100))
        lines.append('')
    lines.append('考点得分率（薄弱优先；排序分 = 失分率 × 层级权重，高频 1.0 / 重点 0.9 / 常规 0.7）')
    lines.append('')
    lines.append('| 考点 | 层级 | 得分率 | 失分 | 涉及题号 | 课件 | 状态 |')
    lines.append('|---|---|---|---|---|---|---|')
    status_text = {'weak': '薄弱', 'review': '待巩固', 'mastered': '保持'}
    for r in stats['kp']:
        where = ('%s %s' % (r['deck_name'], pages_text(r['pages']))).strip() if r['deck_name'] else pages_text(r['pages'])
        lines.append('| %s | %s | %s/%s（%.0f%%） | %s | %s | %s | %s |' % (
            r['name'], r['level'], fmt(r['got']), fmt(r['marks']), r['rate'] * 100, fmt(r['lost']),
            '、'.join(r['questions']) or '-', where or '-', status_text[r['status']]))
    for u in stats['unlinked']:
        rate = u['rate']
        state = '薄弱' if rate < stats['thresholds']['weak'] - EPS else '保持' if rate >= stats['thresholds']['mastered'] - EPS else '待巩固'
        lines.append('| %s（未关联台账） | - | %s/%s（%.0f%%） | %s | %s | - | %s |' % (
            u['name'], fmt(u['got']), fmt(u['marks']), rate * 100, fmt(u['lost']),
            '、'.join(u['questions']) or '-', state))
    if stats['untouched']:
        lines.append('')
        lines.append('台账里本卷未考的考点（%d）：%s' % (len(stats['untouched']), '、'.join(
            '%s %s' % (u['id'], u['name']) for u in stats['untouched'][:30]) + ('…' if len(stats['untouched']) > 30 else '')))
    return lines


def cmd_stats(work, marking_files, weak, mastered, quiet):
    try:
        kp = load_kp(work)
    except SystemExit:  # 只批改、没做 A 段：没有台账也能聚合，按批改计划里的考点名归入"未关联台账"
        kp = new_ledger(source='inferred')
        print('提示：没有 kp.json——按批改计划里的考点名聚合，归入"未关联台账"；督学建议无法指向课件页。')
    paper = None
    if os.path.isfile(os.path.join(work, 'paper_kp.json')):
        paper = read_json(os.path.join(work, 'paper_kp.json'))
        if paper.get('errors'):
            print('提示：paper_kp.json 带有未解决的错误，聚合结果可能不准：')
            for e in paper['errors']:
                print('  - ' + e)
    files = [os.path.abspath(f) for f in (marking_files or [])]
    if not files:
        files = find(work, ['marking.json', '*/marking.json', '*批改*.json', 'marking/*.json'])
    if not files:
        raise SystemExit('[kp] 在 %s 下没找到批改计划（marking.json）。C 段先判分并写 marking.json。' % work)
    stats = compute_stats([(f, read_json(f)) for f in files], paper, kp, weak, mastered)
    out = os.path.join(work, 'kp_stats.json')
    write_json(out, stats)
    print('kp_stats.json 已生成：%s（学生卷 %d 份 · 有分考点 %d · 未考考点 %d）'
          % (out, len(stats['papers']), len(stats['kp']), len(stats['untouched'])))
    for e in stats['errors']:
        print('错误：' + e)
    for w in stats['warnings'][:12]:
        print('提示：' + w)
    if not quiet:
        print()
        print('\n'.join(stats_markdown(stats)))
    return 1 if stats['errors'] else 0


# ---------------------------------------------------------------- D：下一轮命题重点与薄弱考点导图

ADVICE = {'weak': '加强：提高分值或换角度再考，先补课件再练',
          'review': '巩固：保持分值，针对错因加练',
          'mastered': '保持：维持常规覆盖，可轮换考查角度'}


def next_focus(stats):
    """失分聚合 -> 下一轮命题重点。只给方向与依据，不替 Agent 定具体分值。"""
    order = {'weak': 0, 'review': 1, 'mastered': 2}
    rows = [{'id': r['id'], 'name': r['name'], 'level': r['level'], 'status': r['status'], 'rate': r['rate'],
             'marks': r['marks'], 'lost': r['lost'], 'deck': r['deck'], 'pages': r['pages'],
             'questions': r['questions'], 'advice': ADVICE[r['status']]} for r in stats.get('kp', [])]
    rows.sort(key=lambda r: (order[r['status']], -r['lost'], r['id']))
    return {'schema': NEXT_SCHEMA, 'generated': now(), 'based_on': 'kp_stats.json', 'exam': stats.get('exam', ''),
            'thresholds': stats.get('thresholds'), 'points': rows, 'untouched': stats.get('untouched', [])}


def cmd_next(work, out):
    path = os.path.join(work, 'kp_stats.json')
    if not os.path.isfile(path):
        raise SystemExit('[kp] 没有 kp_stats.json：先运行  kp stats。')
    stats = read_json(path)
    focus = next_focus(stats)
    target = out or os.path.join(work, 'next_focus.json')
    write_json(target, focus)
    counts = {'weak': 0, 'review': 0, 'mastered': 0}
    for r in stats['kp']:
        counts[r['status']] = counts.get(r['status'], 0) + 1
    print('next_focus.json 已生成：%s' % target)
    print('下一轮命题重点：需加强 %d · 待巩固 %d · 已保持 %d · 本轮未考 %d'
          % (counts['weak'], counts['review'], counts['mastered'], len(stats.get('untouched', []))))
    return 0


def _weak_leaf(r):
    """导图叶子文本：★ 与玫红分支标薄弱，其余为考到且已掌握/待巩固的考点。"""
    text = '%s：%.0f%%（%s/%s）' % (r['name'], r['rate'] * 100, fmt(r['got']), fmt(r['marks']))
    if r['status'] == 'weak':
        text = '★ ' + text
        if r.get('questions'):
            text += '，失分题 ' + '、'.join(str(q) for q in r['questions'][:4])
    return text


def cmd_weakmap(work, stats_file, outdir):
    """把逐考点得分率画成课件知识导图（薄弱考点玫红分支 + ★），每个课件一张。
    用子技能 powerfocus_example 的 mm_engine 渲染，不需要课件文件本体；需要带 Pillow 的解释器。"""
    path = stats_file or os.path.join(work, 'kp_stats.json')
    if not os.path.isfile(path):
        raise SystemExit('[kp] 没有 kp_stats.json：先运行  kp stats。')
    stats = read_json(path)
    kp = load_kp(work)
    py = pillow_python()
    outdir = outdir or os.path.join(work, 'weakmap')
    os.makedirs(outdir, exist_ok=True)
    if py is None:
        print('本机没有可用的 Pillow（思维导图引擎需要）：pip install pillow，或改用自带 Pillow 的解释器'
              '（如 zcode-python）运行。本次跳过，不影响其余交付。')
        return 1
    runner = os.path.join(SCRIPTS, 'render_map.py')
    by_id = {r['id']: r for r in stats.get('kp', [])}
    made, skipped = [], []
    for deck in kp.get('decks', []):
        rows = [by_id[p['id']] for p in kp.get('points', []) if p.get('deck') == deck['id'] and p['id'] in by_id]
        if not rows:
            continue
        stem = os.path.splitext(str(deck.get('file') or deck['id']))[0]
        groups = OrderedDict()
        for r in sorted(rows, key=lambda r: (min(r['pages'] or [0]), r['id'])):
            groups.setdefault(r.get('topic') or '考点', []).append(r)
        weak_n = sum(1 for r in rows if r['status'] == 'weak')
        left, right = [], []  # mm_engine 约定：左侧叙事、右侧硬核；薄弱考点整体放右侧（玫红 + ★），其余左侧（灰蓝）
        for topic, items in groups.items():
            weak_items = [r for r in items if r['status'] == 'weak']
            ok_items = [r for r in items if r['status'] != 'weak']
            if weak_items:
                right.append(['★ ' + topic, 'e', [[_weak_leaf(r), []] for r in weak_items]])
            if ok_items:
                left.append([topic, 'g', [[_weak_leaf(r), []] for r in ok_items]])
        key = re.sub(r'[^\w\-一-龥]+', '_', stem).strip('_') or 'weakmap'
        spec = {'key': key, 'title': '薄弱考点分布', 'root': stem,
                'subtitle': '考到 %d 个考点 · 薄弱 %d · 依据 kp_stats.json（%s）'
                            % (len(rows), weak_n, stats.get('exam') or ''),
                'legend': '★ / 玫红 = 薄弱考点（得分率低于 %.0f%%） ｜ 灰蓝 = 已掌握或待巩固'
                          % (stats.get('thresholds', {}).get('weak', 0.6) * 100),
                'out': os.path.join(outdir, key + '.薄弱考点.png'),
                'left': left, 'right': right}
        spec_path = os.path.join(outdir, key + '.spec.json')
        write_json(spec_path, spec)
        rc, out, err = run([py, '-B', runner, spec_path], cwd=outdir, timeout=300)
        if rc == 0 and os.path.isfile(spec['out']):
            made.append(spec['out'])
        else:
            tail = (err or out).strip().splitlines()
            skipped.append('%s（渲染失败：%s）' % (deck.get('file', deck['id']), tail[-1][:100] if tail else '未知错误'))
    print('薄弱考点导图：%d 张已生成%s' % (len(made), '，目录 %s' % outdir if made else ''))
    for m in made:
        print('  ' + m)
    for s in skipped:
        print('  跳过 ' + s)
    return 0 if made else 1
