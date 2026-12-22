"""双卷 CLI 回归：真实生成、打开并交付两套成品，失败不能留下半套。"""
import argparse
from pathlib import Path
import shutil
import subprocess
import sys
import tempfile
from zipfile import ZipFile
from xml.etree import ElementTree

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / 'scripts'))
from ep_core import read_json, write_json
from ep_pair import FORMS, PRODUCTS


def invoke(*args, ok=True):
    result = subprocess.run([sys.executable, '-B', str(ROOT / 'scripts/exam_prepare.py'), *map(str, args)],
                            capture_output=True, encoding='utf-8')
    if (result.returncode == 0) != ok:
        raise AssertionError(result.stdout + result.stderr)


def exercise(base, render=False):
    work, source = base / 'work', base / 'source'
    source.mkdir()
    invoke('init', '--work', work, '--source', source, '--entry', 'paper', '--name', '数制测验')
    fixture = ROOT / 'checks/fixtures/chain'
    shutil.copy2(fixture / 'kp.json', work / 'kp.json')

    def pair(action, ok=True):
        invoke('pair', action, '--work', work, ok=ok)
    pair('prepare')
    for form in FORMS:
        hard = form == '提高卷'
        stem = ('某字节高、低两组四位的数值和为 16，高组比低组大 4。互换两组后，字节的十进制值是多少？'
                if hard else '十六进制数 A 对应哪个四位二进制数？')
        solution = ('由 h+l=16、h−l=4 得 h=10、l=6。交换后是 6A，按位权计算 6×16+10=106。'
                    if hard else 'A 表示十进制的 10，由 10=8+2 得 1010。')
        q = {'id': '1', 'type': '单项选择题', 'marks': 4, 'estimated_minutes': 3 if hard else 1,
             'stem': stem, 'options': ['166', '106', '160', '96'] if hard else ['1001', '1011', '1010', '1100'],
             'answer': 'B' if hard else 'C', 'solution': solution, 'answer_spaces': [],
             'units': [{'id': '1', 'marks': 4, 'difficulty': '难' if hard else '易',
                        'topic_scores': {'数制与编码': 4}, 'kp_scores': {'K01': 2, 'K02': 2} if hard else {'K02': 4},
                        'rubric': [{'criterion': '选出 ' + ('B' if hard else 'C'), 'marks': 4}]}]}
        if hard:
            q['integration'] = '用两组四位的数值约束恢复字节，交换两组后再按位权换算。'
        bp = {'total_marks': 4, 'duration_minutes': 5, 'allowed_topics': ['数制与编码'],
              'meta': {'paper_title': '数制测验 · ' + form}, 'questions': [q]}
        write_json(work / form / 'blueprint.json', bp)
    pair('check')
    pair('build')
    if render:
        for form in FORMS:
            folder = work / form
            subprocess.run([sys.executable, '-B', str(ROOT / 'scripts/docx_render.py'),
                            *[str(folder / f) for f in PRODUCTS[:2]], '--outdir', str(folder / 'preview')], check=True)
    pair('deliver')
    delivered, = source.iterdir()
    for form in FORMS:
        out = delivered / form
        wanted = set(PRODUCTS)
        if render:
            wanted.update(('试题卷.pdf', '答案与评分标准.pdf'))
        assert {f.name for f in out.iterdir()} == wanted
        q = read_json(work / form / 'blueprint.json')['questions'][0]
        for filename, include, exclude in [(PRODUCTS[0], q['stem'], q['solution']), (PRODUCTS[1], q['solution'], None)]:
            with ZipFile(out / filename) as z:
                text = ''.join(ElementTree.fromstring(z.read('word/document.xml')).itertext())
            assert include in text and (not exclude or exclude not in text)
    hardpath = work / '提高卷/blueprint.json'
    hard = read_json(hardpath)
    original = hardpath.read_bytes()
    for changed in ('stem', 'difficulty', 'integration', 'solution'):
        q = hard['questions'][0]
        if changed == 'stem':
            q['stem'] = read_json(work / '基础卷/blueprint.json')['questions'][0]['stem']
        elif changed == 'difficulty':
            q['units'][0]['difficulty'] = '易'
        elif changed == 'integration':
            del q['integration']
        else:
            q['solution'] += '结论为第二项。'
        write_json(hardpath, hard)
        pair('deliver', ok=False)
        assert list(source.iterdir()) == [delivered]
        hardpath.write_bytes(original)
        hard = read_json(hardpath)
    (work / '提高卷' / PRODUCTS[1]).unlink()
    pair('deliver', ok=False)
    assert list(source.iterdir()) == [delivered]


if __name__ == '__main__':
    p = argparse.ArgumentParser()
    p.add_argument('--render', action='store_true')
    p.add_argument('--work', type=Path, help='保留试组文件的空目录')
    args = p.parse_args()
    if args.work:
        args.work.mkdir(parents=True, exist_ok=True)
        if any(args.work.iterdir()):
            p.error('--work 须为空目录')
        exercise(args.work, args.render)
    else:
        with tempfile.TemporaryDirectory() as tmp:
            exercise(Path(tmp), args.render)
    print('双卷端到端自检通过')
