# -*- coding: utf-8 -*-
r"""蓝图等 JSON 的宽容读取：修掉 LaTeX 带进 JSON 的反斜杠问题。

用法： python jsonfix.py blueprint.json             # 只诊断，不改文件
      python jsonfix.py blueprint.json --write      # 原地改写为规范 JSON（先留 .bak）
      python jsonfix.py blueprint.json -o ok.json   # 写到新文件

两种损坏，处理不同：
1. 非法转义（JSON 里写了单反斜杠的 \root、\times，或 \u 后面不是 4 位十六进制）：JSON 解析直接报错。
   本脚本把这类反斜杠补成双写，其余合法转义与成对的 \\ 不动。
2. 合法但已被吃掉的转义（JSON 里写单反斜杠的 \frac → 换页符 + rac，\alpha → 响铃 + lpha）：
   JSON 解析不报错，内容却坏了。解析后把字符串里的响铃/退格/纵表/换页/ESC 五种控制字符还原成
   以 \a \b \v \f \e 开头的命令。\n \r \t 可能是真实换行，不自动改。
写 JSON 时 LaTeX 一律用双反斜杠（"\\frac{a}{b}"）；Bash heredoc 会吃反斜杠，含 LaTeX 的文件用文件工具写。
"""
import argparse
import json
import os
import re
import sys

VALID_NEXT = '"\\/bfnrt'
HEX4 = re.compile(r'[0-9a-fA-F]{4}')
CONTROL_RESTORE = {'\x07': '\\a', '\x08': '\\b', '\x0b': '\\v', '\x0c': '\\f', '\x1b': '\\e'}
BS = chr(92)


def repair_text(text):
    """补全非法反斜杠转义。返回 (修好的文本, [片段, …])；合法 JSON 原样返回。"""
    out, fixes, i, n = [], [], 0, len(text)
    while i < n:
        ch = text[i]
        if ch == BS and i + 1 < n:
            nxt = text[i + 1]
            if nxt in VALID_NEXT and nxt != 'u':
                out.append(text[i:i + 2])
                i += 2
                continue
            if nxt == 'u' and HEX4.match(text, i + 2):
                out.append(text[i:i + 6])
                i += 6
                continue
            fixes.append(text[max(0, i - 12):i + 14].replace('\n', ' '))
            out.append(BS * 2 + nxt)
            i += 2
            continue
        out.append(ch)
        i += 1
    return ''.join(out), fixes


def _restore_string(text, where, fixes):
    if not any(c in text for c in CONTROL_RESTORE):
        return text
    new = ''.join(CONTROL_RESTORE.get(c, c) for c in text)
    fixes.append('%s: %r -> %r' % (where, text[:40], new[:40]))
    return new


def restore_controls(data, path='', fixes=None):
    """把字符串里五种控制字符还原成 LaTeX 命令（就地修改 data，返回修复说明列表）。"""
    fixes = [] if fixes is None else fixes
    if isinstance(data, dict):
        for k, v in data.items():
            if isinstance(v, str):
                data[k] = _restore_string(v, '%s.%s' % (path, k), fixes)
            else:
                restore_controls(v, '%s.%s' % (path, k), fixes)
    elif isinstance(data, list):
        for i, v in enumerate(data):
            if isinstance(v, str):
                data[i] = _restore_string(v, '%s[%d]' % (path, i), fixes)
            else:
                restore_controls(v, '%s[%d]' % (path, i), fixes)
    return fixes


def loads_lenient(text):
    """宽容解析。返回 (data, 说明列表)；修不好时抛 JSONDecodeError（原始行号）。"""
    notes = []
    try:
        data = json.loads(text)
    except json.JSONDecodeError as first:
        fixed, fixes = repair_text(text)
        if not fixes:
            raise
        try:
            data = json.loads(fixed)
        except json.JSONDecodeError:
            raise first
        notes.append('非法转义 %d 处已补全（如 …%s…）' % (len(fixes), fixes[0]))
    fixes = restore_controls(data)
    if fixes:
        notes.append('被吃掉的 LaTeX 命令 %d 处已还原（%s）' % (len(fixes), fixes[0]))
    return data, notes


def load_lenient(path):
    """读 JSON 文件：返回 (data, 说明列表)。BOM 自动处理。"""
    with open(path, encoding='utf-8-sig') as f:
        return loads_lenient(f.read())


def dump(data):
    return json.dumps(data, ensure_ascii=False, indent=2) + '\n'


def main():
    for stream in (sys.stdout, sys.stderr):
        if hasattr(stream, 'reconfigure'):
            stream.reconfigure(encoding='utf-8', errors='replace')
    ap = argparse.ArgumentParser(description='诊断/修复 JSON 里的 LaTeX 反斜杠问题')
    ap.add_argument('json_file')
    ap.add_argument('-o', '--out', help='写到这个文件（缺省不写）')
    ap.add_argument('--write', action='store_true', help='原地改写（先留 .bak）')
    args = ap.parse_args()
    path = os.path.abspath(args.json_file)
    with open(path, encoding='utf-8-sig') as f:
        text = f.read()
    try:
        data, notes = loads_lenient(text)
    except json.JSONDecodeError as error:
        print('FAIL 无法解析 %s 第 %d 行第 %d 列：%s' % (path, error.lineno, error.colno, error.msg))
        print(r'提示：多半是 LaTeX 少写了一个反斜杠；用文件工具（不要用 heredoc）改成 \\frac 这种双反斜杠形式。')
        return 1
    if not notes:
        print('OK %s 可正常解析，无需修复。' % path)
    else:
        print('FIXED %s' % path)
        for note in notes:
            print('  - ' + note)
    target = args.out or (path if args.write else None)
    if target:
        if os.path.abspath(target) == path and os.path.exists(path):
            with open(path + '.bak', 'w', encoding='utf-8') as f:
                f.write(text)
        with open(target, 'w', encoding='utf-8') as f:
            f.write(dump(data))
        print('已写入 %s' % os.path.abspath(target))
    return 0


if __name__ == '__main__':
    sys.exit(main())
