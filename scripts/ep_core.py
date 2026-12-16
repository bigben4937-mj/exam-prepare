# -*- coding: utf-8 -*-
"""exam-prepare 各脚本共用的底层：路径、UTF-8 输出、子进程、宽容 JSON、子技能脚本加载、依赖回退。"""
import importlib
import importlib.util
import os
import subprocess
import sys

sys.dont_write_bytecode = True  # 不在技能目录里留 __pycache__

VERSION = '1.1.0'
ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
SCRIPTS = os.path.join(ROOT, 'scripts')
VENDOR = os.path.join(ROOT, 'vendor')
WHEELS = os.path.join(ROOT, 'wheels')
FIXTURES = os.path.join(ROOT, 'checks', 'fixtures')
SKILLS = os.path.join(ROOT, 'skills')
SUBS = ('powerfocus_example', 'exam-paper-word-edit', 'paper-marker')
FIX_HINT = 'python "%s" doctor --fix' % os.path.join(SCRIPTS, 'exam_prepare.py').replace('\\', '/')
JSON_NOTES = []  # 宽松读取时的修复说明，由调用方决定是否展示


def sub_dir(name):
    return os.path.join(SKILLS, name)


def sub_script(name, filename):
    return os.path.join(SKILLS, name, 'scripts', filename)


def utf8_stdio():
    """任何宿主一律 UTF-8 输出，写不出的字符替换掉（中文 Windows 的管道默认是 GBK）。"""
    for stream in (sys.stdout, sys.stderr):
        if hasattr(stream, 'reconfigure'):
            try:
                stream.reconfigure(encoding='utf-8', errors='replace')
            except (ValueError, OSError):
                pass


def use_vendor():
    """把随包 vendor/ 放到 sys.path 末尾：环境里已装的包优先，vendor 只做兜底。"""
    if os.path.isdir(VENDOR) and VENDOR not in sys.path:
        sys.path.append(VENDOR)


def ensure(module):
    """导入第三方包；环境里没有就回退到随包 vendor/，仍没有则给出修复指令。"""
    try:
        return importlib.import_module(module)
    except ImportError:
        use_vendor()
        try:
            return importlib.import_module(module)
        except ImportError:
            raise SystemExit('[exam-prepare] 缺依赖 %s：运行  %s  （或 pip install -r "%s"）'
                             % (module, FIX_HINT, os.path.join(ROOT, 'requirements.txt').replace('\\', '/')))


def run(cmd, cwd=None, timeout=120, env=None):
    """跑子进程，返回 (返回码, stdout, stderr)；超时返回 (None, '', 'timeout')。输出一律按 UTF-8 解。"""
    full = dict(os.environ)
    full['PYTHONIOENCODING'] = 'utf-8'
    full['PYTHONDONTWRITEBYTECODE'] = '1'
    if env:
        full.update(env)
    try:
        r = subprocess.run(cmd, cwd=cwd, capture_output=True, timeout=timeout, env=full)
    except subprocess.TimeoutExpired:
        return None, '', 'timeout after %ss' % timeout
    except OSError as error:
        return None, '', str(error)
    return r.returncode, r.stdout.decode('utf-8', 'replace'), r.stderr.decode('utf-8', 'replace')


_EXT = {}


def load_script(name, sub=None, filename=None):
    """把子技能的脚本当模块加载（pf、check_blueprint、answer_space、word_components），同名只加载一次。"""
    key = 'ep_ext_' + name
    if key in sys.modules:
        return sys.modules[key]
    path = os.path.join(SKILLS, sub, 'scripts', filename or (name + '.py'))
    if not os.path.isfile(path):
        raise SystemExit('[exam-prepare] 找不到子技能脚本 %s（技能包不完整？重新安装 exam-prepare）' % path)
    spec = importlib.util.spec_from_file_location(key, path)
    module = importlib.util.module_from_spec(spec)
    sys.modules[key] = module
    folder = os.path.dirname(path)
    if folder not in sys.path:  # 子技能脚本之间是同目录导入（word_components → answer_space）
        sys.path.append(folder)
    spec.loader.exec_module(module)
    return module


def read_json(path, quiet=True):
    """宽容读 JSON（见 jsonfix.py）；修复说明收进 JSON_NOTES。"""
    import jsonfix
    data, notes = jsonfix.load_lenient(path)
    for note in notes:
        entry = '%s: %s' % (os.path.basename(path), note)
        if entry not in JSON_NOTES:
            JSON_NOTES.append(entry)
    return data


def write_json(path, data):
    import jsonfix
    parent = os.path.dirname(os.path.abspath(path))
    if parent:
        os.makedirs(parent, exist_ok=True)
    with open(path, 'w', encoding='utf-8') as f:
        f.write(jsonfix.dump(data))
    return os.path.abspath(path)


def num(value, default=None):
    """转为有限浮点数；bool、空串、非数字返回 default。"""
    if isinstance(value, bool):
        return default
    try:
        x = float(value)
    except (TypeError, ValueError):
        return default
    return x if x == x and abs(x) != float('inf') else default


def fmt(x):
    """分值的显示形式：整数不带小数点，否则最多两位小数。"""
    x = num(x, 0.0)
    return str(int(round(x))) if abs(x - round(x)) < 1e-9 else ('%.2f' % x).rstrip('0').rstrip('.')


def find(workdir, patterns):
    """workdir 下按多个通配符找文件，返回去重并排序后的绝对路径列表。"""
    import glob
    out = []
    for pattern in patterns:
        for path in glob.glob(os.path.join(workdir, pattern)):
            if os.path.isfile(path) and os.path.abspath(path) not in out:
                out.append(os.path.abspath(path))
    return sorted(out)


def today():
    import datetime
    return datetime.datetime.now().strftime('%Y-%m-%d')


def pillow_python():
    """找一台带 Pillow 的解释器：当前解释器优先，其次 zcode-python / py / python3。
    思维导图引擎（mm_engine）需要 Pillow；找到返回可执行路径，找不到返回 None。"""
    import shutil
    candidates = [sys.executable] + [shutil.which(name) for name in ('zcode-python', 'py', 'python3', 'python')]
    for exe in candidates:
        if not exe:
            continue
        rc, _out, _err = run([exe, '-c', 'import PIL'], timeout=60)
        if rc == 0:
            return exe
    return None


def now():
    import datetime
    return datetime.datetime.now().strftime('%Y-%m-%d %H:%M')
