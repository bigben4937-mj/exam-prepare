# -*- coding: utf-8 -*-
"""exam-prepare 的统一入口：运行前自检、全链路状态、考点台账与各阶段交接。

    python exam_prepare.py doctor [--quick] [--fix] [--json]      运行前自检（每次任务开始先跑这个）
    python exam_prepare.py init   --work 工作目录 [--name 考试名] [--source 源文件夹] [--entry full|paper|marking]
    python exam_prepare.py deck   --work 工作目录 --deck 课件      A 段：课件全文提取（存 courseware/<课件名>.txt）
    python exam_prepare.py status --work 工作目录 [--json]          逐段核对交接物，印出下一步
    python exam_prepare.py kp skeleton --work 工作目录 [--digest 摘要文件…] [--force]   A 段：考点摘要 → 考点台账骨架
    python exam_prepare.py kp show     --work 工作目录                                   A 段：看台账
    python exam_prepare.py kp apply    --work 工作目录 补丁.json                          A 段：批量修改台账
    python exam_prepare.py kp export   --work 工作目录 [--blueprint 蓝图]                  B 段：蓝图 → paper_kp.json
    python exam_prepare.py kp xlsx     --work 工作目录 [--out 考点清单.xlsx]                B 段：出考点清单
    python exam_prepare.py kp stats    --work 工作目录 [marking.json…] [--weak 0.6] [--mastered 0.8] [--quiet]  C→D：失分聚合
    python exam_prepare.py kp next     --work 工作目录                                   D 段：下一轮命题重点
    python exam_prepare.py kp weakmap  --work 工作目录 [--outdir 目录]                     D 段：薄弱考点导图（失分考点高亮，可选）
    python exam_prepare.py deliver paper|marking --work 工作目录 [--source 源文件夹]      成品放进源文件夹的新建目录

分工：A 精读课件全文提炼考点不命题（powerfocus_example）→ B 命题出卷出考点清单不判分（exam-paper-word-edit）
      → C 判分与红色回写不写学习建议（paper-marker）→ D 用失分聚合写督学建议（exam-prepare）。
子技能的脚本仍按各自 SKILL.md 直接调用；本入口只管跨阶段的交接物。
"""
import argparse
import os
import sys

sys.dont_write_bytecode = True  # 不在技能目录里留 __pycache__（必须在导入 ep_core 前设，否则它自己的 .pyc 仍会落盘）
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from ep_core import JSON_NOTES, VERSION, utf8_stdio  # noqa: E402
import ep_chain  # noqa: E402
import ep_doctor  # noqa: E402
import ep_kp  # noqa: E402
import ep_pair  # noqa: E402


def build_parser():
    ap = argparse.ArgumentParser(prog='exam-prepare', description='考试全流程：课件→考点→试卷→阅卷→督学建议')
    ap.add_argument('--version', action='version', version='exam-prepare ' + VERSION)
    sub = ap.add_subparsers(dest='cmd', required=True)

    d = sub.add_parser('doctor', help='运行前自检：逐个子技能真实跑一遍，印出分工与结论')
    d.add_argument('--quick', action='store_true', help='跳过导图绘制与 Word 渲染（快，但不算完整检查）')
    d.add_argument('--fix', action='store_true', help='缺依赖时用随包 wheels/ 离线安装（不联网）')
    d.add_argument('--json', action='store_true', help='输出 JSON')

    i = sub.add_parser('init', help='建立全链路工作目录')
    i.add_argument('--work', required=True)
    i.add_argument('--name', default='', help='考试名（缺省取工作目录名）')
    i.add_argument('--source', default='', help='课件或试卷所在的源文件夹（成品交付到这里的新建目录）')
    i.add_argument('--entry', choices=ep_chain.ENTRIES, default='full',
                   help='full 课件→…→督学全链路；paper 只出卷；marking 只批改与督学')

    k = sub.add_parser('deck', help='A 段：课件全文提取，存 courseware/<课件名>.txt（老版 .ppt 自动走二进制提取并过滤母版噪声）')
    k.add_argument('--work', required=True)
    k.add_argument('--deck', required=True, help='课件文件（.pptx / .ppt / .pptm / .ppsx）')

    s = sub.add_parser('status', help='逐段核对交接物并给出下一步')
    s.add_argument('--work', required=True)
    s.add_argument('--json', action='store_true')

    v = sub.add_parser('deliver', help='把成品复制到源文件夹下新建的交付目录（不覆盖、不动其他文件）')
    v.add_argument('kind', choices=('paper', 'marking'))
    v.add_argument('--work', required=True)
    v.add_argument('--source', default='')

    pair = sub.add_parser('pair', help='组基础卷与提高卷，共用台账、分卷校验和交付')
    pair.add_argument('action', choices=('prepare', 'check', 'build', 'deliver'))
    pair.add_argument('--work', required=True, help='含共享 kp.json 的工作目录')
    pair.add_argument('--source', help='双卷成品的交付位置（默认沿用 init 的源文件夹）')

    k = sub.add_parser('kp', help='考点台账与阶段间交接')
    ksub = k.add_subparsers(dest='kcmd', required=True)
    p = ksub.add_parser('skeleton', help='考点摘要（digest）→ 考点台账骨架（考点带 K 号与课件页）')
    p.add_argument('--work', required=True)
    p.add_argument('--digest', nargs='*', default=[], help='考点摘要文件；缺省找 courseware/*.digest.md')
    p.add_argument('--force', action='store_true', help='覆盖已有的 kp.json')
    p.add_argument('--exam', default='')
    p = ksub.add_parser('show', help='以表格印出考点台账')
    p.add_argument('--work', required=True)
    p = ksub.add_parser('apply', help='按补丁批量修改台账')
    p.add_argument('--work', required=True)
    p.add_argument('patch')
    p = ksub.add_parser('export', help='最终蓝图 → paper_kp.json（题号↔考点↔分值）')
    p.add_argument('--work', required=True)
    p.add_argument('--blueprint', default='')
    p = ksub.add_parser('xlsx', help='出考点清单.xlsx')
    p.add_argument('--work', required=True)
    p.add_argument('--out', default='')
    p = ksub.add_parser('stats', help='批改计划 → 逐考点失分聚合 kp_stats.json，并印出两张表')
    p.add_argument('--work', required=True)
    p.add_argument('marking', nargs='*', default=[])
    p.add_argument('--weak', type=float, default=0.6, help='得分率低于此值为薄弱（缺省 0.6）')
    p.add_argument('--mastered', type=float, default=0.8, help='得分率不低于此值为保持（缺省 0.8）')
    p.add_argument('--quiet', action='store_true', help='只写 JSON，不印表')
    p = ksub.add_parser('next', help='失分聚合 → 下一轮命题重点 next_focus.json')
    p.add_argument('--work', required=True)
    p.add_argument('--out', default='')
    p = ksub.add_parser('weakmap', help='把逐考点得分率画成薄弱考点导图（★ 玫红高亮）；需要带 Pillow 的解释器')
    p.add_argument('--work', required=True)
    p.add_argument('--stats', default='')
    p.add_argument('--outdir', default='')
    return ap


def dispatch(args):
    if args.cmd == 'doctor':
        return ep_doctor.print_report(ep_doctor.run_doctor(quick=args.quick, do_fix=args.fix), as_json=args.json)
    if args.cmd == 'init':
        return ep_chain.cmd_init(args.work, args.name, args.source, args.entry)
    if args.cmd == 'status':
        return ep_chain.cmd_status(args.work, as_json=args.json)
    if args.cmd == 'deliver':
        return ep_chain.cmd_deliver(args.work, args.kind, args.source)
    if args.cmd == 'deck':
        return ep_chain.cmd_deck(args.work, args.deck)
    if args.cmd == 'pair':
        return ep_pair.command(args.action, args.work, args.source)
    work = os.path.abspath(args.work)
    if args.kcmd == 'skeleton':
        return ep_kp.cmd_skeleton(work, args.digest, args.force, args.exam) or 0
    if args.kcmd == 'show':
        kp = ep_kp.load_kp(work)
        print('\n'.join(ep_kp.show_lines(kp)))
        return 0
    if args.kcmd == 'apply':
        return ep_kp.cmd_apply(work, args.patch)
    if args.kcmd == 'export':
        return ep_kp.cmd_export(work, args.blueprint)
    if args.kcmd == 'xlsx':
        return ep_kp.cmd_xlsx(work, args.out)
    if args.kcmd == 'stats':
        return ep_kp.cmd_stats(work, args.marking, args.weak, args.mastered, args.quiet)
    if args.kcmd == 'next':
        return ep_kp.cmd_next(work, args.out)
    if args.kcmd == 'weakmap':
        return ep_kp.cmd_weakmap(work, args.stats, args.outdir)
    return 2


def main(argv=None):
    utf8_stdio()
    args = build_parser().parse_args(argv)
    try:
        code = dispatch(args)
    except SystemExit as error:  # 子模块用 SystemExit 传一句话消息：原样印出，不带堆栈
        print(str(error))
        return 1
    for note in JSON_NOTES[:3]:
        print('提示：' + note)
    return code or 0


if __name__ == '__main__':
    sys.exit(main())
