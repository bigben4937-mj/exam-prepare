# -*- coding: utf-8 -*-
"""重建自检夹具里的二进制文件：9 页合成课件（pptx）与示例学生卷（docx）。

仅开发/维护时运行，产物已随包提交，doctor 不依赖本脚本：
    python checks/make_fixtures.py            # 生成学生卷（只需 python-docx）
    python checks/make_fixtures.py --with-deck # 同时生成课件（另需 python-pptx；ZCode 里用 zcode-python 运行）
课件内容是自编的合成材料，不对应任何真实教材。
"""
import os
import sys

sys.dont_write_bytecode = True
HERE = os.path.dirname(os.path.abspath(__file__))
CHAIN = os.path.join(HERE, 'fixtures', 'chain')
COURSE = os.path.join(HERE, 'fixtures', 'courseware')
DECK = os.path.join(COURSE, '示例_数制与编码_教学课件.pptx')
STUDENT = os.path.join(CHAIN, '示例学生卷.docx')

SLIDES = [  # (版式, 标题, 正文行)
    ('cover', '计算机基础 示例课件', ['数制与编码 · 冯·诺依曼体系结构', '自检用合成课件']),
    ('content', '课程内容', ['一、数制与编码', '二、计算机系统结构']),
    ('content', '学习目标', ['掌握 基数与位权的概念', '掌握 二进制与十六进制的相互转换', '重点 冯·诺依曼体系结构的五大部件']),
    ('divider', '一、数制与编码', []),
    ('content', '基数与位权', ['基数：进位计数制中所用数码的个数。', '位权：数码所在位置对应的权值，例如 (1011)₂ 中最高位的位权是 2³。']),
    ('content', '二进制与十六进制的转换', ['以小数点为界，每 4 位二进制数为一组，对应一位十六进制数。', '例：1011 → B，1010 1101 → AD。']),
    ('divider', '二、计算机系统结构', []),
    ('content', '冯·诺依曼体系结构', ['计算机由运算器、控制器、存储器、输入设备、输出设备五大部分组成。',
                                   '采用二进制表示数据和指令，程序存储、程序控制。']),
    ('content', '本章小结', ['位权 = 基数的位序号次幂', '4 位二进制数 = 1 位十六进制数', '五大部件：运算器、控制器、存储器、输入设备、输出设备']),
]

STUDENT_PARAS = [  # (文本, 是否加粗, 字号)
    ('计算机基础 示例检测卷', True, 16),
    ('满分 20 分　时间 30 分钟　姓名________　学号________', False, 12),
    ('一、单项选择题（每小题 3 分，共 6 分）', False, 12),
    ('1．二进制数 1011.01(2) 对应的十进制值是（　）', False, 12),
    ('A．11.25　　B．11.5　　C．10.25　　D．11.125', False, 12),
    ('学生答案：D', False, 12),
    ('2．把二进制数 1010 1101 写成十六进制数，正确的是（　）', False, 12),
    ('A．AD　　B．A3　　C．8D　　D．2D', False, 12),
    ('学生答案：B', False, 12),
    ('二、填空题（每小题 4 分，共 4 分）', False, 12),
    ('3．冯·诺依曼体系结构中，计算机由运算器、控制器、＿＿＿＿、输入设备和输出设备五大部分组成。', False, 12),
    ('学生答案：控制器', False, 12),
    ('三、解答题（共 10 分。解答应写出文字说明、演算步骤。）', False, 12),
    ('4．（5 分）把二进制数 101101.11(2) 转换为十六进制数，写出步骤。', False, 12),
    ('学生作答：整数部分 0010 1101 → 2D，小数部分 11 → 3，所以结果为 2D.3。', False, 12),
    ('5．（5 分）简述冯·诺依曼体系结构的基本思想，并写出它的五大部件。', False, 12),
    ('学生作答：采用二进制存储程序；五大部件为运算器、控制器、存储器、输入设备、输出设备。', False, 12),
]


def make_student():
    from docx import Document
    from docx.oxml.ns import qn
    from docx.shared import Pt
    doc = Document()
    for text, bold, size in STUDENT_PARAS:
        p = doc.add_paragraph()
        run = p.add_run(text)
        run.font.name = '宋体'
        run._element.rPr.rFonts.set(qn('w:eastAsia'), '宋体')
        run.font.size = Pt(size)
        run.font.bold = bold
    doc.save(STUDENT)
    print('学生卷 ->', STUDENT)


def make_deck():
    from pptx import Presentation
    from pptx.util import Pt
    prs = Presentation()
    for kind, title, lines in SLIDES:
        layout = prs.slide_layouts[0] if kind == 'cover' else prs.slide_layouts[5] if kind == 'divider' else prs.slide_layouts[1]
        slide = prs.slides.add_slide(layout)
        slide.shapes.title.text = title
        if kind == 'cover':
            slide.placeholders[1].text = lines[0]
        elif kind == 'divider':
            for run in slide.shapes.title.text_frame.paragraphs[0].runs:
                run.font.size = Pt(44)
        elif lines:
            slide.placeholders[1].text = lines[0]
            for line in lines[1:]:
                slide.placeholders[1].text_frame.add_paragraph().text = line
    prs.save(DECK)
    print('课件 ->', DECK, '（%d 页）' % len(prs.slides))


if __name__ == '__main__':
    os.makedirs(COURSE, exist_ok=True)
    os.makedirs(CHAIN, exist_ok=True)
    make_student()
    if '--with-deck' in sys.argv:
        make_deck()
