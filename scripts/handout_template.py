# -*- coding: utf-8 -*-
"""Handout content template for c-handouts-generator.

Copy this file to <workspace>/work/handout_content.py, replace the
【...】 placeholders with the actual chapter content, then run:

    python build_handout.py --content handout_content.py --out ...docx

The template deliberately contains a complete 0-11 skeleton so the model
does not forget the pedagogical parts (diagnostic, errors, classroom,
exercises, answers, checklist). Replace text; keep the section order.
"""
from pathlib import Path

from docx_helpers import Handout, NAVY, BLUE, TEAL, ORANGE, RED, GRAY, WHITE

# ---------------------------------------------------------------------------
# 1. Metadata: change these first
# ---------------------------------------------------------------------------
META = {
    "title": "C07 数组 · 预习讲义",          # 【填写】
    "subject": "C 程序设计及实验基础",       # 【填写】
    "code": "C07",                            # 【填写】
    "topic": "数组",                          # 【填写】
    "subtitle": "从“存一批数”到“用算法处理一批数”",  # 【填写】
    "keywords": "C语言, 数组, 字符串, 排序, 查找, 双指针",
}

FIG = Path(__file__).resolve().parent / "figures"   # optional: put redrawn PNGs here


# ---------------------------------------------------------------------------
# 2. Small helpers
# ---------------------------------------------------------------------------
def cover(h: Handout):
    h.P("C 程序设计及实验基础  ·  课程讲义系列", indent=False, size=11, color=GRAY, before=30, after=2)
    h.P(f"**{META['code']}**", indent=False, size=72, color=BLUE, after=0)
    h.P(f"**{META['topic']}**", indent=False, size=46, color=NAVY, after=2)
    h.P(META["subtitle"], indent=False, size=18, color=TEAL, after=4)
    h.P("一维数组  ·  二维数组  ·  字符数组与字符串  ·  排序 / 查找 / 双指针",
        indent=False, size=12, color=GRAY, after=6)
    h.P("预习讲义  ·  可配合课堂 PPT 使用", indent=False, size=12.5, color=ORANGE, after=16)

    h.TABLE(
        ["课前 25–35 min 预习", "课中对照 PPT 使用", "课后 45–60 min 自测"],
        [["读知识地图 + 完成诊断", "跟住例题 + 完成课堂任务", "做分层练习 + 对答案"]],
        widths=[5.3, 5.3, 5.3],
        font_size=9.5,
        align_center=[0, 1, 2],
    )
    h.BOX("使用说明", [
        "本讲义按“预习—听课—复盘”设计；第一遍先建立地图，不要逐字背代码。",
        "标记说明：★ 重点、⚠ 易错、○ 盲点、▶ 例题、✎ 练习。",
    ], "note")


def front(h: Handout):
    h.H1("写在前面：这本讲义怎么用", page_break=True)
    h.P("【用 2–3 句话说明本章在课程中的位置、先修知识、为什么难。】")
    h.TABLE(
        ["阶段", "建议时间", "做什么"],
        [
            ["课前", "25–35 min", "读知识地图和重点/难点/盲点；完成课前诊断；通读第 1–5 节。"],
            ["课中", "随课堂", "对照 PPT 小节，在“课堂随手记”记边界和易错点；完成 3 分钟任务。"],
            ["课后", "45–60 min", "先做 A–C，再选 D–F；对答案时写错因。"],
            ["考前", "20 min", "只看第 6 节易错总表、第 11 节自查清单、自己标红的代码。"],
        ],
        widths=[1.8, 2.6, 12.2],
        font_size=8.8,
        align_center=[0, 1],
    )


def objectives(h: Handout):
    h.H1("学习目标与知识地图")
    h.P("学完本章，你应该能够：")
    h.N([
        "【目标 1：能用自己的话解释核心概念，并画图。】",
        "【目标 2：能正确写出定义/初始化/引用，并说明边界。】",
        "【目标 3：能实现本章核心算法，并说清前提和复杂度。】",
        "【目标 4：能读懂并修改典型错误代码。】",
        "【目标 5：能把本章知识用于一个小型完整程序。】",
        "【目标 6：能说出本章与后续章节的联系。】",
    ])
    h.H2("知识地图")
    h.TABLE(
        ["主线", "核心问题", "关键工具", "常见落点"],
        [
            ["【主线 1】", "【问题】", "【语法/工具】", "【题型】"],
            ["【主线 2】", "【问题】", "【语法/工具】", "【题型】"],
        ],
        widths=[2.8, 5.2, 4.4, 4.2],
        font_size=9.0,
        first_col_bold=True,
    )
    h.H2("重点、难点、盲点")
    h.TABLE(
        ["层级", "内容", "为什么重要 / 为什么会错"],
        [
            ["★ 重点", "【核心概念/算法】", "【原因】"],
            ["▲ 难点", "【最容易卡住的地方】", "【原因】"],
            ["○ 盲点", "【老师不一定反复讲，但一错就全错】", "【原因】"],
        ],
        widths=[2.2, 6.6, 7.8],
        font_size=8.8,
        first_col_bold=True,
    )


def diagnostic(h: Handout):
    h.H1("0  课前诊断：5 分钟，不查书")
    h.N([
        "【诊断 1：一个概念辨析】",
        "【诊断 2：一个初始化/边界题】",
        "【诊断 3：一个代码输出题】",
        "【诊断 4：一个算法前提题】",
        "【诊断 5：一个易错判断题】",
    ])
    h.BOX("诊断答案", [
        "1. 【答案】",
        "2. 【答案】",
        "3. 【答案】",
        "4. 【答案】",
        "5. 【答案】",
    ], "tip")


def sec1(h: Handout):
    h.H1("01  为什么需要本章的数据组织方式")
    h.P("【用一个具体问题引入：不用本章工具会怎样？用了之后好在哪里？】")
    h.CODE(r'''/* 放一个最小可运行示例：不要超过 30 行 */
#include <stdio.h>
int main(void)
{
    printf("replace me\n");
    return 0;
}''', "例 1-1  【最小示例】")
    h.BOX("一句话核心", ["【用一句话概括本章的第一个核心思想。】"], "key")


def sec2(h: Handout):
    h.H1("02  【核心基础】")
    h.H2("2.1  定义与内存")
    h.P("【先画图/讲地址，再给语法。】")
    h.TABLE(
        ["写法", "含义", "注意"],
        [
            ["【写法 1】", "【含义】", "【边界/易错】"],
            ["【写法 2】", "【含义】", "【边界/易错】"],
        ],
        widths=[5.6, 5.4, 5.6],
        font_size=8.8,
    )
    h.CODE(r'''/* 核心代码骨架 */
int a[10];
for (int i = 0; i < 10; i++)
    a[i] = i;''', "例 2-1  【核心代码】")
    h.BOX("易错", [
        "【现象】；【根因】；【修正】。",
    ], "warn")
    h.Q("即时练 2-1", "【一道小题，答案放第 10 节。】")


def sec3(h: Handout):
    h.H1("03  【本章算法】")
    h.P("【先给算法地图：本章有哪几个算法、各自前提是什么。】")
    h.H2("3.1  【算法 1】")
    h.P("【思想 + 手算 trace + 代码 + 复杂度 + 易错点。】")
    h.TABLE(
        ["步骤", "变量状态", "决策"],
        [["1", "【状态】", "【决策】"], ["2", "【状态】", "【决策】"]],
        widths=[1.8, 9.0, 5.8],
        font_size=8.8,
        align_center=[0],
    )
    h.CODE(r'''/* 算法 1 骨架 */
for (int i = 0; i < n; i++) {
    /* ... */
}''', "例 3-1  【算法 1】")
    h.BOX("即时练 3-1", ["【小题】"], "class")


def sec4(h: Handout):
    h.H1("04  【二维数组 / 结构】")
    h.P("【本章第二节核心内容：二维数组的内存布局、初始化、矩阵遍历；或结构的定义/数组/指针。】")
    h.TABLE(
        ["写法", "含义", "注意"],
        [["【写法】", "【含义】", "【边界/易错】"]],
        widths=[5.6, 5.4, 5.6],
        font_size=8.8,
    )
    h.CODE(r'''/* 二维数组/结构骨架 */
int a[3][3] = {{1, 2, 3}, {4, 5, 6}, {7, 8, 9}};''', "例 4-1  【核心代码】")
    h.BOX("易错", ["【现象】；【根因】；【修正】。"], "warn")


def sec5(h: Handout):
    h.H1("05  【字符串 / 指针】")
    h.P("【本章边界最多的一节：字符串的 '\\0'、输入输出、字符数组长度；或指针的地址/运算/生命周期。】")
    h.TABLE(
        ["写法", "含义", "注意"],
        [["【写法】", "【含义】", "【边界/易错】"]],
        widths=[5.6, 5.4, 5.6],
        font_size=8.8,
    )
    h.CODE(r'''/* 字符串/指针骨架 */
char s[81];
fgets(s, sizeof(s), stdin);''', "例 5-1  【核心代码】")
    h.BOX("易错", ["【现象】；【根因】；【修正】。"], "warn")


def errors(h: Handout):
    h.H1("06  易错点与初学者盲点")
    h.TABLE(
        ["#", "错误 / 现象", "根因", "修正"],
        [
            ["1", "【现象】", "【根因】", "【修正】"],
            ["2", "【现象】", "【根因】", "【修正】"],
            ["3", "【现象】", "【根因】", "【修正】"],
        ],
        widths=[1.0, 6.0, 5.2, 4.4],
        font_size=8.4,
        align_center=[0],
    )
    h.H2("初学者盲点")
    h.N([
        "【盲点 1：一句话解释 + 自检方法。】",
        "【盲点 2：一句话解释 + 自检方法。】",
        "【盲点 3：一句话解释 + 自检方法。】",
    ])
    h.BOX("调试顺序", [
        "看边界 → 看初始化 → 看输入 → 打印中间量 → 缩小数据 → 对拍/手算 → 看输出格式。",
    ], "tip")


def sec7(h: Handout):
    h.H1("07  算法思维与复杂度")
    h.P("【复杂度直觉、循环不变量、算法选择、与后续章节的衔接。】")
    h.TABLE(
        ["复杂度", "n=1000 时约", "本章例子"],
        [["O(1)", "1", "【例子】"], ["O(log n)", "10", "【例子】"], ["O(n)", "1000", "【例子】"]],
        widths=[3.0, 4.0, 9.6],
        font_size=8.8,
        align_center=[0, 1],
    )
    h.BOX("算法选择四问", [
        "数据有序吗？整数范围小吗？n 大吗？需要稳定吗？",
    ], "key")


def classroom(h: Handout):
    h.H1("08  课堂任务单")
    h.H2("任务 1  【3 min】")
    h.P("【任务描述】")
    h.BOX("任务 1 答案", ["【答案】"], "tip")
    h.H2("任务 2  【5 min】")
    h.P("【任务描述】")
    h.BOX("任务 2 答案", ["【答案】"], "tip")
    h.H2("3 分钟随堂测")
    h.N(["【题 1】", "【题 2】", "【题 3】", "【题 4】", "【题 5】"])
    h.BOX("随堂测答案", ["【答案】"], "tip")
    h.NOTE_LINES("课堂随手记", "写下老师强调的边界和你的疑问。", 3)


def exercises(h: Handout):
    h.H1("09  分层练习")
    h.P("建议先闭卷完成 A–C，再开卷做 D–E；F 至少选 3 题，G 选 1 题。答案在下一节。")
    h.H2("A  判断题（T/F）")
    for i in range(1, 11):
        h.Q(f"A{i}", "【判断题】")
    h.H2("B  单选题")
    for i in range(1, 11):
        h.Q(f"B{i}", "【题干】")
        h.P("A. 【选项】　　B. 【选项】　　C. 【选项】　　D. 【选项】", indent=False, size=9.3, color=GRAY, after=5)
    h.H2("C  填空题")
    for i in range(1, 11):
        h.Q(f"C{i}", "【填空题】")
    h.H2("D  程序阅读")
    for i in range(1, 6):
        h.Q(f"D{i}", "【代码 + 问输出】")
    h.H2("E  代码填空")
    for i in range(1, 7):
        h.Q(f"E{i}", "【代码骨架 + 空】")
    h.H2("F  编程题")
    for i in range(1, 7):
        h.Q(f"F{i}", "【题目描述、输入输出、范围】")
    h.H2("G  挑战题")
    for i in range(1, 4):
        h.Q(f"G{i}", "【挑战题】")


def answers(h: Handout):
    h.H1("10  参考答案与错因提示")
    h.P("先做后看。对完答案按“边界 / 初始化 / 输入 / 算法前提 / 格式”归类错因。")
    h.H2("A  判断题")
    h.TABLE(
        ["题号", "答案", "简析"],
        [[f"A{i}", "【T/F】", "【简析】"] for i in range(1, 11)],
        widths=[1.5, 1.8, 13.3],
        font_size=8.8,
        align_center=[0, 1],
    )
    h.H2("B  单选题")
    h.TABLE(
        ["题号", "答案", "简析"],
        [[f"B{i}", "【A/B/C/D】", "【简析】"] for i in range(1, 11)],
        widths=[1.5, 2.2, 12.9],
        font_size=8.8,
        align_center=[0, 1],
    )
    h.H2("C  填空题")
    h.TABLE(
        ["题号", "答案", "说明"],
        [[f"C{i}", "【答案】", "【说明】"] for i in range(1, 11)],
        widths=[1.5, 7.0, 8.1],
        font_size=8.6,
        align_center=[0],
    )
    h.H2("D  程序阅读")
    h.TABLE(
        ["题号", "输出 / 结果", "简析"],
        [[f"D{i}", "【答案】", "【简析】"] for i in range(1, 6)],
        widths=[1.5, 5.6, 9.5],
        font_size=8.8,
        align_center=[0],
    )
    h.H2("E  代码填空")
    h.TABLE(
        ["题号", "答案"],
        [[f"E{i}", "【逐空答案】"] for i in range(1, 7)],
        widths=[1.5, 15.1],
        font_size=9.0,
        align_center=[0],
    )
    h.H2("F  编程题参考代码")
    h.P("【把 verify_c.py 验证过的完整代码放这里。代码块过长时拆成两段。】")
    h.CODE(r'''#include <stdio.h>
int main(void)
{
    /* replace with verified reference code */
    return 0;
}''', "")


def checklist(h: Handout):
    h.H1("11  自查清单与下一步")
    h.H2("知识自查")
    h.TABLE(
        ["#", "我应该能……", "做到"],
        [[str(i), "【自查项】", "☐ 能   ☐ 不能"] for i in range(1, 9)],
        widths=[1.0, 12.4, 3.2],
        font_size=8.8,
        align_center=[0, 2],
    )
    h.H2("下一步")
    h.P("【用 1 段话说明本章与后续章节的联系，不展开后续内容。】")
    h.BOX("最后一句话", ["【用一句话总结本章最重要的思维方式。】"], "key")
    h.NOTE_LINES("我的本章总结", "我学会了什么？我最容易错什么？下一步补什么？", 4)


def build(h: Handout):
    cover(h)
    front(h)
    objectives(h)
    diagnostic(h)
    sec1(h)
    sec2(h)
    sec3(h)
    sec4(h)
    sec5(h)
    errors(h)
    sec7(h)
    classroom(h)
    exercises(h)
    answers(h)
    checklist(h)
