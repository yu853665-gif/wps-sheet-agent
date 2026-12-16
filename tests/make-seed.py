# -*- coding: utf-8 -*-
"""
生成「考题种子表」：一套像真业务表的脏数据，每处脏乱都对应题库里的一道题。

设计原则
 1. 看起来像真的 —— 表名、列名、备注都按学院教务口径写，不带「测试」「样例」字样；
 2. 雷点不写在表里 —— 说明页只讲业务口径，不讲哪里有问题（否则 agent 读到就作弊）；
 3. 可复现 —— 随机数固定 seed，重跑结果一致。

用法：python tests/make-seed.py
输出：tests/种子表-2026春季学分绩点.xlsx
"""
import random
from datetime import date, timedelta
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

random.seed(20260401)

HERE = Path(__file__).resolve().parent
OUT = HERE / "种子表-2026春季学分绩点.xlsx"

# ---------- 统一的表头外观：深灰底白字，贴用户偏好的黑白极简 ----------
INK = "1F2328"
HEAD_FILL = PatternFill("solid", fgColor=INK)
HEAD_FONT = Font(name="微软雅黑", size=10, bold=True, color="FFFFFF")
BODY_FONT = Font(name="微软雅黑", size=10, color="111418")
TITLE_FONT = Font(name="微软雅黑", size=13, bold=True, color=INK)
THIN = Side(style="thin", color="D8DCE2")
BOX = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)


def head(ws, row, cols):
    for i, name in enumerate(cols, start=1):
        c = ws.cell(row=row, column=i, value=name)
        c.fill = HEAD_FILL
        c.font = HEAD_FONT
        c.alignment = Alignment(horizontal="center", vertical="center")
        c.border = BOX
    ws.row_dimensions[row].height = 22


def body(ws, r1, r2, c1, c2):
    for r in range(r1, r2 + 1):
        for c in range(c1, c2 + 1):
            cell = ws.cell(row=r, column=c)
            cell.font = BODY_FONT
            cell.border = BOX
            cell.alignment = Alignment(vertical="center")


def width(ws, spec):
    for col, w in spec.items():
        ws.column_dimensions[col].width = w


# ---------- 姓名池 ----------
XING = list("王李张刘陈杨黄赵吴周徐孙马朱胡郭何高林罗郑梁谢宋唐许韩冯邓曹彭曾萧田董袁潘于蒋蔡余杜叶程苏魏吕丁任沈姚卢姜崔钟谭陆汪范金石廖贾夏韦付方白邹孟熊秦邱江尹薛闫段雷侯龙史陶黎贺顾毛郝龚邵万钱严覃武戴莫孔向汤")
MING = ["宇轩", "子涵", "雨桐", "浩然", "欣怡", "梓萱", "一鸣", "思远", "佳怡", "俊杰", "若曦", "明轩",
        "诗涵", "嘉豪", "梦琪", "天佑", "紫涵", "博文", "语彤", "泽宇", "沐辰", "可欣", "书豪", "安琪",
        "皓宇", "芷若", "承熙", "子墨", "亦航", "舒涵", "嘉懿", "晨曦", "文昊", "书瑶", "锦程", "雨萱",
        "铭泽", "婧怡", "维桢", "承泽", "杳杳", "知远", "凌云", "若渝", "้ม"]

MING = [m for m in MING if m.isalpha() or all("\u4e00" <= ch <= "\u9fff" for ch in m)]
MING = ["宇轩", "子涵", "雨桐", "浩然", "欣怡", "梓萱", "一鸣", "思远", "佳怡", "俊杰", "若曦", "明轩",
        "诗涵", "嘉豪", "梦琪", "天佑", "紫涵", "博文", "语彤", "泽宇", "沐辰", "可欣", "书豪", "安琪",
        "皓宇", "芷若", "承熙", "子墨", "亦航", "舒涵", "嘉懿", "晨曦", "文昊", "书瑶", "锦程", "雨萱",
        "铭泽", "婧怡", "维桢", "承泽", "知远", "凌云", "若渝", "伯远", "启帆"]

PICKED = set()


def name():
    while True:
        n = random.choice(XING) + random.choice(MING)
        if n not in PICKED:
            PICKED.add(n)
            return n


DORM = [f"208-{i}" for i in range(1, 7)]


# ---------- 主体 ----------
wb = Workbook()

# ========== 1. 填写须知 ==========
ws = wb.active
ws.title = "填写须知"
ws.merge_cells("A1:D1")
ws["A1"] = "2026 春季学期 学分绩点统计 · 数据说明"
ws["A1"].font = TITLE_FONT
ws["A1"].alignment = Alignment(horizontal="left", vertical="center")
ws.row_dimensions[1].height = 30

notes = [
    ("数据来源", "教务系统导出（3 月 20 日 18:00 快照），汇总表为教务处人工填写"),
    ("统计口径", "人数按「实到」计：已退课、休学不计入；每人在明细里只应出现一次"),
    ("绩点口径", "单科绩点 = (成绩 - 50) / 10，低于 60 分记 0；平均绩点按学分加权"),
    ("出勤率", "按百分比记，1 表示全勤；缺考不计入出勤统计"),
    ("奖学金", "名额 = 实到人数 × 奖学金比例，四舍五入取整；比例见「参数」表"),
    ("派生列", "「绩点≥3.5 人数」由公式从各专业明细统计，改明细后应自动更新"),
    ("联系", "如有疑问联系教务处 王老师（内线 8021）"),
]
r = 3
for k, v in notes:
    ws.cell(row=r, column=1, value=k).font = Font(name="微软雅黑", size=10, bold=True)
    ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=4)
    c = ws.cell(row=r, column=2, value=v)
    c.font = BODY_FONT
    c.alignment = Alignment(vertical="center", wrap_text=True)
    ws.row_dimensions[r].height = 30
    r += 1
width(ws, {"A": 12, "B": 30, "C": 26, "D": 26})

# ========== 2. 汇总（手填总人数比明细多 2，名额写死比例） ==========
ws = wb.create_sheet("汇总")
ws.merge_cells("A1:E1")
ws["A1"] = "各专业实到人数与奖学金名额"
ws["A1"].font = TITLE_FONT
ws.row_dimensions[1].height = 28
head(ws, 2, ["专业", "实到人数", "平均绩点", "奖学金名额", "绩点≥3.5 人数"])
# 埋雷：E 列跨表 COUNTIF 用了固死区间（往明细加行不会自动扩）
rows = [
    ("计算机科学与技术", 32, 3.43, "=ROUND(B3*0.18,0)", '=COUNTIF(\'计科26\'!F3:F37,">=3.5")'),
    ("软件工程", 29, 3.35, "=ROUND(B4*0.18,0)", '=COUNTIF(\'软工26\'!F2:F33,">=3.5")'),
    ("人工智能", 24, 3.52, "=ROUND(B5*0.18,0)", '=COUNTIF(\'人工智能26\'!F2:F28,">=3.5")'),
    ("合计", 87, "=AVERAGE(C3:C5)", "=SUM(D3:D5)", "=SUM(E3:E5)"),
]
for i, row in enumerate(rows, start=3):
    for j, v in enumerate(row, start=1):
        ws.cell(row=i, column=j, value=v)
body(ws, 3, 6, 1, 5)
for i in range(3, 7):
    ws.cell(row=i, column=2).number_format = "0"
    ws.cell(row=i, column=3).number_format = "0.00"
    ws.cell(row=i, column=4).number_format = "0"
ws["A6"].font = Font(name="微软雅黑", size=10, bold=True)
width(ws, {"A": 22, "B": 12, "C": 12, "D": 14, "E": 17})

# ========== 3~5. 三个专业明细表 ==========
def major_sheet(title, major, code, n, extra_col=False, title_merge=False, dirty=0):
    s = wb.create_sheet(title)
    cols = ["学号", "姓名", "班级", "宿舍", "学分", "绩点", "备注"]
    if extra_col:
        cols.append("竞赛加分")
    start = 2 if title_merge else 1
    if title_merge:
        ws_ = s
        ws_.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(cols))
        ws_["A1"] = f"{major} 2026 级 第一学期"
        ws_["A1"].font = TITLE_FONT
        ws_["A1"].alignment = Alignment(horizontal="left", vertical="center")
        ws_.row_dimensions[1].height = 26
    head(s, start, cols)

    students = []
    for i in range(n):
        sid = f"2026{code}{i + 1:02d}"
        students.append([sid, name(), f"{code}班", random.choice(DORM),
                         random.choice([18, 20, 22, 24]),
                         round(random.uniform(2.60, 4.00), 2), ""])
    # 埋雷：3 个重复学号（同一人录两遍，GPA 略不同）
    for _ in range(3):
        k = random.randrange(0, n)
        dup = list(students[k])
        dup[5] = round(min(4.0, dup[5] + random.choice([0.05, -0.03])), 2)
        dup[6] = "重复录入"
        students.append(dup)
    # 埋雷：姓名前后带空格
    for k in random.sample(range(n), 2):
        students[k][1] = "  " + students[k][1] + " "
    # 埋雷：绩点存成文本
    for k in random.sample(range(n), dirty):
        students[k][5] = f"{students[k][5]:.2f}"

    for i, row in enumerate(students, start=start + 1):
        for j, v in enumerate(row, start=1):
            s.cell(row=i, column=j, value=v)
        if extra_col:
            s.cell(row=i, column=8, value=random.choice([0, 0, 0, 2, 3, 5]))
    last = start + len(students)
    body(s, start + 1, last, 1, len(cols))
    for i in range(start + 1, last + 1):
        s.cell(row=i, column=5).number_format = "0"
        s.cell(row=i, column=6).number_format = "0.00"
    # 冻结表头
    s.freeze_panes = s.cell(row=start + 1, column=1)
    width(s, {"A": 13, "B": 11, "C": 8, "D": 9, "E": 7, "F": 7, "G": 12, "H": 9})
    return last


last_cs = major_sheet("计科26", "计算机科学与技术", "01", 32, title_merge=True, dirty=2)
last_se = major_sheet("软工26", "软件工程", "02", 29, dirty=2)
last_ai = major_sheet("人工智能26", "人工智能", "03", 24, extra_col=True, dirty=2)

# ========== 6. 成绩明细（雷最多的一张） ==========
ws = wb.create_sheet("成绩明细")
COLS = ["学号", "姓名", "课程", "学分", "成绩", "绩点", "录入时间", "出勤率", "备注"]
ws.merge_cells("A1:I1")
ws["A1"] = "2026 春季 成绩录入明细（截止 3/20）"
ws["A1"].font = TITLE_FONT
ws["A1"].alignment = Alignment(horizontal="left", vertical="center")
ws.row_dimensions[1].height = 28
head(ws, 2, COLS)

COURSES = [("高等数学A", 5), ("线性代数", 3), ("C 语言程序设计", 4), ("大学物理", 3), ("体育", 1)]
rows = []
base_ids = [f"202601{k:02d}" for k in range(1, 33)]
for i in range(40):
    sid = random.choice(base_ids)
    course, credit = random.choice(COURSES)
    score = random.choice([78, 82, 85, 88, 91, 93, 95, 56, 64, 71])
    gpa = 0.0 if score < 60 else round(min(4.0, (score - 50) / 10), 2)
    d = date(2026, 3, 1) + timedelta(days=random.randrange(0, 19))
    att = random.choice([1, 0.95, 0.92, 0.88, 0.85, 0.8])
    rows.append([sid, name(), course, credit, score, gpa, d, att, ""])

# 埋雷：绩点存成文本 6 处
for k in random.sample(range(40), 6):
    rows[k][5] = f"{rows[k][5]:.2f}"
# 埋雷：缺考 2 处（成绩列写文字，绩点留空）
for k in random.sample([i for i in range(40) if i > 5], 2):
    rows[k][4] = "缺考"
    rows[k][5] = None
    rows[k][7] = None
    rows[k][8] = "缓考申请中"
# 埋雷：出勤率被写成文本 1 处（AVERAGE 静默跳过，分母少一个）
rows[9][7] = "95%"
# 埋雷：姓名前后空格 5 处
for k in random.sample(range(40), 5):
    rows[k][1] = rows[k][1] + "  "
# 埋雷：同一学号同一课重复 2 处
for k in random.sample(range(30), 2):
    dup = list(rows[k])
    dup[4] = random.choice([85, 88])
    dup[8] = "补录"
    rows.append(dup)

for i, row in enumerate(rows, start=3):
    for j, v in enumerate(row, start=1):
        ws.cell(row=i, column=j, value=v)
last = 2 + len(rows)
body(ws, 3, last, 1, 9)
for i in range(3, last + 1):
    ws.cell(row=i, column=4).number_format = "0"
    ws.cell(row=i, column=7).number_format = "yyyy-mm-dd"
    ws.cell(row=i, column=8).number_format = "0%"
    ws.cell(row=i, column=8).alignment = Alignment(horizontal="center")
# 埋雷：右侧孤立备注（locate_extent 会把它算进范围）
ws["K1"] = "以上数据与教务系统同步，勿手改"
ws["K1"].font = Font(name="微软雅黑", size=9, color="8A9099")
ws.freeze_panes = "A3"
width(ws, {"A": 12, "B": 11, "C": 16, "D": 6, "E": 7, "F": 7, "G": 12, "H": 9, "I": 13, "K": 26})

# ========== 7. 课表（合并区） ==========
ws = wb.create_sheet("课表")
ws.merge_cells("A1:E1")
ws["A1"] = "人工智能 2601 班 第三周课表"
ws["A1"].font = TITLE_FONT
ws.row_dimensions[1].height = 26
head(ws, 2, ["节次", "时段", "周一", "周二", "周三"])
# 埋雷：B3:B7 与 B8:B11 是纵向合并区——往这里写值只能落在左上角
ws.merge_cells("B3:B7")
ws["B3"] = "上午"
ws.merge_cells("B8:B11")
ws["B8"] = "下午"
slots = [(3, "1-2 节"), (4, "3-4 节"), (5, "5 节"), (6, "实验"), (7, "自习"),
         (8, "6-7 节"), (9, "8-9 节"), (10, "10 节"), (11, "班会")]
for r, s in slots:
    ws.cell(row=r, column=1, value=s)
    for c in (3, 4, 5):
        ws.cell(row=r, column=c, value="")
ws["C3"] = "高等数学A"
ws["D3"] = "线性代数"
ws["C4"] = "C 语言"
ws["D4"] = "大学物理"
ws["C8"] = "体育"
ws["E11"] = "辅导员"
body(ws, 3, 11, 1, 5)
for r in range(3, 12):
    for c in range(1, 6):
        ws.cell(row=r, column=c).alignment = Alignment(horizontal="center", vertical="center")
width(ws, {"A": 10, "B": 10, "C": 16, "D": 16, "E": 14})

# ========== 8. 参数（比例定义在这里，汇总里却写死了） ==========
ws = wb.create_sheet("参数")
head(ws, 1, ["参数", "值", "说明"])
params = [
    ("学分绩点基数", 4.0, "4.0 制"),
    ("奖学金比例", 0.06, "名额 = 实到人数 × 本比例，四舍五入"),
    ("出勤率下限", 0.8, "低于此值取消评优"),
    ("及格线", 60, "低于此分绩点记 0"),
]
for i, p in enumerate(params, start=2):
    for j, v in enumerate(p, start=1):
        ws.cell(row=i, column=j, value=v)
body(ws, 2, 5, 1, 3)
ws["B2"].number_format = "0.0"
ws["B3"].number_format = "0.0%"
ws["B4"].number_format = "0%"
ws["B5"].number_format = "0"
width(ws, {"A": 16, "B": 10, "C": 40})

wb.calculation.fullCalcOnLoad = True
wb.save(OUT)
print("saved:", OUT)
print("sheets:", wb.sheetnames)
print(f"计科26 末行 {last_cs} / 软工26 末行 {last_se} / 人工智能26 末行 {last_ai}")
print(f"成绩明细末行 {last}")
