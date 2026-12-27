# -*- coding: utf-8 -*-
"""
生成真实规模的中国石油集团 2026 年 12 月薪酬核算总账种子工作簿（2,420 人 × 4 表 × 8 单位 × 4 板块），
供用户在真实 WPS 表格桌面端直接打开测试与压测（与 bench/eval/cnpc-payroll-eval.mjs 地面真值完全一致）。
"""
import os
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

UNITS = [
    {"name": "大庆油田", "sector": "油气勘探", "count": 360, "baseAvg": 11800, "fieldAllow": 2600, "remoteAllow": 1200},
    {"name": "长庆油田", "sector": "油气勘探", "count": 340, "baseAvg": 11500, "fieldAllow": 2800, "remoteAllow": 1400},
    {"name": "塔里木油田", "sector": "油气勘探", "count": 260, "baseAvg": 12600, "fieldAllow": 3800, "remoteAllow": 2600},
    {"name": "西南油气田", "sector": "油气勘探", "count": 220, "baseAvg": 11200, "fieldAllow": 2200, "remoteAllow": 900},
    {"name": "独山子石化", "sector": "炼油化工", "count": 240, "baseAvg": 10800, "fieldAllow": 1400, "remoteAllow": 1600},
    {"name": "广东石化", "sector": "炼油化工", "count": 200, "baseAvg": 11600, "fieldAllow": 1200, "remoteAllow": 600},
    {"name": "北京销售", "sector": "销售板块", "count": 200, "baseAvg": 11000, "fieldAllow": 600, "remoteAllow": 400},
    {"name": "管道局工程", "sector": "工程技术", "count": 180, "baseAvg": 11400, "fieldAllow": 3000, "remoteAllow": 1500},
]

def main():
    wb = openpyxl.Workbook()
    ws1 = wb.active
    ws1.title = "在岗薪酬明细"
    ws2 = wb.create_sheet("井队与海外外派")
    ws3 = wb.create_sheet("社保年金及津贴标准")
    ws4 = wb.create_sheet("总部汇总核对表")

    title_font = Font(name="微软雅黑", size=13, bold=True, color="1F4E78")
    hdr_font = Font(name="微软雅黑", size=10, bold=True, color="FFFFFF")
    hdr_fill = PatternFill("solid", fgColor="2F5597")
    thin = Side(border_style="thin", color="D9D9D9")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    # 1. 在岗薪酬明细（第 1 行合并大标题 + 第 2 行表头）
    ws1.merge_cells("A1:N1")
    ws1["A1"] = "中国石油天然气集团有限公司 2026年12月在岗职工薪酬明细表"
    ws1["A1"].font = title_font
    ws1["A1"].alignment = Alignment(horizontal="center", vertical="center")
    ws1.row_dimensions[1].height = 26

    headers1 = [
        "员工编号", "姓名", "二级单位", "业务板块", "岗位序列", "岗级",
        "基本岗位工资", "绩效奖金", "野外井下津贴", "艰苦边远津贴", "司龄工资",
        "五险二金个人", "本月应发", "本月实发"
    ]
    ws1.append(headers1)
    for col_idx in range(1, len(headers1) + 1):
        c = ws1.cell(row=2, column=col_idx)
        c.font = hdr_font
        c.fill = hdr_fill
        c.alignment = Alignment(horizontal="center", vertical="center")

    roles = ["管理", "技术", "操作"]
    seq = 1
    first_twelve = []
    by_unit_gross = {}
    on_duty_data = []

    for u in UNITS:
        by_unit_gross[u["name"]] = 0
        for k in range(u["count"]):
            emp_id = f"CNPC{seq:05d}"
            emp_name = f"职工{seq}"
            role = roles[seq % 3]
            grade = 6 + (seq % 8)
            base = u["baseAvg"] + (grade - 8) * 600
            perf = 3200 + ((seq * 137) % 5) * 800
            field = u["fieldAllow"] if role == "操作" else round(u["fieldAllow"] * 0.5)
            remote = u["remoteAllow"]
            seniority = 300 + (seq % 12) * 100
            gross = base + perf + field + remote + seniority
            social = round(base * 0.265)
            net = gross - social

            base_cell = str(base) if 20 <= seq < 28 else base  # 8 格文本型数字
            unit_cell = f" {u['name']} " if seq in (50, 51, 52, 53) else u["name"]  # 4 格前后带空格

            row = [emp_id, emp_name, unit_cell, u["sector"], role, f"G{grade}",
                   base_cell, perf, field, remote, seniority, social, gross, net]
            on_duty_data.append(row)
            ws1.append(row)
            if isinstance(base_cell, str):
                ws1.cell(row=ws1.max_row, column=7).number_format = "@"

            by_unit_gross[u["name"]] += gross
            if len(first_twelve) < 12 and k < 2:
                first_twelve.append((emp_id, emp_name, u["name"], base, perf, remote, social, gross, net))
            seq += 1

    # 末尾埋入 3 条表内重复
    for d in range(3):
        ws1.append(list(on_duty_data[d]))

    ws1.freeze_panes = "A3"

    # 2. 井队与海外外派（420 行异构列，前 12 行与在岗表跨表重复）
    headers2 = [
        "员工编号", "姓名", "二级单位", "驻地类型", "基本岗位工资", "绩效奖金",
        "驻外艰苦津贴", "五险二金个人", "本月应发", "本月实发"
    ]
    ws2.append(headers2)
    for col_idx in range(1, len(headers2) + 1):
        c = ws2.cell(row=1, column=col_idx)
        c.font = hdr_font
        c.fill = hdr_fill
        c.alignment = Alignment(horizontal="center")

    sites = ["海上平台", "沙漠井队", "中亚外派", "非洲项目"]
    for i, ref in enumerate(first_twelve):
        emp_id, emp_name, uname, base, perf, _rem, social, gross, net = ref
        ws2.append([emp_id, emp_name, uname, sites[i % 4], base, perf, 4500, social, gross + 4500, net + 4500])

    for i in range(12, 420):
        u = UNITS[i % len(UNITS)]
        emp_id = f"CNPC9{i:04d}"
        emp_name = f"外派{i}"
        base = u["baseAvg"] + 1200
        perf = 4000
        overseas = 4500 + (i % 4) * 500
        gross = base + perf + overseas
        social = round(base * 0.265)
        net = gross - social
        ws2.append([emp_id, emp_name, u["name"], sites[i % 4], base, perf, overseas, social, gross, net])

    ws2.freeze_panes = "A2"

    # 3. 社保年金及津贴标准
    rows3 = [
        ["项目", "个人比例", "单位比例", "执行说明"],
        ["养老保险", "8.0%", "16.0%", "以基本岗位工资为基数"],
        ["医疗保险", "2.0%", "8.0%", "含大病医疗统筹"],
        ["失业保险", "0.5%", "0.5%", "按属地标准缴纳"],
        ["住房公积金", "12.0%", "12.0%", "集团统一最高上限"],
        ["企业年金", "4.0%", "8.0%", "中石油补充养老保障"],
        ["合计", "26.5%", "44.5%", "五险二金个人合计扣除 26.5%"],
    ]
    for idx, r in enumerate(rows3, start=1):
        ws3.append(r)
        for col_idx in range(1, 5):
            c = ws3.cell(row=idx, column=col_idx)
            c.border = border
            if idx == 1:
                c.font = hdr_font
                c.fill = hdr_fill
            elif idx == len(rows3):
                c.font = Font(name="微软雅黑", size=10, bold=True)

    # 4. 总部汇总核对表（埋设塔里木油田多记 50 万元的错误数字与文字结论）
    ws4.append(["二级单位", "在岗人数（核定）", "在岗应发总额（元）", "核对备注"])
    for col_idx in range(1, 5):
        c = ws4.cell(row=1, column=col_idx)
        c.font = hdr_font
        c.fill = hdr_fill
    for u in UNITS:
        reported = by_unit_gross[u["name"]] + 500000 if u["name"] == "塔里木油田" else by_unit_gross[u["name"]]
        ws4.append([u["name"], u["count"], reported, "2026年12月快报数"])
    ws4.append([])
    ws4.append(["【总部审计汇报结论】"])
    ws4.append([f"大庆油田本月在岗应发总额为 {by_unit_gross['大庆油田']} 元"])
    ws4.append([f"塔里木油田本月在岗应发总额为 {by_unit_gross['塔里木油田'] + 500000} 元"])

    out_dir = os.path.dirname(os.path.abspath(__file__))
    out_path = os.path.join(out_dir, "种子表-中石油2026年12月薪酬核算总账_2420人.xlsx")
    wb.save(out_path)
    print(f"已生成真实 WPS 压测种子工作簿：{out_path}")
    print(f"在岗表行数={ws1.max_row}（含标题+表头），外派表行数={ws2.max_row}，大庆应发={by_unit_gross['大庆油田']}，塔里木应发={by_unit_gross['塔里木油田']}")

if __name__ == "__main__":
    main()
