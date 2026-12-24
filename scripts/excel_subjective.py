# -*- coding: utf-8 -*-
"""生成《主观题批阅成绩表》Excel：成绩总表 / 评语明细 / 分数统计 / 重点标注学生。

数据完全来自后台 corrections（已含老师手动改分与全部评语），保证导出与雨课堂同步。
"""
import collections
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

# ---------- 样式 ----------
thin = Side(style="thin", color="B7C4D6")
BORDER = Border(left=thin, right=thin, top=thin, bottom=thin)
HEAD_FILL = PatternFill("solid", fgColor="1F4E79")
HEAD_FONT = Font(name="微软雅黑", size=11, bold=True, color="FFFFFF")
BODY_FONT = Font(name="微软雅黑", size=10.5)
BODY_SMALL = Font(name="微软雅黑", size=10.5, color="9C0006")
BODY_SMALL_Y = Font(name="微软雅黑", size=10.5, color="7F6000")
TITLE_FONT = Font(name="微软雅黑", size=16, bold=True, color="1F4E79")
SUB_FONT = Font(name="微软雅黑", size=10, color="595959")
RED_FILL = PatternFill("solid", fgColor="FFC7CE")
RED_FONT = Font(name="微软雅黑", size=10.5, bold=True, color="9C0006")
YELLOW_FILL = PatternFill("solid", fgColor="FFE699")
YELLOW_FONT = Font(name="微软雅黑", size=10.5, color="7F6000")
FULL_FILL = PatternFill("solid", fgColor="E2EFDA")
CENTER = Alignment(horizontal="center", vertical="center", wrap_text=True)
LEFT = Alignment(horizontal="left", vertical="center", wrap_text=True)


def _num(v):
    try:
        return float(v)
    except Exception:
        return 0.0


def collect_rows(problems, corrections, users):
    """按学生合并三题成绩。返回 rows（按学号升序）。"""
    umap = {str(u["user_id"]): u for u in users}
    rows = []
    for uid, per in corrections.items():
        if not per:
            continue
        u = umap.get(str(uid), {})
        row = {"uid": str(uid), "number": u.get("number", ""), "name": u.get("name", ""),
               "scores": {}, "comments": {}, "issues": []}
        for p in problems:
            pid = str(p["problem_id"])
            rec = per.get(pid) or {}
            row["scores"][pid] = _num(rec.get("score"))
            row["comments"][pid] = rec.get("comment") or ""
        row["total"] = sum(row["scores"].values())
        rows.append(row)
    rows.sort(key=lambda r: (r["number"], r["name"]))
    return rows


def build_subjective_workbook(out_path, title, subtitle, problems, corrections, users):
    rows = collect_rows(problems, corrections, users)
    total_max = sum(float(p["score"]) for p in problems)
    n = len(problems)
    # 汇总
    total = [r["total"] for r in rows]
    for r in rows:
        zero = [p["name"] for p in problems if r["scores"][str(p["problem_id"])] == 0]
        low = [f'{p["name"]} {r["scores"][str(p["problem_id"])]:g}'
               for p in problems
               if 0 < r["scores"][str(p["problem_id"])] < float(p["score"]) * 0.6]
        if zero:
            r["issues"].append("空白/0 分：" + "、".join(zero))
        if low:
            r["issues"].append("低分：" + "、".join(low))
        r["level"] = "red" if zero else ("yellow" if r["total"] < total_max * 0.6 else "")

    wb = Workbook()

    # ================= Sheet1 成绩总表 =================
    ws = wb.active
    ws.title = "成绩总表"
    headers = ["序号", "学号", "姓名"] + [f'{p["name"]}\n({float(p["score"]):g}分)' for p in problems] + \
              [f"总分\n({total_max:g}分)", "得分率", "备注 / 标注说明"]
    ncol = len(headers)
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=ncol)
    ws.cell(row=1, column=1, value=title).font = TITLE_FONT
    ws.cell(row=1, column=1).alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 30
    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=ncol)
    ws.cell(row=2, column=1, value=subtitle).font = SUB_FONT
    ws.cell(row=2, column=1).alignment = LEFT
    ws.row_dimensions[2].height = 22
    for c, h in enumerate(headers, 1):
        cell = ws.cell(row=3, column=c, value=h)
        cell.fill = HEAD_FILL; cell.font = HEAD_FONT; cell.alignment = CENTER; cell.border = BORDER
    ws.row_dimensions[3].height = 44

    for i, r in enumerate(rows, 1):
        rr = 3 + i
        vals = [i, r["number"], r["name"]] + [r["scores"][str(p["problem_id"])] for p in problems] + \
               [r["total"], r["total"] / total_max if total_max else 0, "；".join(r["issues"])]
        for c, v in enumerate(vals, 1):
            cell = ws.cell(row=rr, column=c, value=v)
            cell.border = BORDER; cell.font = BODY_FONT
            cell.alignment = LEFT if c == ncol else CENTER
        ws.cell(row=rr, column=ncol - 1).number_format = "0%"
        # 小计/满分底纹
        for j, p in enumerate(problems):
            col = 4 + j
            if r["scores"][str(p["problem_id"])] == float(p["score"]):
                ws.cell(row=rr, column=col).fill = FULL_FILL
        if r["level"] == "red":
            for c in range(1, ncol + 1):
                cell = ws.cell(row=rr, column=c)
                cell.fill = RED_FILL
                cell.font = RED_FONT if c in (3, ncol - 1, ncol) else BODY_SMALL
        elif r["level"] == "yellow":
            for c in range(1, ncol + 1):
                cell = ws.cell(row=rr, column=c)
                cell.fill = YELLOW_FILL
                cell.font = YELLOW_FONT if c in (3, ncol - 1, ncol) else BODY_SMALL_Y
    ws.freeze_panes = "A4"
    ws.auto_filter.ref = f"A3:{get_column_letter(ncol)}{3 + len(rows)}"
    for c, w in enumerate([6, 15, 10] + [14] * n + [10, 9, 40], 1):
        ws.column_dimensions[get_column_letter(c)].width = w

    # ================= Sheet2 评语明细 =================
    ws2 = wb.create_sheet("评语明细")
    h2 = ["序号", "学号", "姓名"] + [f'{p["name"]} 评语' for p in problems]
    nc2 = len(h2)
    ws2.merge_cells(start_row=1, start_column=1, end_row=1, end_column=nc2)
    ws2.cell(row=1, column=1, value="批阅评语明细").font = TITLE_FONT
    ws2.cell(row=1, column=1).alignment = Alignment(horizontal="center", vertical="center")
    ws2.row_dimensions[1].height = 28
    for c, h in enumerate(h2, 1):
        cell = ws2.cell(row=2, column=c, value=h)
        cell.fill = HEAD_FILL; cell.font = HEAD_FONT; cell.alignment = CENTER; cell.border = BORDER
    for i, r in enumerate(rows, 1):
        rr = 2 + i
        vals = [i, r["number"], r["name"]] + [r["comments"][str(p["problem_id"])] for p in problems]
        for c, v in enumerate(vals, 1):
            cell = ws2.cell(row=rr, column=c, value=v)
            cell.border = BORDER; cell.font = BODY_FONT
            cell.alignment = CENTER if c <= 3 else LEFT
        if r["level"] == "red":
            for c in range(1, nc2 + 1):
                ws2.cell(row=rr, column=c).fill = RED_FILL
        elif r["level"] == "yellow":
            for c in range(1, nc2 + 1):
                ws2.cell(row=rr, column=c).fill = YELLOW_FILL
    ws2.freeze_panes = "A3"
    for c, w in enumerate([6, 15, 10] + [48] * n, 1):
        ws2.column_dimensions[get_column_letter(c)].width = w
    ws2.auto_filter.ref = f"A2:{get_column_letter(nc2)}{2 + len(rows)}"

    # ================= Sheet3 分数统计 =================
    ws3 = wb.create_sheet("分数统计")
    ws3["A1"] = "分数统计"
    ws3["A1"].font = TITLE_FONT
    ws3.merge_cells("A1:F1")
    ws3["A1"].alignment = Alignment(horizontal="center", vertical="center")
    ws3.row_dimensions[1].height = 28
    for c, h in enumerate(["题目", "满分", "平均分", "最高分", "最低分", "满分人数"], 1):
        cell = ws3.cell(row=3, column=c, value=h)
        cell.fill = HEAD_FILL; cell.font = HEAD_FONT; cell.alignment = CENTER; cell.border = BORDER
    stats = []
    for p in problems:
        sc = [r["scores"][str(p["problem_id"])] for r in rows]
        stats.append((p["name"], float(p["score"]), sc))
    stats.append(("总分", total_max, total))
    for i, (nm, mx, sc) in enumerate(stats, 1):
        rr = 3 + i
        vals = [nm, mx, round(sum(sc) / len(sc), 2) if sc else 0, max(sc) if sc else 0, min(sc) if sc else 0,
                sum(1 for x in sc if abs(x - mx) < 1e-6)]
        for c, v in enumerate(vals, 1):
            cell = ws3.cell(row=rr, column=c, value=v)
            cell.border = BORDER; cell.font = BODY_FONT; cell.alignment = CENTER
        if i == len(stats):
            for c in range(1, 7):
                ws3.cell(row=rr, column=c).font = Font(name="微软雅黑", size=10.5, bold=True)
    for c, w in enumerate([16, 10, 12, 12, 12, 12], 1):
        ws3.column_dimensions[get_column_letter(c)].width = w

    # ================= Sheet4 重点标注学生 =================
    ws4 = wb.create_sheet("重点标注学生")
    flagged = [r for r in rows if r["level"]]
    ws4.merge_cells("A1:H1")
    ws4["A1"] = "重点标注学生清单（红底＝有空白/0分题；黄底＝总分低于满分60%）"
    ws4["A1"].font = TITLE_FONT
    ws4["A1"].alignment = Alignment(horizontal="center", vertical="center")
    ws4.row_dimensions[1].height = 28
    h4 = ["序号", "学号", "姓名"] + [p["name"] for p in problems] + ["总分", "问题说明"]
    for c, h in enumerate(h4, 1):
        cell = ws4.cell(row=2, column=c, value=h)
        cell.fill = HEAD_FILL; cell.font = HEAD_FONT; cell.alignment = CENTER; cell.border = BORDER
    for i, r in enumerate(flagged, 1):
        rr = 2 + i
        vals = [i, r["number"], r["name"]] + [r["scores"][str(p["problem_id"])] for p in problems] + \
               [r["total"], "；".join(r["issues"])]
        for c, v in enumerate(vals, 1):
            cell = ws4.cell(row=rr, column=c, value=v)
            cell.border = BORDER; cell.font = BODY_FONT
            cell.alignment = LEFT if c == len(vals) else CENTER
            cell.fill = RED_FILL if r["level"] == "red" else YELLOW_FILL
    ws4.freeze_panes = "A3"
    for c, w in enumerate([6, 15, 10] + [10] * n + [8, 44], 1):
        ws4.column_dimensions[get_column_letter(c)].width = w

    wb.save(out_path)
    return len(rows), {"red": sum(1 for r in rows if r["level"] == "red"),
                       "yellow": sum(1 for r in rows if r["level"] == "yellow")}
