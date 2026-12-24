# -*- coding: utf-8 -*-
"""生成《期中考试成绩表》Excel：期中成绩总表 / 按班级统计 / 题型统计 / 总分分数段。

数据来源：
  - exam_users.json   /v/exam/stats/user（班级 tradition_class_name、学号、姓名、总分 score、status）
  - exam_details.json 每位学生 /exam_room/problem_results 按题型汇总的客观题/主观题得分
  - corrections.json  三道主观题逐题得分（后台最新）
  - exam_problem_list.json  整卷 30 题的题型与分值
按班级 → 学号升序输出。
"""
import collections
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

TYPE_CODE = {"SingleChoice": "1", "MultipleChoice": "2", "Judgement": "3",
             "Judgment": "3", "FillBlank": "4", "ShortAnswer": "5"}

thin = Side(style="thin", color="B7C4D6")
BORDER = Border(left=thin, right=thin, top=thin, bottom=thin)
HEAD_FILL = PatternFill("solid", fgColor="1F4E79")
HEAD_FONT = Font(name="微软雅黑", size=11, bold=True, color="FFFFFF")
BODY_FONT = Font(name="微软雅黑", size=10.5)
TITLE_FONT = Font(name="微软雅黑", size=16, bold=True, color="1F4E79")
SUB_FONT = Font(name="微软雅黑", size=10, color="595959")
RED_FILL = PatternFill("solid", fgColor="FFC7CE")
GREEN_FILL = PatternFill("solid", fgColor="E2EFDA")
BAND_FILL = PatternFill("solid", fgColor="F2F6FB")
SUM_FILL = PatternFill("solid", fgColor="DDEBF7")
CENTER = Alignment(horizontal="center", vertical="center", wrap_text=True)
LEFT = Alignment(horizontal="left", vertical="center", wrap_text=True)


def _f(v):
    try:
        return round(float(v), 2)
    except Exception:
        return 0.0


def _avg(lst):
    return round(sum(lst) / len(lst), 2) if lst else 0


def parse_exam_problem_list(exam_problem_list):
    """从整卷题目列表得到客观题分型（顺序、满分、题数）。"""
    groups = collections.OrderedDict()   # (TypeText, code) -> {total, count}
    for p in exam_problem_list:
        c = p.get("content", p)
        typ = c.get("Type") or c.get("type")
        if typ == "ShortAnswer":
            continue
        ttext = c.get("TypeText") or typ
        code = TYPE_CODE.get(typ, str(c.get("ProblemType", "")))
        key = (ttext, code)
        g = groups.setdefault(key, {"label": ttext, "code": code, "total": 0.0, "count": 0})
        g["total"] += float(c.get("score") or c.get("Score") or 0)
        g["count"] += 1
    return list(groups.values())


def build_midterm_workbook(out_path, title, subtitle, class_order, subj_problems,
                           exam_users, exam_details, corrections, exam_problem_list):
    obj_groups = parse_exam_problem_list(exam_problem_list)
    obj_max = sum(g["total"] for g in obj_groups)
    subj_max = sum(float(p["score"]) for p in subj_problems)
    total_max = obj_max + subj_max

    def fail_line():
        return total_max * 0.6

    rows = []
    for u in exam_users:
        uid = str(u["user_id"])
        det = exam_details.get(uid, {"by": {}, "grade": 0})
        by = det.get("by", {})
        obj = {g["label"]: _f(by.get(g["code"], 0)) for g in obj_groups}
        obj_sum = sum(obj.values())
        subj = {}
        per = corrections.get(uid, {})
        for p in subj_problems:
            pid = str(p["problem_id"])
            subj[pid] = _f((per.get(pid) or {}).get("score", 0))
        subj_sum = sum(subj.values())
        total = _f(u.get("score", 0))
        rows.append({"uid": uid, "class": u.get("tradition_class_name") or "", "number": u.get("number", ""),
                     "name": u.get("name", ""), "obj": obj, "obj_sum": obj_sum,
                     "subj": subj, "subj_sum": subj_sum, "total": total, "status": u.get("status"),
                     "warn": None})

    # 数据一致性检查（总分 = 客观 + 主观，主观按题型 = 三题之和）
    warn = []
    for r in rows:
        if abs(r["obj_sum"] + r["subj_sum"] - r["total"]) > 0.05:
            warn.append(f'{r["name"]}({r["number"]}): 客观 {r["obj_sum"]}+主观 {r["subj_sum"]} != 总分 {r["total"]}')
        det = exam_details.get(r["uid"], {"by": {}})
        if abs(float(det.get("by", {}).get("5", 0)) - r["subj_sum"]) > 0.05:
            warn.append(f'{r["name"]}({r["number"]}): 主观明细与题分不一致')
    if warn:
        raise SystemExit("数据不一致，请先运行 sync / fetch-exam-details 后重试：\n  " + "\n  ".join(warn[:12]))

    # 排序：班级顺序 -> 学号升序
    if not class_order:
        class_order = sorted({r["class"] for r in rows})
    order_idx = {c: i for i, c in enumerate(class_order)}
    rows.sort(key=lambda r: (order_idx.get(r["class"], 999), r["number"]))

    for r in rows:
        note = ""
        if r["status"] == 0 and r["total"] == 0 and r["subj_sum"] == 0 and r["obj_sum"] == 0:
            note = "未交卷（缺考）"
        elif r["total"] < fail_line():
            note = f"总分低于 {fail_line():g} 分"
        r["note"] = note

    wb = Workbook()

    # ================= Sheet1 期中成绩总表 =================
    ws = wb.active
    ws.title = "期中成绩总表"
    headers = ["序号", "班级", "学号", "姓名"] + \
              [f'{g["label"]}\n({g["total"]:g}分)' for g in obj_groups] + \
              [f"客观题小计\n({obj_max:g}分)"] + \
              [f'{p["name"]}\n({float(p["score"]):g}分)' for p in subj_problems] + \
              [f"主观题小计\n({subj_max:g}分)", f"总分\n({total_max:g}分)", "备注"]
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
    ws.row_dimensions[3].height = 36

    for i, r in enumerate(rows, 1):
        rr = 3 + i
        vals = [i, r["class"], r["number"], r["name"]] + \
               [r["obj"][g["label"]] for g in obj_groups] + [r["obj_sum"]] + \
               [r["subj"][str(p["problem_id"])] for p in subj_problems] + \
               [r["subj_sum"], r["total"], r["note"]]
        for c, v in enumerate(vals, 1):
            cell = ws.cell(row=rr, column=c, value=v)
            cell.border = BORDER; cell.font = BODY_FONT
            cell.alignment = LEFT if c == ncol else CENTER
        if r["total"] < fail_line():
            for c in range(1, ncol + 1):
                cell = ws.cell(row=rr, column=c)
                cell.fill = RED_FILL
                cell.font = Font(name="微软雅黑", size=10.5, bold=(c in (4, ncol - 1, ncol)), color="9C0006")
        elif total_max and r["total"] >= total_max * 0.9:
            for c in range(1, ncol + 1):
                ws.cell(row=rr, column=c).fill = GREEN_FILL
        elif i % 2 == 0:
            for c in range(1, ncol + 1):
                ws.cell(row=rr, column=c).fill = BAND_FILL
    ws.freeze_panes = "A4"
    ws.auto_filter.ref = f"A3:{get_column_letter(ncol)}{3 + len(rows)}"
    widths = [6, 12, 15, 10] + [9] * len(obj_groups) + [11] + [10] * len(subj_problems) + [11, 10, 18]
    for c, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(c)].width = w

    # ================= Sheet2 按班级统计 =================
    ws2 = wb.create_sheet("按班级统计")
    ws2.merge_cells("A1:M1")
    ws2["A1"] = "各班级成绩统计（按班级）"
    ws2["A1"].font = TITLE_FONT; ws2["A1"].alignment = Alignment(horizontal="center", vertical="center")
    ws2.row_dimensions[1].height = 28
    h2 = ["班级", "人数"] + [f'{g["label"]}均分' for g in obj_groups] + \
         [f'{p["name"]}均分' for p in subj_problems] + \
         ["主观题均分", "总分均分", "最高分", "最低分", f"及格率(≥{fail_line():g})", "90分以上人数"]
    for c, h in enumerate(h2, 1):
        cell = ws2.cell(row=2, column=c, value=h)
        cell.fill = HEAD_FILL; cell.font = HEAD_FONT; cell.alignment = CENTER; cell.border = BORDER
    ws2.row_dimensions[2].height = 30

    classes = [c for c in class_order if any(x["class"] == c for x in rows)] + \
              sorted({x["class"] for x in rows} - set(class_order))

    def class_vals(cls, g):
        return [cls, len(g)] + [_avg([x["obj"][gg["label"]] for x in g]) for gg in obj_groups] + \
               [_avg([x["subj"][str(p["problem_id"])] for x in g]) for p in subj_problems] + \
               [_avg([x["subj_sum"] for x in g]), _avg([x["total"] for x in g]),
                max(x["total"] for x in g), min(x["total"] for x in g),
                f"{sum(1 for x in g if x['total'] >= fail_line()) / len(g) * 100:.1f}%",
                sum(1 for x in g if x["total"] >= total_max * 0.9)]

    rr = 2
    for cls in classes:
        rr += 1
        vals = class_vals(cls, [x for x in rows if x["class"] == cls])
        for c, v in enumerate(vals, 1):
            cell = ws2.cell(row=rr, column=c, value=v)
            cell.border = BORDER; cell.font = BODY_FONT; cell.alignment = CENTER
    rr += 1
    vals = class_vals("合计", rows)
    for c, v in enumerate(vals, 1):
        cell = ws2.cell(row=rr, column=c, value=v)
        cell.border = BORDER; cell.font = Font(name="微软雅黑", size=10.5, bold=True)
        cell.alignment = CENTER; cell.fill = SUM_FILL
    for c, w in enumerate([13, 7] + [11] * (len(obj_groups) + len(subj_problems)) + [11, 10, 9, 9, 13, 13], 1):
        ws2.column_dimensions[get_column_letter(c)].width = w

    # ================= Sheet3 题型统计 =================
    ws3 = wb.create_sheet("题型统计")
    ws3.merge_cells("A1:H1")
    ws3["A1"] = f"题型得分统计（全体 {len(rows)} 人）"
    ws3["A1"].font = TITLE_FONT; ws3["A1"].alignment = Alignment(horizontal="center", vertical="center")
    ws3.row_dimensions[1].height = 28
    for c, h in enumerate(["题型 / 小题", "满分", "平均分", "最高分", "最低分", "满分人数", "得分率", "说明"], 1):
        cell = ws3.cell(row=2, column=c, value=h)
        cell.fill = HEAD_FILL; cell.font = HEAD_FONT; cell.alignment = CENTER; cell.border = BORDER
    items = []
    for gg in obj_groups:
        items.append((gg["label"], [x["obj"][gg["label"]] for x in rows], gg["total"], f'{gg["count"]} 题'))
    items.append(("客观题小计", [x["obj_sum"] for x in rows], obj_max, "各客观题型之和"))
    for p in subj_problems:
        items.append((p["name"], [x["subj"][str(p["problem_id"])] for x in rows], float(p["score"]), "主观题"))
    items.append(("主观题小计", [x["subj_sum"] for x in rows], subj_max,
                  " + ".join(p["name"] for p in subj_problems)))
    items.append(("总分", [x["total"] for x in rows], total_max, "客观题 + 主观题"))
    for i, (label, sc, mx, desc) in enumerate(items, 1):
        rr = 2 + i
        vals = [label, mx, _avg(sc), max(sc) if sc else 0, min(sc) if sc else 0,
                sum(1 for x in sc if abs(x - mx) < 1e-6),
                f"{(sum(sc) / (mx * len(sc)) * 100) if mx and sc else 0:.1f}%", desc]
        for c, v in enumerate(vals, 1):
            cell = ws3.cell(row=rr, column=c, value=v)
            cell.border = BORDER; cell.font = BODY_FONT
            cell.alignment = LEFT if c == 8 else CENTER
        if label in ("客观题小计", "主观题小计", "总分"):
            for c in range(1, 9):
                ws3.cell(row=rr, column=c).font = Font(name="微软雅黑", size=10.5, bold=True)
    for c, w in enumerate([14, 8, 10, 9, 9, 10, 9, 36], 1):
        ws3.column_dimensions[get_column_letter(c)].width = w

    # ================= Sheet4 总分分数段 =================
    ws4 = wb.create_sheet("总分分数段")
    ws4["A1"] = "总分分数段分布"
    ws4["A1"].font = TITLE_FONT
    ws4.merge_cells("A1:E1"); ws4["A1"].alignment = Alignment(horizontal="center", vertical="center")
    ws4.row_dimensions[1].height = 28
    for c, h in enumerate(["分数段", "人数", "占比", "累计人数", "累计占比"], 1):
        cell = ws4.cell(row=2, column=c, value=h)
        cell.fill = HEAD_FILL; cell.font = HEAD_FONT; cell.alignment = CENTER; cell.border = BORDER
    bands = [(0, 59), (60, 69), (70, 79), (80, 89), (90, 100)] if total_max == 100 else \
            [(0, 0.59), (0.6, 0.69), (0.7, 0.79), (0.8, 0.89), (0.9, 1.0)]
    cum = 0
    for i, (lo, hi) in enumerate(bands, 1):
        if total_max == 100:
            n = sum(1 for x in rows if lo <= x["total"] <= hi)
            lab = f"{lo}–{hi} 分"
        else:
            n = sum(1 for x in rows if lo * total_max <= x["total"] <= hi * total_max)
            lab = f"{int(lo * 100)}–{int(hi * 100)}%"
        cum += n
        vals = [lab, n, f"{n / len(rows) * 100:.1f}%", cum, f"{cum / len(rows) * 100:.1f}%"]
        for c, v in enumerate(vals, 1):
            cell = ws4.cell(row=2 + i, column=c, value=v)
            cell.border = BORDER; cell.font = BODY_FONT; cell.alignment = CENTER
    for c, w in enumerate([14, 9, 9, 10, 10], 1):
        ws4.column_dimensions[get_column_letter(c)].width = w

    wb.save(out_path)
    return {"n": len(rows), "classes": collections.Counter(r["class"] for r in rows),
            "total_avg": _avg([r["total"] for r in rows]),
            "fail": sum(1 for r in rows if r["total"] < fail_line())}
