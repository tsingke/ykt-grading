#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""雨课堂主观题批阅 / 成绩统计 / Excel 导出 一体化 CLI。

前置：已用 agent-browser 打开并微信扫码登录雨课堂（会话名默认 yuketang-grade）。

常用流程：
  python ytgrade.py pull        --classroom <classroom_id> --exam <exam_id> --university <university_id> --names "基本,程序阅读,综合程序设计"
  （阅读 answers_*.txt，依据 grading_rubric 生成 grading.json）
  python ytgrade.py submit      --classroom ... --exam ... --grading grading.json --apply
  python ytgrade.py sync        --classroom ... --exam ...
  python ytgrade.py verify      --classroom ... --exam ... --grading grading.json
  python ytgrade.py export-subjective --grading grading.json --out 主观题批阅成绩.xlsx
  python ytgrade.py fetch-exam-details --classroom ... --exam ...
  python ytgrade.py export-midterm --out 期中考试成绩表.xlsx

所有与雨课堂的交互均走浏览器已登录会话（页面需位于 changjiang.yuketang.cn 主域）。
"""
import argparse
import json
import os
import re
import sys
import time

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from yt_common import Browser, html_to_text, load_json, save_json, cb  # noqa: E402
import excel_subjective  # noqa: E402
import excel_midterm  # noqa: E402

CLASSROOM = EXAM = UNIVERSITY = ""
BROWSER = None


def home_url():
    return f"https://changjiang.yuketang.cn/subject?type=7&classroom={CLASSROOM}&exam_id={EXAM}&university_id={UNIVERSITY}"


def wpath(name):
    return os.path.join(ARGS.workdir, name)


def _match_student(users, uid):
    for u in users:
        if str(u.get("user_id")) == str(uid):
            return u
    return {}


# =====================================================================
# pull：拉取题目、名单、待批答卷
# =====================================================================
def cmd_pull(a):
    b = BROWSER
    b.ensure_host(home_url())
    c, e = CLASSROOM, EXAM
    raw = b.fetch_json(f"/v/exam/stats/subj_problem_list?classroom_id={c}&exam_id={e}&_={cb()}")
    plist = raw["data"]["problem_list"]
    names = [s.strip() for s in a.names.split(",")] if a.names else []
    problems = []
    for i, p in enumerate(plist):
        cc = p.get("content", p)
        body = cc.get("Body", "")
        problems.append({
            "problem_id": cc.get("problem_id") or cc.get("ProblemID"),
            "index": i,
            "name": names[i] if i < len(names) and names[i] else f"第{i + 1}题",
            "score": float(cc.get("score") or cc.get("Score") or 0),
            "type_text": cc.get("TypeText", ""),
            "body_text": html_to_text(body),
            "img_urls": re.findall(r'<img[^>]+src="([^"]+)"', body),
        })
    save_json(wpath("problems.json"), {"classroom_id": c, "exam_id": e,
                                       "university_id": a.university, "problems": problems})

    # 整卷题目列表（用于按题型统计：客观题题型/分值）
    try:
        ep = b.fetch_json(f"/v/exam/stats/problem_list?classroom_id={c}&exam_id={e}&type=7&leaf_type_id={e}&_={cb()}")
        save_json(wpath("exam_problem_list.json"), ep.get("data", ep))
    except Exception as ex:
        print("  [warn] 拉取整卷题目列表失败:", ex)

    # 学生名单（含班级、总分）
    try:
        eu = b.fetch_json(f"/v/exam/stats/user?classroom_id={c}&exam_id={e}&page=1&page_size=1000&_={cb()}")
        save_json(wpath("exam_users.json"), eu["data"]["user_list"])
    except Exception as ex:
        print("  [warn] 拉取考试用户列表失败:", ex)

    answers_all = load_json(wpath("answers.json"), {})
    summary = []
    for p in problems:
        pid = str(p["problem_id"])
        s0 = b.fetch_json(f"/v/exam/stats/subj_user_list?classroom_id={c}&exam_id={e}&problem_id={pid}"
                          f"&page=1&page_size=10000&status=0&search_value=&order_key=&reverse=0&_={cb()}")
        s1 = b.fetch_json(f"/v/exam/stats/subj_user_list?classroom_id={c}&exam_id={e}&problem_id={pid}"
                          f"&page=1&page_size=10000&status=1&search_value=&order_key=&reverse=0&_={cb()}")
        un = s0["data"]["user_exercise_list"]
        gd = s1["data"]["user_exercise_list"]
        save_json(wpath(f"subj_un_{pid}.json"), un)
        save_json(wpath(f"subj_s1_{pid}.json"), gd)

        ans = []
        for u in un:
            ans.append({"user_id": u["user_id"], "name": u.get("name", ""), "number": u.get("number", ""),
                        "submit_time": u.get("submit_time", ""),
                        "text": html_to_text(u.get("words") or ""), "raw": u.get("words") or ""})
        answers_all[pid] = ans
        # 便于人工/模型阅读的文本文件
        with open(wpath(f"answers_{p['index']}_{p['name']}.txt"), "w", encoding="utf-8") as f:
            for i, r in enumerate(ans):
                f.write(f"===== #{i} {r['name']} {r['number']} uid={r['user_id']} =====\n{r['text']}\n\n")
        summary.append((p["name"], p["score"], len(un), len(gd)))

    save_json(wpath("answers.json"), answers_all)
    print(f"工作目录: {wpath('')}")
    for nm, sc, nu, ng in summary:
        print(f"  · {nm}（{sc:g}分）：待批 {nu} 份，已批 {ng} 份")
    print("已生成：problems.json / exam_users.json / exam_problem_list.json / answers.json / answers_*.txt")


# =====================================================================
# submit：批量提交分数与评语
# =====================================================================
SUBMIT_JS = """
(async()=>{
  const items = %s;
  const csrf = (document.cookie.match(/csrftoken=([^;]+)/) || [])[1] || '';
  const headers = {'Content-Type':'application/json;charset=UTF-8','Accept':'application/json, text/plain, */*',
    'X-CSRFToken':csrf,'classroom-id':'%s','university-id':'%s','Xt-Agent':'web','uv-id':'%s','xtbz':'ykt'};
  const out = [];
  for (const it of items) {
    // 关键：remark 与 teacher_score 必须一起带，否则评语不会写入后台（只写 comment.content 会被丢弃）
    const body = {classroom_id:'%s', exam_id:'%s', problem_id: it.problem_id, user_id: it.user_id,
                  dt: Date.now(), type:'string', score: it.score, comment: {content: it.comment},
                  remark: it.comment, teacher_score: it.score};
    try {
      const r = await fetch('/v/exam/correct_subj', {method:'POST', headers, body: JSON.stringify(body)});
      const t = await r.text();
      let ok = false; try { ok = JSON.parse(t).success === true; } catch(e) {}
      out.push({problem_id: it.problem_id, user_id: it.user_id, name: it.name, score: it.score, status: r.status, ok});
    } catch (e) {
      out.push({problem_id: it.problem_id, user_id: it.user_id, name: it.name, score: it.score, status: 0, ok: false, err: String(e)});
    }
    await new Promise(r => setTimeout(r, %d));
  }
  return JSON.stringify(out);
})()
"""


def cmd_submit(a):
    b = BROWSER
    grading = load_json(a.grading)
    if not grading:
        raise SystemExit("grading.json 为空或不存在: " + a.grading)
    probs = {str(p["problem_id"]): p for p in load_json(wpath("problems.json"))["problems"]}
    errors = []
    for i, it in enumerate(grading):
        pid = str(it.get("problem_id") or it.get("pid"))
        if pid not in probs:
            errors.append(f"#{i} 未知 problem_id: {pid}")
            continue
        sc = float(it.get("score", -1))
        if sc < 0 or sc > probs[pid]["score"]:
            errors.append(f"#{i} {it.get('name')} 分数越界: {sc}（满分 {probs[pid]['score']:g}）")
        if not str(it.get("comment", "")).strip():
            errors.append(f"#{i} {it.get('name')} 缺少评语")
    if errors:
        raise SystemExit("grading.json 校验失败：\n  " + "\n  ".join(errors[:20]))

    if not a.apply:
        from collections import Counter
        c = Counter(str(it.get("problem_id") or it.get("pid")) for it in grading)
        print("【DRY RUN】共 %d 条待提交，未实际写入。确认无误后加 --apply 提交。" % len(grading))
        for pid, n in c.items():
            print(f"  · {probs[pid]['name']}: {n} 条")
        return

    b.ensure_host(home_url())
    submitted = load_json(wpath("submitted.json"), [])
    done_keys = {(str(x["problem_id"]), str(x["user_id"])) for x in submitted}
    todo = [it for it in grading if (str(it.get("problem_id") or it.get("pid")), str(it["user_id"])) not in done_keys]
    print(f"待提交 {len(todo)} 条（已提交 {len(submitted)} 条）")
    total_ok = 0
    for i in range(0, len(todo), a.batch):
        chunk = todo[i:i + a.batch]
        payload = [{"problem_id": int(it.get("problem_id") or it.get("pid")), "user_id": int(it["user_id"]),
                    "name": it.get("name", ""), "score": float(it["score"]), "comment": it["comment"]}
                   for it in chunk]
        js = SUBMIT_JS % (json.dumps(payload, ensure_ascii=False), CLASSROOM, UNIVERSITY, UNIVERSITY,
                          CLASSROOM, EXAM, a.delay_ms)
        res = b.eval_json(js)
        oks = [r for r in res if r.get("ok")]
        for r in oks:
            it = next(x for x in chunk if str(x["user_id"]) == str(r["user_id"]))
            submitted.append({"problem_id": int(r["problem_id"]), "user_id": r["user_id"], "name": r.get("name", ""),
                              "score": float(it["score"]), "comment": it["comment"]})
        total_ok += len(oks)
        save_json(wpath("submitted.json"), submitted)
        bads = [r for r in res if not r.get("ok")]
        print(f"  batch {i // a.batch + 1}: ok={len(oks)} bad={len(bads)}" + (f" {bads[:3]}" if bads else ""))
        time.sleep(0.3)
    print(f"完成：成功 {total_ok} / {len(todo)}。下一步建议运行 sync 与 verify 核验。")


# =====================================================================
# sync：刷新后台数据（用户列表、各题分数、逐题评语 corrections.json）
# =====================================================================
SYNC_CORR_JS = """
(async()=>{
  const qs = %s;
  const out = [];
  for (const [pid, uid] of qs) {
    const r = await fetch('/v/exam/correction?classroom_id=%s&exam_id=%s&user_id=' + uid + '&problem_id=' + pid + '&_=' + Date.now(),
                          {headers: {'Accept': 'application/json'}});
    const j = await r.json();
    const d = j.data || {};
    out.push({pid: pid, uid: uid, score: d.score, comment: ((d.comment || {}).content) || ''});
    await new Promise(r => setTimeout(r, 55));
  }
  return JSON.stringify(out);
})()
"""


def cmd_sync(a):
    b = BROWSER
    b.ensure_host(home_url())
    c, e = CLASSROOM, EXAM
    problems = load_json(wpath("problems.json"))["problems"]

    # 1) 最新总分列表与整卷题目
    eu = b.fetch_json(f"/v/exam/stats/user?classroom_id={c}&exam_id={e}&page=1&page_size=1000&_={cb()}")
    save_json(wpath("exam_users.json"), eu["data"]["user_list"])
    try:
        ep = b.fetch_json(f"/v/exam/stats/problem_list?classroom_id={c}&exam_id={e}&type=7&leaf_type_id={e}&_={cb()}")
        save_json(wpath("exam_problem_list.json"), ep.get("data", ep))
    except Exception as ex:
        print("  [warn] exam_problem_list 刷新失败:", ex)

    # 2) 各题 status=1 最新分数 + 逐人 correction（分数+评语）
    corrections = load_json(wpath("corrections.json"), {})
    qs = []
    counts = []
    for p in problems:
        pid = str(p["problem_id"])
        s1 = b.fetch_json(f"/v/exam/stats/subj_user_list?classroom_id={c}&exam_id={e}&problem_id={pid}"
                          f"&page=1&page_size=10000&status=1&search_value=&order_key=&reverse=0&_={cb()}")
        gd = s1["data"]["user_exercise_list"]
        save_json(wpath(f"subj_s1_{pid}.json"), gd)
        counts.append((p["name"], len(gd)))
        for u in gd:
            qs.append([int(pid), int(u["user_id"])])
    for i in range(0, len(qs), 35):
        chunk = qs[i:i + 35]
        js = SYNC_CORR_JS % (json.dumps(chunk), c, e)
        res = b.eval_json(js)
        for r in res:
            corrections.setdefault(str(r["uid"]), {}).setdefault(str(r["pid"]), {})
            corrections[str(r["uid"])][str(r["pid"])] = {"score": float(r["score"]),
                                                         "comment": (r.get("comment") or "").strip()}
        save_json(wpath("corrections.json"), corrections)
    print("已同步 corrections.json：学生 %d 人" % len(corrections))
    for nm, n in counts:
        print(f"  · {nm}: 已批 {n} 份")
    print("下一步可运行 verify / export-subjective / export-midterm。")


# =====================================================================
# verify：比对 grading.json 与后台实际分数/评语
# =====================================================================
def cmd_verify(a):
    corr = load_json(wpath("corrections.json"))
    if corr is None:
        raise SystemExit("缺少 corrections.json，请先运行 sync")
    grading = load_json(a.grading)
    if grading is None:
        raise SystemExit("grading.json 不存在")
    bad_score, bad_comment, missing = [], [], []
    for it in grading:
        uid, pid = str(it["user_id"]), str(it.get("problem_id") or it.get("pid"))
        rec = (corr.get(uid) or {}).get(pid)
        if not rec:
            missing.append((it.get("name"), pid))
            continue
        if abs(float(rec["score"]) - float(it["score"])) > 1e-6:
            bad_score.append((it.get("name"), rec["score"], it["score"]))
        if (rec["comment"] or "").strip() != str(it["comment"]).strip():
            bad_comment.append((it.get("name"), (rec["comment"] or "")[:30], str(it["comment"])[:30]))
    print(f"核验 {len(grading)} 条：分数不一致 {len(bad_score)}，评语不一致 {len(bad_comment)}，后台缺失 {len(missing)}")
    for x in bad_score[:8]:
        print("  [分数]", x)
    for x in bad_comment[:8]:
        print("  [评语]", x)
    if not (bad_score or bad_comment or missing):
        print("全部一致 ✔")
    else:
        raise SystemExit(1)


# =====================================================================
# fetch-exam-details：逐学生获取 /exam_room/problem_results（逐题型得分）
# =====================================================================
DETAIL_JS = """
(async()=>{
  const r = await fetch('/exam_room/problem_results?exam_id=%s&_=' + Date.now(),
                        {headers: {'Accept': 'application/json', 'x-client': 'web', 'xtbz': 'cloud'}});
  const j = await r.json();
  if (!j.data) return JSON.stringify({err: j.errmsg || 'nodata'});
  const pr = j.data.problem_results || [];
  const by = {};
  pr.forEach(x => { by[String(x.problem_type)] = (by[String(x.problem_type)] || 0) + (x.grade || 0); });
  return JSON.stringify({grade: j.data.grade, by, n: pr.length});
})()
"""


def cmd_fetch_exam_details(a):
    b = BROWSER
    b.ensure_host(home_url())
    users = load_json(wpath("exam_users.json"))
    if not users:
        raise SystemExit("缺少 exam_users.json，请先运行 pull")
    details = load_json(wpath("exam_details.json"), {})
    todo = [u for u in users if a.force or str(u["user_id"]) not in details]
    print(f"待抓取 {len(todo)} / {len(users)} 人")
    t0 = time.time()
    for n, u in enumerate(todo, 1):
        uid = str(u["user_id"])
        try:
            # 1) 在 changjiang.yuketang.cn 域下申请一次性 token
            urljs = (f"fetch('/v/exam/stats/access_token?exam_id={EXAM}&classroom_id={CLASSROOM}&user_id={uid}"
                     f"&is_offline=0&_='+Date.now()).then(r=>r.json()).then(j=>j.data&&j.data.redirect_url||'')")
            url = b.eval_js(urljs)
            if not url:
                print("  [warn] no redirect_url:", uid, flush=True)
                b.open(home_url())
                continue
            # 2) 打开跳转链接（在 changjiang-exam.yuketang.cn 写入该生 cookie 并进入结果页）
            b.open(url)
            # 3) 取逐题结果，按题型汇总
            res = b.eval_json(DETAIL_JS % EXAM)
            if "err" in res:
                print("  [warn]", uid, res, flush=True)
            res["name"] = u.get("name", "")
            details[uid] = res
            if n % 15 == 0:
                save_json(wpath("exam_details.json"), details)
                print(f"  progress {n}/{len(todo)} elapsed={time.time() - t0:.1f}s", flush=True)
            # 4) 回到主域，供下一位学生取 token
            b.open(home_url())
        except Exception as ex:
            print("  [err]", uid, repr(ex)[:160], flush=True)
            try:
                b.open(home_url())
            except Exception:
                pass
    save_json(wpath("exam_details.json"), details)
    print(f"完成：exam_details.json 共 {len(details)} 人")


# =====================================================================
# export-subjective / export-midterm
# =====================================================================
def cmd_export_subjective(a):
    problems = load_json(wpath("problems.json"))["problems"]
    corr = load_json(wpath("corrections.json"))
    users = load_json(wpath("exam_users.json"), [])
    if corr is None:
        raise SystemExit("缺少 corrections.json，请先运行 sync")
    if a.names:
        nm = [s.strip() for s in a.names.split(",")]
        for i, p in enumerate(problems):
            if i < len(nm) and nm[i]:
                p["name"] = nm[i]
    out = os.path.expanduser(a.out)
    os.makedirs(os.path.dirname(out), exist_ok=True)
    title = a.title or "主观题批阅成绩表"
    mx = sum(float(p["score"]) for p in problems)
    subtitle = (a.subtitle or f"满分：{' + '.join(p['name'] + f' {float(p['score']):g}' for p in problems)} = {mx:g} 分"
                " ｜  红底＝有空白/0分题；黄底＝总分低于满分60%；浅绿＝该题满分")
    n, st = excel_subjective.build_subjective_workbook(out, title, subtitle, problems, corr, users)
    print(f"已导出: {out}（{n} 人；红底 {st['red']}，黄底 {st['yellow']}）")


def cmd_export_midterm(a):
    users = load_json(wpath("exam_users.json"))
    details = load_json(wpath("exam_details.json"))
    corr = load_json(wpath("corrections.json"))
    epl = load_json(wpath("exam_problem_list.json"))
    probs = load_json(wpath("problems.json"))["problems"]
    for nm, obj in (("exam_users.json", users), ("exam_details.json", details),
                    ("corrections.json", corr), ("exam_problem_list.json", epl)):
        if obj is None:
            raise SystemExit(f"缺少 {nm}，请先运行 pull / sync / fetch-exam-details")
    if a.names:
        nm = [s.strip() for s in a.names.split(",")]
        for i, p in enumerate(probs):
            if i < len(nm) and nm[i]:
                p["name"] = nm[i]
    class_order = [s.strip() for s in a.class_order.split(",")] if a.class_order else None
    out = os.path.expanduser(a.out)
    os.makedirs(os.path.dirname(out), exist_ok=True)
    title = a.title or "期中考试成绩表"
    obj_total = sum(g["total"] for g in excel_midterm.parse_exam_problem_list(epl))
    subj_total = sum(float(p["score"]) for p in probs)
    subtitle = a.subtitle or (f"试卷满分 {obj_total + subj_total:g} 分：客观题 {obj_total:g} 分（"
                              + " + ".join(f'{g["label"]} {g["total"]:g}' for g in excel_midterm.parse_exam_problem_list(epl))
                              + f"） + 主观题 {subj_total:g} 分（"
                              + " + ".join(f'{p["name"]} {float(p["score"]):g}' for p in probs)
                              + "） ｜ 按班级、学号升序 ｜ 浅红：低于 60% 或缺考；浅绿：≥90%")
    info = excel_midterm.build_midterm_workbook(out, title, subtitle, class_order, probs, users, details, corr, epl)
    print(f"已导出: {out}（{info['n']} 人，总分均分 {info['total_avg']}，低于60% {info['fail']} 人）")
    print("  班级人数:", dict(info["classes"]))


# =====================================================================
def main():
    p = argparse.ArgumentParser(description="雨课堂主观题批阅 / 成绩统计 / Excel 导出")
    common = argparse.ArgumentParser(add_help=False)
    common.add_argument("--session", default="yuketang-grade", help="agent-browser 会话名")
    common.add_argument("--classroom", required=True, help="classroom_id")
    common.add_argument("--exam", required=True, help="exam_id")
    common.add_argument("--university", default=None, help="university_id（见批改页 URL 参数）")
    common.add_argument("--workdir", default=None, help="数据目录（默认 ~/Workspace/Output/ytgrade_<exam>）")
    sub = p.add_subparsers(dest="cmd", required=True)

    sp = sub.add_parser("pull", parents=[common], help="拉取题目、名单、待批答卷（只读）")
    sp.add_argument("--names", default="", help="主观题显示名，逗号分隔，如 基本,程序阅读,综合程序设计")

    sp = sub.add_parser("submit", parents=[common], help="提交分数与评语（需 --apply 才真正写入）")
    sp.add_argument("--grading", required=True, help="grading.json 路径")
    sp.add_argument("--apply", action="store_true", help="真正提交（不加则 dry-run）")
    sp.add_argument("--batch", type=int, default=12)
    sp.add_argument("--delay-ms", type=int, default=160)

    sp = sub.add_parser("sync", parents=[common], help="刷新后台分数/评语与名单（只读）")
    sp = sub.add_parser("verify", parents=[common], help="比对 grading.json 与后台是否一致")
    sp.add_argument("--grading", required=True)

    sp = sub.add_parser("fetch-exam-details", parents=[common], help="逐学生抓取按题型客观题/主观题得分")
    sp.add_argument("--force", action="store_true", help="忽略缓存重新抓取")

    sp = sub.add_parser("export-subjective", parents=[common], help="导出主观题批阅成绩表")
    sp.add_argument("--out", required=True)
    sp.add_argument("--title", default="")
    sp.add_argument("--subtitle", default="")
    sp.add_argument("--names", default="")

    sp = sub.add_parser("export-midterm", parents=[common], help="导出期中考试总成绩表（按班级、学号）")
    sp.add_argument("--out", required=True)
    sp.add_argument("--title", default="")
    sp.add_argument("--subtitle", default="")
    sp.add_argument("--names", default="")
    sp.add_argument("--class-order", default="", help="班级顺序，逗号分隔（默认按班名排序）")

    global ARGS, CLASSROOM, EXAM, UNIVERSITY, BROWSER
    ARGS = p.parse_args()
    if not ARGS.university:
        p.error("必须提供 --university（从批改页 URL 的 university_id 参数获取）")
    CLASSROOM, EXAM, UNIVERSITY = str(ARGS.classroom), str(ARGS.exam), str(ARGS.university)
    if not ARGS.workdir:
        ARGS.workdir = os.path.expanduser(f"~/Workspace/Output/ytgrade_{EXAM}")
    ARGS.workdir = os.path.expanduser(ARGS.workdir)
    os.makedirs(ARGS.workdir, exist_ok=True)
    BROWSER = Browser(ARGS.session)

    {"pull": cmd_pull, "submit": cmd_submit, "sync": cmd_sync, "verify": cmd_verify,
     "fetch-exam-details": cmd_fetch_exam_details, "export-subjective": cmd_export_subjective,
     "export-midterm": cmd_export_midterm}[ARGS.cmd](ARGS)


if __name__ == "__main__":
    main()
