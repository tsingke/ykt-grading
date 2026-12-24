---
name: ykt-grading
description: 雨课堂（长江雨课堂）期中/期末考试主观题批阅与成绩导出全流程。当用户提到「雨课堂」「主观题批改」「批阅学生试卷/期中试卷」「给试卷打分写评语」「按班级学号导出期中成绩表」「把客观题题型得分和总分做成 Excel」「统计考试分数」或给出 changjiang.yuketang.cn 的 subject / papersummary / classroom_id / exam_id 链接时，必须使用本技能。覆盖：扫码登录会话、拉取题目与学生答卷、按题型与老师口径打分写评语、批量提交、核验、同步老师手动改分，以及导出规范美观的主观题批阅成绩表与期中成绩总表（含单选/填空/主观各题、按班级学号排序、统计表与重点标注）。
---

> **制作信息**：作者 张庆科（GitHub [@tsingke](https://github.com/tsingke)）｜《面向对象程序设计》课程 ｜ MIT License · 2026 ｜ 项目主页：https://github.com/tsingke/ykt-grading

# 雨课堂期中考试主观题批阅与成绩导出

一套经过真实课堂验证的全流程：通过 `agent-browser` 复用已登录的雨课堂会话，直接调用页面同源接口
拉答卷、提交分数与评语，同步全部后台数据，最后用 `openpyxl` 生成带格式的 Excel。

**为什么不手动点页面**：批改页的「极速打分」在关闭题干弹窗时会自动提交默认分（容易误触），
且上百份答卷逐份手点极慢。脚本批量提交可控、可校验，评语不会丢。

## 依赖与前置

- `agent-browser` CLI 已在 PATH，且有带图形界面的浏览器（扫码登录用）。
- Python 3.10+，需 `openpyxl`（macOS 可用 `/opt/homebrew/bin/python3.14`）。
- 你需要知道三个参数（用户在 URL 或课程里给出）：
  - `classroom_id`、`exam_id`、`university_id`（从批改页 URL 里可以直接看到）。
  - 批改页 URL 形如：`https://changjiang.yuketang.cn/subject?type=7&classroom={cid}&exam_id={eid}&university_id={uid}`

所有命令里的脚本路径统一记为 `$SKILL_DIR/scripts/ytgrade.py`（本仓库的 `scripts/` 目录）；
数据工作目录 `$WORK` 默认 `~/Workspace/Output/ytgrade_{exam_id}`，也可 `--workdir` 指定。
浏览器会话名默认 `yuketang-grade`。

## 快速总览（命令一览）

```bash
PY=/opt/homebrew/bin/python3.14
SKILL_DIR="<本仓库路径>"
Y="$PY $SKILL_DIR/scripts/ytgrade.py"
C="--classroom <classroom_id> --exam <exam_id> --university <university_id>"
```

| 子命令 | 作用 | 是否写数据到雨课堂 |
|---|---|---|
| `pull` | 拉题目、整卷题型分值、学生名单、待批答卷（生成 answers_*.txt） | 只读 |
| `submit --grading g.json [--apply]` | 批量提交分数+评语（不加 `--apply` 仅 dry-run） | **写** |
| `sync` | 刷新后台最新分数、评语（corrections.json）、名单 | 只读 |
| `verify --grading g.json` | 比对本地评分表与后台分数/评语是否一致 | 只读 |
| `fetch-exam-details` | 逐学生抓取试卷逐题得分（按题型汇总客观题/主观题） | 只读 |
| `export-subjective --out x.xlsx` | 导出《主观题批阅成绩表》（含评语明细/统计/重点标注） | 只读 |
| `export-midterm --out x.xlsx` | 导出《期中考试成绩表》（按班级学号、各题型得分、总分） | 只读 |

## 工作流程

### 阶段 0：建会话、登录

1. 在 Bash 里设：`export AGENT_BROWSER_SESSION="yuketang-grade"`
2. 打开批改页并检查标题：
   ```bash
   agent-browser open "https://changjiang.yuketang.cn/subject?type=7&classroom=<classroom_id>&exam_id=<exam_id>&university_id=<university_id>"
   agent-browser get title
   ```
   - 若出现「长江雨课堂网页版-登录」：截屏告诉用户扫码（微信/雨课堂 APP），等待其确认后刷新检查。
   - 已登录会显示「雨课堂-主观题批改」。若会话过期/未登录不要尝试读取/打印 cookie，直接请用户扫码。
3. 记录用户给出的主观题题名（页面 tab 上，例如「基本 / 程序阅读 / 综合程序设计」），后面 `--names` 用。

### 阶段 1：拉取题目与答卷（pull）

```bash
$Y pull $C --names "基本,程序阅读,综合程序设计 --workdir $WORK"
```
- 输出 `problems.json`（题干文本、分值、图片 URL）、`exam_users.json`（全名单含班级/总分/status）、
  `exam_problem_list.json`（整卷各题题型分值）、`answers.json`、每题的 `answers_{n}_{名}.txt`。
- 读 `problems.json` 里的 `body_text` 看题干；有 `img_urls` 的用 `curl` 下载后 Read（如图 1 示意图）。
- 确认每道题分值、评分要求；若某题已有老师已批样本（已批数 > 0），先 `sync` 后抽 3–5 份读分数校准口径。

### 阶段 2：批阅（核心，质量取决于这里）

先读 `references/grading_rubric.md`（口径+分档锚点）和 `references/comment_templates.md`（评语写法），
参考 `references/case_study.md` 的评分样例。

1. **通读全部待批答卷**：`Read answers_*.txt`（可按题分批读，别漏）。空答卷单独记下。
2. **逐份打分**（建议按题型做，如：基本 → 程序阅读 → 综合程序设计）：
   - 满分评语从「满分评语池」选用：简洁、真诚、适当多元化（如「作答很好，再接再厉！」「完成得很棒，继续保持！」），同一批内轮换，避免机械重复；8–12 字
   - 非满分：简洁专业、指出缺什么/错在哪+怎么改+鼓励（30–90 字，见模板）
   - 空白卷 0 分 + 鼓励评语；极小作答按 rubric 给 0–1 分
   - 宽容小语法错；结构/概念错误按分档扣；遵守题目特别规则（如综合题非空白最低 5 分、提分小幅）
3. **先给老师看口径**：批量提交前，若存在特殊规则（最低分、提分幅度、满分评语等）用一两句确认，
   或先抽 5 份样例给老师过目（若用户已给出明确规则可直接执行）。
4. **写 `$WORK/grading.json`**：JSON 数组，每条：
   ```json
   {"problem_id": 100000001, "user_id": 10000001, "name": "张三", "number": "202500010001",
    "score": 8, "comment": "概念表述有误：仅返回值类型不同不能构成重载；再补上引用版本就完整了，加油！"}
   ```
   - `problem_id` 取 `problems.json` 的 `problem_id`；`user_id` 取 `answers.json`。
   - 可直接用 Python 由分数字典+评语字典合成，避免手抄 uid 出错（务必用 `answers_*.txt` 里的 `uid=`）。
   - `submit` 前自检：每份待批答卷都有一条记录（尤其空白卷）。
5. 需要二次调分时：修改 `grading.json` 对应条目后再 `submit --apply`（覆盖更新），并把评语同步调整。

### 阶段 3：提交（submit）

```bash
$Y submit $C --grading "$WORK/grading.json"           # dry-run 先看条数
$Y submit $C --grading "$WORK/grading.json" --apply   # 真正写入
```
- 脚本会校验：problem_id 存在、分数不越界、评语非空；每批 12 条、间隔 160ms。
- **关键**：payload 同时带 `comment.content`、`remark`、`teacher_score`，否则评语不落库（`remark` 才是评语生效字段）——脚本已内置。
- 提交成功后写 `$WORK/submitted.json`（断开重跑会跳过已成功条目）。
- 若中途部分失败，报错会列出，重跑即可。

### 阶段 4：同步与核验（sync / verify）

```bash
$Y sync $C
$Y verify $C --grading "$WORK/grading.json"
```
- `sync` 重新拉：`exam_users.json`（最新总分）、各题 `status=1` 列表、逐人 `corrections.json`（后台实际分数+评语）。
- `verify` 输出「分数不一致 / 评语不一致 / 后台缺失」计数；应为全 0 并打印「全部一致 ✔」。
- 若老师在此期间手动改过分数：**以后台为准，保留老师改动**，不要重新提交覆盖；
  必要时把本地 grading.json 对应项对齐老师的分数即可（导出用的 `corrections.json` 已是后台值）。

### 阶段 5：导出主观题批阅成绩表

```bash
$Y export-subjective $C \
  --names "基本,程序阅读,综合程序设计" \
  --title "面向对象程序设计 · 主观题批阅成绩表" \
  --out "$WORK/主观题批阅成绩表.xlsx"
```
生成 4 个工作表：
1. `成绩总表`：序号/学号/姓名/各题得分/总分/得分率/备注；红底＝有 0 分题，黄底＝总分 <60%，浅绿＝该题满分。
2. `评语明细`：每生每题评语。
3. `分数统计`：各题满分/均分/最高/最低/满分人数 + 总分行。
4. `重点标注学生`：只列红/黄学生 + 问题说明。

### 阶段 6：导出期中考试成绩表（按班级、学号、含客观题）

```bash
# 1) 逐学生抓试卷结果，按题型汇总客观题/主观题得分（约 1.5 分钟 / 128 人）
$Y fetch-exam-details $C
# 2) 导出
$Y export-midterm $C \
  --class-order "班级A,班级B,班级C" \
  --names "基本,程序阅读,综合程序设计" \
  --title "面向对象程序设计 期中考试成绩表" \
  --out "$WORK/期中考试成绩表.xlsx"
```

- `fetch-exam-details`：对每个学生申请一次性 `access_token` → 打开跳转链接 → 在 changjiang-exam 域取
  `/exam_room/problem_results` 按 `problem_type` 汇总（1 单选 / 4 填空 / 5 主观）→ 回主域。
  **token 必须即时使用**；每生约 0.7 秒，写入 `exam_details.json`，中断可续跑（已抓的跳过）。
  未交卷学生也会得到 n=0 的记录。
- `export-midterm` 的数据源：`exam_users.json`（总分/班级/学号/status）、`exam_details.json`（各题型客观分）、
  `corrections.json`（主观题逐题分）、`exam_problem_list.json`（题型定义）。
  脚本做一致性断言：`客观小计 + 主观小计 = 总分`、`主观各题之和 = problem_results 主观分`；
  不一致会列出学生（通常是分数刚改完缓存未同步）——重新 `sync` + 重跑 `fetch-exam-details` 即可。
- 生成 4 个工作表（见 README 截图）：
  1. `期中成绩总表`：序号/班级/学号/姓名/单选题/填空题/客观题小计/各主观题/主观题小计/总分/备注；
     按班级顺序+学号升序；红底 <60% 或缺考；浅绿 ≥90%。
  2. `按班级统计`：各班人数、各题型均分、主观题均分、总分均分、最高/最低、及格率、90+ 人数、合计行。
  3. `题型统计`：各题型（含客观小计/主观小计/总分）满分/均分/最高/最低/满分人数/得分率/说明。
  4. `总分分数段`：0–59/60–69/70–79/80–89/90–100 人数、占比、累计。
- 导出前若改过分数务必先 `sync`（让 exam_users 总分 & corrections 同步），必要时 `fetch-exam-details --force`。

### 阶段 7：收尾与汇报

- 向用户汇报：各题平均分、满分/低分人数、调分情况、未交卷名单、输出文件绝对路径。
- 若用户要求「表格同步更新」：在后台变化后重跑 `sync` + 两个 export 覆盖即可。
- 浏览器会话留着即可（1 小时空闲自动关）；不需要时 `agent-browser close`。

## 评分口径速查（详见 grading_rubric.md）

- **基本 10**：概念 5（同一作用域/同名/参数列表不同/编译器匹配，返回值不算）＋ 两个 swap 重载 5（引用版+指针版）。
  只写一个版本→8；漏函数名→9；传值交换/同签名→扣；概念错+代码坏→3。
- **程序阅读 10**：逐行核对 8 行输出（3 构造 + `60 50 30 10` + 3 析构）。
  `~`→`-`、漏 `+`、错别字可满分；漏中间输出→7；数值错→6；只写输出行→4；顺序乱→1–4；空白→0。
- **综合设计 20**：普通构造 4＋深拷贝 4＋修改 3＋友元比较「元素和」5＋析构 3。
  常见扣分：浅拷贝、`new int(N)`、友元写成逐元素相等/比 N、析构漏 `~` 或 `delete`。
  **非空白最低 5 分**（空白 0），代码多但低分的只小幅提（+1~+2，严重问题到 5–7），提分不能太多。
- **评语**：满分从评语池选用简洁多元的鼓励句（8–12 字，适当轮换，如「作答很好，再接再厉！」）；非满分按模板；空白卷也要给鼓励评语。

## 故障排查

| 症状 | 处理 |
|---|---|
| 打开链接跳到登录页 | 请用户用微信/雨课堂 APP 扫码；不要把 cookie 打到输出里（安全策略会拦截） |
| `fetch` 返回 HTML（登录页） | 当前页面不在 `changjiang.yuketang.cn` 或会话过期；`ensure_host` 会重开批改页，仍不行重新扫码 |
| 提交 success 但评语为空 | payload 少了 `remark`/`teacher_score`；脚本已带，别手写请求 |
| `ERR_HTTP_RESPONSE_CODE_FAILURE` | access_token 过期；每生实时申请立刻打开（`fetch-exam-details` 已这样实现） |
| 总分与题型合计不一致 | 分数改完 `/v/exam/stats/user` 有缓存；重新 `sync` 后再 `fetch-exam-details --force` |
| 页面错误提交了默认分 | 立刻对该生补一条正确分数的提交（覆盖），并补评语 |
| 输出 Excel 顺序不对 | `--class-order` 指定班级顺序；班内按学号字符串升序（等长学号直接可比） |

## 参考文件

- `references/grading_rubric.md` — 评分口径、分档锚点、低分保护、自查清单（**批阅前必读**）
- `references/comment_templates.md` — 评语写法公式 + 真实评语库（按分档）
- `references/api_reference.md` — 全部雨课堂接口、字段、payload、分页与注意事项
- `references/case_study.md` — 匿名化案例：考试结构、统计结果、调分规则与踩坑复盘
- `scripts/ytgrade.py` — 一站式 CLI（pull / submit / sync / verify / fetch-exam-details / export-subjective / export-midterm）
- `scripts/excel_subjective.py`、`scripts/excel_midterm.py`、`scripts/yt_common.py` — Excel 生成与公共工具


## 制作信息

- **作者**：张庆科（GitHub：[@tsingke](https://github.com/tsingke)）
- **课程**：《面向对象程序设计》
- **项目主页**：https://github.com/tsingke/ykt-grading
- **在线介绍页**：https://tsingke.github.io/ykt-grading/
- **版本**：v1.0.0（2026-12）
- **许可**：MIT License
- **说明**：本项目由真实课堂期中批阅流程沉淀并完成脱敏开源；仓库与示例数据不含任何学生个人信息。
