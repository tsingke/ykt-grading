<div align="center">

<img src="assets/banner.png" alt="ykt-grading banner" width="100%">

# 雨课堂期中考试主观题批阅 Skill

**ykt-grading** — 用 Claude Code 一站式完成雨课堂期中考试的主观题批阅、核验、成绩统计与 Excel 导出

[![License: MIT](https://img.shields.io/badge/License-MIT-22c55e.svg?style=flat-square)](LICENSE)
[![Python 3.10+](https://img.shields.io/badge/Python-3.10%2B-3776AB.svg?style=flat-square&logo=python&logoColor=white)](https://www.python.org/)
[![Platform: macOS](https://img.shields.io/badge/Platform-macOS-0f172a.svg?style=flat-square&logo=apple&logoColor=white)](https://www.apple.com/macos/)
[![Claude Code Skill](https://img.shields.io/badge/Claude%20Code-Skill-d97706.svg?style=flat-square)](https://claude.ai/code)
[![agent-browser](https://img.shields.io/badge/Browser-agent--browser-2563eb.svg?style=flat-square)](https://github.com/vercel-labs/agent-browser)
[![PRs Welcome](https://img.shields.io/badge/PRs-welcome-0ea5e9.svg?style=flat-square)](#贡献)
[![Website](https://img.shields.io/badge/Website-ykt--grading-0071e3.svg?style=flat-square)](https://tsingke.github.io/ykt-grading/)

</div>

## 这是什么

一个面向 **Claude Code** 的 Skill + 一套可直接运行的 Python CLI：

- 浏览器里**扫码登录一次**雨课堂（长江雨课堂），自动复用已登录会话；
- 通过页面同源接口**拉取题干、名单、全部主观题答卷**，清洗成可读文本交给 Claude 批阅；
- Claude 按**评分口径 + 评语规范**逐份打分、写「良师益友型」评语（满分评语简洁多元，如「作答很好，再接再厉！」「完成得很棒，继续保持！」）；
- 批量提交分数与评语，再**同步后台、逐份核验**（分数/评语 0 差异），保留老师的手动改分；
- 一键导出两份规范 Excel：
  - **《主观题批阅成绩表》**：成绩总表 / 评语明细 / 分数统计 / 重点标注学生
  - **《期中考试成绩表》**：按班级 → 学号排序，含单选、填空、各主观题、客观/主观小计与总分，附班级统计、题型统计、分数段分布

> 本项目为**脱敏公开版**：仓库内不含任何真实学生姓名、学号、成绩、学校或平台 ID；
> 演示数据全部为虚构。原始使用场景为某高校《面向对象程序设计》期中考试（127 人、30 题、满分 100）。

## 效果预览

### 期中考试成绩表（按班级、学号排序，含题型得分与总分）

![期中考试成绩表](assets/preview-midterm.png)

<sub>演示数据（虚构学生）。红底＝总分低于 60% 或缺考，浅绿＝总分 ≥ 90。表头含 单选题(40) / 填空题(20) / 客观题小计(60) / 各主观题 / 主观题小计(40) / 总分(100) / 备注。</sub>

### 主观题批阅成绩表（含重点学生标注）

![主观题批阅成绩表](assets/preview-subjective.png)

<sub>红底＝有空白/0 分题；黄底＝总分低于满分 60%；浅绿＝该题满分；备注列自动列出问题说明。另有「评语明细」「分数统计」「重点标注学生」三个工作表。</sub>

### 统计附表

<img src="assets/preview-class-stats.png" alt="按班级统计" width="92%">

<img src="assets/preview-type-stats.png" alt="题型统计" width="72%">

## 工作流程

![工作流程](assets/workflow.png)

```mermaid
flowchart LR
    A[扫码登录<br/>agent-browser] --> B[pull<br/>拉题目·名单·答卷]
    B --> C[批阅<br/>打分 + 写评语]
    C --> D[submit --apply<br/>批量提交]
    D --> E[sync + verify<br/>同步核验]
    E --> F[fetch-exam-details<br/>抓逐题客观分]
    F --> G[export-subjective<br/>主观题批阅表]
    F --> H[export-midterm<br/>期中成绩总表]
```

## 特性

- **接口直连，稳定可控**：不手点批改页（避开「极速打分」误触默认分），直接同源 `fetch` 提交，可校验、可重复覆盖、评语不丢。
- **评分口径可复用**：`references/grading_rubric.md` 附各题型分档锚点 + 特殊规则（如综合题非空白最低 5 分、提分幅度限制、老师手动改分保留）；`references/comment_templates.md` 提供评语公式与真实评语库。
- **全链路数据一致性校验**：`verify` 逐条比对后台分数/评语；导出前强制断言「客观小计 + 主观小计 = 总分」「主观各题 = problem_results」。
- **同步老师手动改分**：导出数据全部来自后台最新 `corrections.json`，不覆盖任何人工调整。
- **Excel 规范美观**：微软雅黑、深蓝表头、冻结窗格、自动筛选、条件底色（红/黄/浅绿）、列宽自适应。
- **脱敏安全**：不读取/不打印 cookie；仓库无真实数据；命令行参数化 `classroom_id / exam_id / university_id`。

## 快速开始

### 1) 环境要求

| 依赖 | 说明 |
|---|---|
| [Claude Code](https://claude.ai/code) | 运行本 Skill（也可直接当 CLI 用） |
| [agent-browser](https://github.com/vercel-labs/agent-browser) | 浏览器自动化 CLI（需系统有 Chrome），`export AGENT_BROWSER_SESSION=yuketang-grade` |
| Python 3.10+ | 需安装 `openpyxl`：`pip install openpyxl` |

### 2) 安装为 Claude Code Skill

```bash
git clone https://github.com/tsingke/ykt-grading.git
# 方式 A：直接放到 ~/.claude/skills/
cp -R ykt-grading ~/.claude/skills/ykt-grading
# 方式 B：软链接（便于跟随仓库更新）
ln -s "$(pwd)/ykt-grading" ~/.claude/skills/ykt-grading
```

装好后，在 Claude Code 里直接说：

> 「帮我批阅雨课堂这份期中试卷：https://changjiang.yuketang.cn/subject?type=7&classroom=…&exam_id=…&university_id=…，满分评语要简洁多元、带鼓励（如『作答很好，再接再厉！』），非满分给简洁专业评语并鼓励；批完导出主观题批阅表和期中成绩表。」

Claude 会按 `SKILL.md` 的流程执行：打开页面 → 等你扫码 → `pull` → 通读答卷评分 → `submit` → `verify` → 导出 Excel。

### 3) 或直接使用 CLI

```bash
PY=/opt/homebrew/bin/python3.14
Y="$PY scripts/ytgrade.py"
C="--classroom <classroom_id> --exam <exam_id> --university <university_id>"

# 0) 登录（首次）：打开批改页，扫码
export AGENT_BROWSER_SESSION="yuketang-grade"
agent-browser open "https://changjiang.yuketang.cn/subject?type=7&classroom=<classroom_id>&exam_id=<exam_id>&university_id=<university_id>"

# 1) 拉取题目/名单/答卷（只读）
$Y pull $C --names "基本,程序阅读,综合程序设计"

# 2) 阅读 answers_*.txt → 生成 grading.json → 预演校验 → 提交
$Y submit $C --grading grading.json          # dry-run
$Y submit $C --grading grading.json --apply  # 写入

# 3) 同步后台 + 核验
$Y sync $C
$Y verify $C --grading grading.json

# 4) 导出主观题批阅成绩表
$Y export-subjective $C --names "基本,程序阅读,综合程序设计" \
   --title "面向对象程序设计 · 主观题批阅成绩表" --out 主观题批阅成绩表.xlsx

# 5) 抓逐题客观分 → 导出期中成绩表
$Y fetch-exam-details $C
$Y export-midterm $C --names "基本,程序阅读,综合程序设计" \
   --class-order "班级A,班级B,班级C" \
   --title "面向对象程序设计 期中考试成绩表" --out 期中考试成绩表.xlsx
```

### CLI 子命令

| 子命令 | 作用 | 写雨课堂 |
|---|---|---|
| `pull` | 拉题干/名单/整卷题型/待批答卷，生成 `answers_*.txt` | 只读 |
| `submit --grading g.json [--apply]` | 校验并批量提交分数+评语（默认 dry-run） | **写**（唯一写入点） |
| `sync` | 刷新最新总分、逐人分数与评语 `corrections.json` | 只读 |
| `verify --grading g.json` | 本地评分表 vs 后台逐条比对 | 只读 |
| `fetch-exam-details` | 逐学生抓取 `problem_results` 按题型汇总 | 只读 |
| `export-subjective --out x.xlsx` | 主观题批阅成绩表（4 个工作表） | 只读 |
| `export-midterm --out x.xlsx` | 期中成绩总表（4 个工作表） | 只读 |

`grading.json` 每条形如：

```json
{
  "problem_id": 100000001,
  "user_id": 10000001,
  "name": "张三",
  "number": "202500010001",
  "score": 8,
  "comment": "概念表述有误：仅返回值类型不同不能构成重载；再补上引用版本就完整了，加油！"
}
```

## 离线演示（无需登录）

仓库自带一份**虚构**演示数据 `examples/demo_data/`，可直接跑导出脚本查看效果：

```bash
PY=/opt/homebrew/bin/python3.14

$PY scripts/ytgrade.py export-subjective --classroom DEMO --exam DEMO --university DEMO \
  --workdir examples/demo_data --names "基本,程序阅读,综合程序设计" \
  --title "面向对象程序设计 · 主观题批阅成绩表（演示）" --out /tmp/demo_subjective.xlsx

$PY scripts/ytgrade.py export-midterm --classroom DEMO --exam DEMO --university DEMO \
  --workdir examples/demo_data --class-order "计科2501,计科2502,软工2501" \
  --names "基本,程序阅读,综合程序设计" \
  --title "面向对象程序设计 期中考试成绩表（演示）" \
  --subtitle "试卷满分 100 分 ｜ 客观题 60 + 主观题 40 ｜ 按班级、学号升序 ｜ 红底：<60%或缺考；浅绿：≥90%" \
  --out /tmp/demo_midterm.xlsx
```

演示数据说明：36 名虚构学生（计科2501/2502、软工2501 各 12 人，含 1 名「缺考」演示），
`problems.json / exam_users.json / exam_problem_list.json / exam_details.json / corrections.json`
完全按真实接口的数据结构构造，可用于测试脚本与样式。

## 评分口径与评语规范

核心原则：**偏高分、照顾多数同学、宽容小错**，结构缺失/概念错误按差距扣分。详见
[`references/grading_rubric.md`](references/grading_rubric.md) 与 [`references/comment_templates.md`](references/comment_templates.md)。

| 典型主观题（10/10/20 分） | 要点 |
|---|---|
| 基本（10） | 概念 5（同一作用域/同名/参数列表不同/编译器匹配）＋ 两个 `swap` 重载 5（引用版+指针版）；漏一个版本 8、漏函数名 9 |
| 程序阅读（10） | 逐行核对输出；`~`→`-`、漏 `+`、错别字可满分；漏中间输出 7、数值错 6、只写输出行 4 |
| 综合程序设计（20） | 构造 4 + 深拷贝 4 + 修改 3 + 友元比较「元素和」5 + 析构 3；**非空白最低 5 分**，代码多但低分只小幅提（+1~+2） |

评语规范：

- 满分 → 从「满分评语池」选用简洁多元的鼓励句（8–12 字，适当轮换）
- 非满分 → **【肯定/指出问题】＋【具体缺什么/错在哪、怎么改】＋【鼓励】**，30–90 字
- 空白卷 → 0 分 + 鼓励性补学建议
- 老师手动改分 → 以后台为准，`sync` 后导出，**不覆盖**

## 项目结构

```
ykt-grading/
├── SKILL.md                        # 技能主文档（流程、命令、故障排查）
├── README.md
├── LICENSE
├── references/
│   ├── api_reference.md            # 雨课堂接口、字段、payload 与注意事项
│   ├── grading_rubric.md           # 评分口径、分档锚点、低分保护、自查清单
│   ├── comment_templates.md        # 评语公式 + 真实评语库
│   └── case_study.md               # 匿名化案例：结构、统计、踩坑复盘
├── scripts/
│   ├── ytgrade.py                  # 一站式 CLI
│   ├── yt_common.py                # 浏览器桥 / HTML 清洗 / JSON 工具
│   ├── excel_subjective.py         # 主观题批阅成绩表生成
│   └── excel_midterm.py            # 期中考试成绩总表生成
├── web/                            # GitHub Pages 站点（index.html / styles.css / app.js / assets）
├── .github/workflows/pages.yml     # GitHub Actions：自动部署 web/ 到 GitHub Pages
├── assets/                         # README 配图
└── examples/
    ├── demo_data/                  # 虚构演示数据（离线可跑）
    └── grading.sample.json         # grading.json 结构示例
```

## 安全与脱敏说明

- 仓库**不包含**任何真实学生数据、成绩、学号、学校名、教师名、cookie、access_token 或真实 `classroom_id / exam_id`。
- 所有示例中的 `classroom_id`、`exam_id`、`university_id`、姓名、学号均为占位或虚构。
- 脚本只在**已登录的浏览器上下文内**调用页面同源接口；不会读取、输出或存储登录凭证。
- 运行时产生的数据目录（`ytgrade_*`、`submitted.json`、`corrections.json`、`answers_*.json` 等）请勿提交到公开仓库（`.gitignore` 已忽略常见临时产物）。
- 请仅对自己有权限的课程与考试使用。

## 常见问题（FAQ）

<details>
<summary><b>提交接口返回 success，但评语是空的？</b></summary>

`POST /v/exam/correct_subj` 必须同时带 `comment.content`、`remark` 和 `teacher_score`，其中 `remark` 才是评语落库字段。
本项目的 `submit` 已内置正确 payload；不要手写请求。
</details>

<details>
<summary><b>抓取逐题得分时报 ERR_HTTP_RESPONSE_CODE_FAILURE？</b></summary>

`access_token` 返回的跳转链接一次性且短时效。必须「每生：实时申请 → 立即 open → 取结果 → 回主域」。
`fetch-exam-details` 已按此实现；批量预先申请很多个 token 会过期。
</details>

<details>
<summary><b>改完分后导出的总分/题型合计对不上？</b></summary>

`/v/exam/stats/user` 的 `score` 有缓存滞后。先 `sync` 重新拉取，再 `fetch-exam-details --force` 重抓逐题结果；
导出脚本会自动断言 `客观小计 + 主观小计 = 总分` 并指出不一致的学生。
</details>

<details>
<summary><b>老师中途手动改了分，会被覆盖吗？</b></summary>

不会。`sync` 之后所有导出数据都取自后台最新 `corrections.json`。**不要**再用本地 `grading.json` 提交覆盖即可。
</details>

<details>
<summary><b>为什么不用页面上的「极速打分」？</b></summary>

页面在关闭题干弹窗/切换题目时会自动提交默认分（曾误触把第一位同学的默认满分写进去），且上百份逐份点击效率低；
接口直接提交可校验、可重复覆盖、可批量。
</details>

<details>
<summary><b>能用于期末考试或其他课程吗？</b></summary>

可以。接口与脚本按 `classroom_id / exam_id / problem_id` 参数化，不绑定具体课程；评分口径与评语规范按当期题目替换
`references/grading_rubric.md`、`references/comment_templates.md` 即可。
</details>

## 贡献

欢迎 Issue / PR 补充：更多题型评分细则、其他课程评语模板、Linux/Windows 适配、额外统计报表等。

## 制作信息

- **作者**：张庆科 · GitHub [@tsingke](https://github.com/tsingke)
- **课程**：《面向对象程序设计》
- **项目主页**：https://github.com/tsingke/ykt-grading
- **在线介绍页**：https://tsingke.github.io/ykt-grading/
- **版本**：v1.0.0（2026-12）

## License

[MIT](LICENSE) © 2026 张庆科 (tsingke)
