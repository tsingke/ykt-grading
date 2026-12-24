# 雨课堂接口与操作参考（主观题批改 / 考试统计）

所有接口均在已登录的 `changjiang.yuketang.cn` 页面上下文内用 `fetch` 调用（cookie 自动携带）。
需要 CSRF 时从 `document.cookie` 取 `csrftoken` 放进 `X-CSRFToken` 头。

## 0. 入口 URL 与参数

| 名称 | 值 / 格式 | 说明 |
|---|---|---|
| 主观题批改页 | `https://changjiang.yuketang.cn/subject?type=7&classroom={classroom_id}&exam_id={exam_id}&university_id={university_id}` | 标题「雨课堂-主观题批改」 |
| 试卷汇总页 | `https://changjiang.yuketang.cn/v2/web/papersummary/{exam_id}/{classroom_id}?...` | 教师端考前/考后总览 |
| 考试结果页 | `https://changjiang-exam.yuketang.cn/result/{exam_id}?isFrom=1` | 通过 access_token 跳转进入 |
| university_id | 见批改页 URL（各校不同） | 对应学校在雨课堂平台的编号 |

> 文中 `{classroom_id}`、`{exam_id}` 等均为占位符，使用时替换为自己的值（`ytgrade.py` 通过命令行参数传入）。

## 1. 主观题批改接口

### 1.1 题目列表
```
GET /v/exam/stats/subj_problem_list?classroom_id={cid}&exam_id={eid}
```
`data.problem_list[]` 每项 `content` 含：`problem_id`、`score`、`Type`(ShortAnswer)、`TypeText`、`Body`(HTML 题干，可能含 `<img>` 图)。
题目显示名（如「基本」「程序阅读」「综合程序设计」）不在该接口里，由页面 tab 提供，脚本用 `--names` 指定。

### 1.2 学生名单（按题，分状态）
```
GET /v/exam/stats/subj_user_list?classroom_id={cid}&exam_id={eid}&problem_id={pid}
    &page=1&page_size=10000&status={0|1}&search_value=&order_key=&reverse=0
```
- `status=0` 未打分，`status=1` 已打分（不传 status 默认返回已打分）。
- 返回 `data.count / total_answer_count / uncorrect_count / user_exercise_list[]`。
- `user_exercise_list[]` 字段：`user_id, name, number, score, submit_time, count_words, count_picture, count_attachment, words`。
- **`words` 就是学生完整作答**（长度 == `count_words`）。可能是富文本 HTML；其中代码的 `<` `>` 已经实体化为 `&lt;` `&gt;`，解析时让 HTMLParser 同时处理标签和实体（见 `yt_common.html_to_text`），否则 C++ 的 `#include<iostream>` 会被当标签吃掉。
- `count_picture`/`count_attachment` 为 `None` 或缺失的记录一般是**空白作答**（也要用 `/v/exam/correction` 复核 `subj_result.content` 与 `pics/attachments`）。

### 1.3 单份批改详情
```
GET /v/exam/correction?classroom_id={cid}&exam_id={eid}&user_id={uid}&problem_id={pid}
```
返回 `data.score`、`data.comment.content`、`data.subj_result.content`、`data.score_teacher_name`、`data.subj_score_time`。
未批改时 score = -1（或 -1.0）。用于同步「老师手动改过的分数」和「老师之前写的评语」。

### 1.4 提交判分（★关键）
```
POST /v/exam/correct_subj
Headers: Content-Type: application/json;charset=UTF-8
         X-CSRFToken: <cookie csrftoken>
         classroom-id / university-id / uv-id / xtbz: ykt / Xt-Agent: web
Body:
{
  "classroom_id": "{cid}",
  "exam_id": "{eid}",
  "problem_id": 100000001,
  "user_id": 10000001,
  "dt": 1730000000000,
  "type": "string",
  "score": 10,
  "comment": {"content": "作答很好，再接再厉！"},
  "remark": "作答很好，再接再厉！",
  "teacher_score": 10
}
```
- **`remark` 与 `teacher_score` 必须一起带**。只写 `comment.content` 时接口虽然返回 success，但后台 `comment.content` 仍是空串（实测踩过坑）。
- 重复提交同一学生 = 覆盖更新（可用于更正分数/补评语）。
- 响应：`{"msg":"","status":200,"data":{},"success":true}`。
- 空白卷也应提交 0 分 + 鼓励评语（否则一直显示待批）。

## 2. 考试总评接口（期中成绩）

### 2.1 整卷题目（题型/分值）
```
GET /v/exam/stats/problem_list?classroom_id={cid}&exam_id={eid}&type=7&leaf_type_id={eid}
```
`data[]` 每项 `content` 含 `problem_id`、`Type`（SingleChoice/FillBlank/ShortAnswer）、`TypeText`（单选题/填空题/主观题）、`score`。
常见结构示例：单选题 20 题×2 分 = 40；填空题 7 题共 20 分；主观题 10+10+20 = 40；合计 100。

### 2.2 全体学生总分 + 班级
```
GET /v/exam/stats/user?classroom_id={cid}&exam_id={eid}&page=1&page_size=1000
```
`data.user_list[]`：`user_id, name, number, tradition_class_name`（行政班）、`department_name, score`（总分，满分100）、`status`（2=已交卷，0=未开始/未交卷）、`monitor_status`。
- 会包含未交卷学生（score 0，status 0），导出时备注「未交卷（缺考）」。
- 该列表分数 **会滞后**：改完主观题分后，必须重新拉一次才是最新总分。

### 2.3 获取单个学生考试结果（逐题得分）
步骤（必须在浏览器里按序做）：
1. 在主域 `changjiang.yuketang.cn` 页面执行：
   ```
   GET /v/exam/stats/access_token?exam_id={eid}&classroom_id={cid}&user_id={uid}&is_offline=0
   ```
   返回 `data.redirect_url`（一次性/短时效链接，含 crypt）——**要立即打开，放几分钟后可能报 ERR_HTTP_RESPONSE_CODE_FAILURE**。
2. `agent-browser open <redirect_url>` → 跳到 `changjiang-exam.yuketang.cn/login?...` → 写入该生 `x_access_token` cookie → 302 到 `/result/{eid}?isFrom=1`。
3. 在 `changjiang-exam.yuketang.cn` 域下 fetch：
   ```
   GET /exam_room/problem_results?exam_id={eid}
   Header: x-client: web ; xtbz: cloud
   ```
   返回 `data.problem_results[]` 每项：`problem_id, problem_type, grade, correct, comment{content}`；`data.grade` 总分。
   **`problem_type` 数值**：1 单选、2 多选、3 判断、4 填空、5 主观。
4. 回到主域页面（`open` 主观题批改页），才能给下一个学生申请 token。
- 每次导航后立刻 fetch 即可，不必等 SPA 渲染完成；整批 128 人约 1.5 分钟。
- 其他接口：`/v/exam/stats/basic`（参与人数等）、`/v/exam/stats/problems_score_statistic/`、`/v/exam/stats/score-analysis`（聚合统计，可能滞后）、`/v/exam/stats/distribution`（分数段）。

### 2.4 其他有用的页面/接口
- 课程成绩单页：`https://changjiang.yuketang.cn/v2/web/teacherLog/{classroom_id}?tab=school_report`（平时成绩权重，与期中试卷分无关）。
- 交卷状态：`/v/exam/stats/user` 里 status。

## 3. 浏览器操作要点（agent-browser）

- 会话隔离：`export AGENT_BROWSER_SESSION="yuketang-grade"`（每次命令带同一会话）。
- 登录：`agent-browser open "https://changjiang.yuketang.cn/subject?..."` → 显示微信/雨课堂 APP 二维码 → 请用户扫码 → 页面跳到 `web/?index` 即登录成功。
- `agent-browser eval "<js>"` 以 JSON 输出返回值：返回字符串会被再加一层引号，所以常规是 `json.loads(out)`；若 JS `return JSON.stringify(obj)` 则再 `json.loads` 一次。
- **不要一次性批量申请上百个 access_token 再挨个打开**（会过期）；保持「每生：申请→立刻打开→取结果→回主域」。
- 极速打分/批改页有自动保存风险：进入页面后不要随意点击「题干详情」以外的区域，评分统一走接口提交，避免误触把默认满分写进去（曾误触把第一位学生按 10 分提交，后补评语）。
- 页面 `document.cookie` 输出凭证类内容会被安全策略拦截；需要 csrf 时在 JS 里正则取用即可，不要打印整串 cookie。
