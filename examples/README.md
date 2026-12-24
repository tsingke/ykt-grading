# 示例数据

- `grading.sample.json` — `submit --grading` 所需的 `grading.json` 结构示例（取虚构演示数据前 3 名学生的 9 条记录）
- `demo_data/` — 虚构的离线演示工作目录，可直接用于测试导出脚本：
  - `problems.json` — 三道主观题的题号、分值、名称
  - `exam_users.json` — 36 名虚构学生（班级、学号、姓名、总分、status；含 1 名缺考）
  - `exam_problem_list.json` — 整卷 30 题题型与分值（单选 20×2、填空 20、主观 40）
  - `exam_details.json` — 每位学生的按题型得分汇总（problem_type: 1 单选 / 4 填空 / 5 主观）
  - `corrections.json` — 三道主观题的逐题得分与评语

生成演示表格（无需登录雨课堂）：

```bash
PY=/opt/homebrew/bin/python3.14
$PY ../scripts/ytgrade.py export-midterm --classroom DEMO --exam DEMO --university DEMO \
  --workdir demo_data --class-order "计科2501,计科2502,软工2501" \
  --names "基本,程序阅读,综合程序设计" --out /tmp/demo_midterm.xlsx
$PY ../scripts/ytgrade.py export-subjective --classroom DEMO --exam DEMO --university DEMO \
  --workdir demo_data --names "基本,程序阅读,综合程序设计" --out /tmp/demo_subjective.xlsx
```

> 所有姓名、学号、分数均为随机生成的虚构数据，与真实学生无关。
