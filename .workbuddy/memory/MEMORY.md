# 项目长期记忆 - 中西部大区销售看板 (Q2/Q3)

## 数据口径（2026-08-26 更新）
- **业绩**：只统计"是否核算B端业绩=是"；**包含离职销售员**（2026-08-26 用户确认，此前剔除）
- **欠款**：整个文件所有行直接求和；**包含离职销售员**（2026-08-26 用户确认，此前剔除）；石红银仍排除（当前文件 0 行）
- **25Q2 对比数据**：含离职（4780.23万）；表无 B 端列
- **在职销售**：用"在职销售人数"sheet（HR数据）
- **逾期** = 欠款天数 > 30天
- **回款周期** = Σ(认款金额×账龄) ÷ 回款总金额
- TODAY 基准日需每日更新为当天日期

## 项目结构
- 仓库：naichaniuiu/zhongxibu-dashboard，主分支 main，GitHub Pages: https://naichaniuiu.github.io/zhongxibu-dashboard/
- Q3 数据源：D:/业绩 欠款看板 Q3.xlsx（6 sheet：25财年Q3业绩/26财年Q3业绩/认款数据/欠款数据/目标/在职销售人数）；注意 12-24~12-28 自动任务曾改为 3-sheet 的 `D:/业绩-认款-欠款  12.25.xlsx`，12-28 已切回 Q3.xlsx
- 切回 Q3.xlsx 时的脚本适配：26Q3 业绩 sheet_idx=1、25Q3 业绩 sheet_idx=0、scan_internet_sellers 用 sheet_idx=1、order_amount_map 用 [0,1]、目标与HR 从 DATA_FILE 读；SHEET_DEBT/SHEET_PAY 按名称匹配"欠款"/"认款"无需改
- Q2 数据源：D:/业绩 欠款看板 Q2.xlsx（6个sheet）
- 核心脚本：gen_q3_dashboard.py（Q3，TODAY 硬编码在脚本第17行需每日更新）、gen_q2_dashboard.py（Q2）
- 流程：跑脚本生成 中西部大区26财年Q3数据看板_弹窗下钻版.html → 覆盖 index.html → commit → push
- 推送命令：CRED=$(head -1 ~/.git-credentials); GIT_TERMINAL_PROMPT=0 git -c credential.helper= push "${CRED}/naichaniuiu/zhongxibu-dashboard.git" main
  （必须加 -c credential.helper= 防止 GCM 挂起）
- 网络兜底：github.com push 超时/Connection reset 时，api.github.com 通常可用 → 用 Git Data API（POST blobs/trees/commits + PATCH refs/heads/main）更新远端；本地同步需 `git hash-object --no-filters -w`（core.autocrlf=true 会改变 blob SHA），commit 对象按 +0800 且 message 无尾换行构造，再 `git reset --mixed <sha>`
- Python 路径：C:/Users/wm881/.workbuddy/binaries/python/versions/3.13.12/python（本机无 envs/default venv）
- Pages 构建约 75 秒后生效，可用 curl 抓 ?v=时间戳 并 cmp 与本地 index.html 校验
- Q1 看板在 C:\Users\wm881\WorkBuddy\20260513090923，主分支 master，仓库 naichaniuiu/sales-dashboard

## 用户偏好
- 看板数据需与 Excel 全量求和一致；发现差异先查根因再修复
- 偏好表格展示数据对比和分步状态汇总
