# 铂金 99.95% 价格监测（i001.com）

每天自动抓取金属资讯网首页的铂金 99.95%（元/克）报价，记录日期、最低价、最高价、当日综合价，并生成 Excel、趋势图和离线看板。

## 抓取口径

- 来源：`http://www.i001.com/index.shtml` 首页「贵金属」报价表
- 位置：分组 `铂金 元/克 (月-日)` 下 `99.95%` 行
- 字段：日期、最低价格、最高价格、当日综合价（页面「今综合价」）、较前日涨跌、记录时间
- 页面只写「月-日」，年份按抓取当天补全；跨年时 1 月抓到 12-31 会归到上一年

## 生成的文件

| 文件 | 说明 |
|---|---|
| `铂金价格.xlsx` | 「价格记录」表（全部历史）+「趋势图」表（全部历史，Excel 原生折线图）+ 统计摘要 |
| `铂金价格看板.html` | 离线看板：最新价卡片、可切 7/15/30 天的趋势图、全部历史表、导出按钮 |
| `铂金价格趋势.png` | 最近 30 天趋势图（横轴日期，纵轴当日综合价） |
| `铂金价格_日度记录.csv` | 原始记录，UTF-8-SIG，按日期唯一，同日重跑覆盖 |
| `index.html` | 与看板内容相同的副本，供 GitHub Pages 等静态托管使用（仅 `--pages` 时生成） |
| `run.log` | 每次运行日志 |

规则：**趋势图最多看最近 30 天**（看板可选 7/15/30 天）；超过 30 天的记录只保留在 Excel、CSV 和看板表格里。

## 看板上的按钮

- **导出 Excel（全部历史）**：下载内嵌在页面里的完整 Excel（含 30 天窗口外的旧数据），离线可用
- **导出近 30 天 CSV**：只导最近 30 天
- **导出趋势图 PNG**：把当前正在看的 7/15/30 天趋势图存成图片
- **按日期区间导出**：选起止日期导出该区间 CSV（页面会校验空区间、起止颠倒）

## 本机运行

```bash
python -m pip install openpyxl matplotlib
python platinum_scraper.py --data-dir "D:/铂金价格监测" --push
```

可选参数：`--rebuild` 不联网只用已有 CSV 重新生成导出文件；`--pages` 额外生成 `index.html`；`--push` 抓取前先同步 `origin/main`，成功后提交并推送（失败不推送，当日以仓库数据为准）。

### 同步通道（本机网络到 github.com 不稳时）

1. 先用 `api.github.com` 预检仓库 CSV：今天已由云端更新 → 直接采用仓库数据刷新本地，不走 git。
2. 否则走 `git fetch` 同步 + 抓取 + `git push`。
3. 若 git 直连超时：自动用 GitHub API 取回仓库 CSV 作基线，抓取生成后改用 **GitHub API 直传**（Git Data API 一次提交全部文件，非强推；远端已变化则放弃），提交会触发云端只重新发布 Pages。凭据取 `GH_TOKEN`/`GITHUB_TOKEN` 环境变量，或本机 git credential（已登录的 GitHub 账号）。

## 云端部署（已上线）

- GitHub 仓库：<https://github.com/344275227/platinum-price>
- 线上看板（GitHub Pages，已开启）：<https://344275227.github.io/platinum-price/>
- 工作流：`.github/workflows/daily.yml`，cron `30 0,1,2 * * *`（UTC）= 北京时间每天 08:30 / 09:30 / 10:30 各跑一次（连续三次尝试避开 GitHub 定时延迟；同日重跑覆盖同一条记录，数据无变化不提交）；`TZ=Asia/Shanghai` 保证「记录时间」为北京时间。main 上有数据文件提交时（例如本机经 API 直传）只重新发布 Pages。

流程已是运行状态：云端每天 09:30 自动抓取 → 提交数据回仓库 → 自动重新发布看板；本机 10:00 再同步刷新。云端提交使用仓库自带的 `GITHUB_TOKEN`（`contents: write` + `pages: write`），**不需要**在仓库里配置任何个人令牌。

### 想在别人的账号下复刻

1. 在 GitHub 新建一个 **公开** 仓库（例如 `platinum-price`），不要勾选任何初始化文件。
2. 在本目录执行（把地址换成对方自己的仓库）：

   ```bash
   cd /d D:\铂金价格监测
   git remote add origin https://github.com/<用户名>/platinum-price.git
   git push -u origin main
   ```

3. 打开仓库 **Settings → Pages → Build and deployment**，把 Source 选成 **GitHub Actions**（或在 API 里 `POST /repos/<owner>/<repo>/pages` `{"build_type":"workflow"}`）。
4. 打开仓库 **Actions** 页，点一次「铂金价格每日抓取」→ **Run workflow** 立即验证；之后每天 09:30 自动运行。

完成后的看板地址：`https://<用户名>.github.io/platinum-price/`（手机也能打开）。

说明：

- 工作流每次会直接 commit 回仓库：`铂金价格_日度记录.csv`、`.xlsx`、`.png`、看板 HTML 和 `run.log`。
- 定时任务在 GitHub 上可能有几分钟到十几分钟的排队延迟，对日度数据没有影响。
- 如果推送需要凭据：HTTPS 用 Personal Access Token 当密码，或先安装并登录 GitHub CLI（`gh auth login`）。
- 仓库只含公开行情数据与脚本，不要放任何账号密码。

## 本机 + 云端双保险

- 云端（GitHub Actions）：每天 09:30 抓取（先跑），不依赖电脑开机。
- 本机（WorkBuddy 定时任务）：每天 10:00 跑一次（后跑），带 `--push`：先用 GitHub API 约 1 秒预检，仓库已有今天的数据就直接采用仓库数据刷新本地（不跑 git，通常几秒完成）；仓库还没有今天的数据（云端失败/延迟）时才本机抓取并尝试推送，失败不推送，当日以仓库数据为准。git 网络操作超时 10 秒、最多 2 次。
- 两边都按日期唯一写入，同一天重复抓取只覆盖、不产生重复行。

## 常见问题

- **当天是周末/节假日**：页面日期不变，脚本会覆盖当日同一条记录，不会产生重复行。
- **抓不到或页面改版**：脚本退出码 1，不写入任何数据，日志里记录失败阶段；原有文件保持不变。
- **数据看着和页面对不上**：只取「铂金 元/克」分组 99.95% 行，不是「现货铂金（美元/盎司）」也不是「上海铂金」。
