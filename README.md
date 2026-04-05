# IMDb Review Crawler (CSV)

这个脚本用于抓取 IMDb 电影/剧集评论，并保存为 CSV。

## 1) 环境准备

```bash
python3 -m venv .venv
source .venv/bin/activate
pip install -r requirements.txt
playwright install chromium
```

## 2) 修改全局变量（推荐）

在 `imdb_reviews_to_csv.py` 顶部直接改这些参数：

- `TITLE_IDS`: 目标条目 ID 列表，例如 `["tt0111161", "tt0109830"]`
- `TITLE_IDS_FILE`: 批量 ID 文件路径（每行一个 ID 或 IMDb URL）
- `TITLE_MAP_XLSX_FILE`: Excel 路径（含电影名与代码列），例如 `电影目录.xlsx`
- `XLSX_MOVIE_COLUMN` / `XLSX_ID_COLUMN`: Excel 的电影名列名和代码列名
- `MAX_REVIEWS_PER_TITLE`: 每个条目最多拉取多少条
- `OUTPUT_DIR` / `OUTPUT_BASENAME`: 输出目录和文件名
- `SAVE_ONE_FILE_PER_TITLE`: 是否每个 title 单独一个 CSV
- `SCRAPE_MODE`: `requests` / `playwright` / `auto`
- `REQUEST_INTERVAL_SECONDS` / `REQUEST_JITTER_SECONDS`: 请求间隔和抖动
- `REQUEST_RETRY_TIMES` / `REQUEST_BACKOFF_SECONDS`: 重试参数
- `COOKIE_STRING`: 可选，填浏览器里 imdb cookie，遇到风控时可提升成功率
- `PLAYWRIGHT_HEADLESS`: Playwright 是否无头运行
- `PLAYWRIGHT_MANUAL_CHALLENGE_WAIT_SECONDS`: 触发挑战页后，给你手动过验证的等待秒数
- `PLAYWRIGHT_STORAGE_STATE_PATH`: 复用历史会话的 state 文件
- `PLAYWRIGHT_SAVE_STORAGE_STATE_PATH`: 运行结束时保存 state 文件

## 3) 运行示例

推荐先用 Playwright 抓少量验证格式：

```bash
python imdb_reviews_to_csv.py --mode playwright --title-ids tt0111161 --max-reviews 5
```

多 ID：

```bash
python imdb_reviews_to_csv.py --mode playwright --title-ids tt0111161,tt0109830 --max-reviews 30
```

批量文件（推荐，不手写逗号 ID）：

```bash
python imdb_reviews_to_csv.py --mode playwright --title-ids-file input/title_ids.txt --max-reviews 30
```

按 Excel 批量抓取（代码列用于请求 IMDb，输出里的 `title_id` 会写成电影名列）：

```bash
python imdb_reviews_to_csv.py --mode playwright --title-map-xlsx 电影目录.xlsx --xlsx-movie-column 电影 --xlsx-id-column 代码 --max-reviews 999999
```

`input/title_ids.txt` 示例（可混合 ID 和 URL）：

```text
tt0111161
tt0109830
https://www.imdb.com/title/tt0133093/
```

按 title 分文件：

```bash
python imdb_reviews_to_csv.py --mode playwright --title-ids tt0111161,tt0109830 --max-reviews 20 --per-title
```

打开可见浏览器（更适合过人机校验）：

```bash
python imdb_reviews_to_csv.py --mode playwright --headed --pw-manual-wait 180 --title-ids tt0111161 --max-reviews 10
```

先手工过验证并保存会话（推荐首跑）：

```bash
python imdb_reviews_to_csv.py --mode playwright --headed --pw-prepare-only --pw-manual-wait 180 --pw-save-storage-state imdb_state.json --title-ids tt0111161
```

后续复用会话直接拉数据：

```bash
python imdb_reviews_to_csv.py --mode playwright --pw-storage-state imdb_state.json --title-ids tt0111161 --max-reviews 30
```

说明：`--mode playwright` 只表示“用浏览器内核抓取”，是否弹出可视窗口取决于 `--headed/--headless`。
说明：默认单文件模式（`--single-file`）下，脚本会先写表头，再按电影逐个增量追加写入 CSV。

自动模式（先 requests，失败自动切换 Playwright）：

```bash
python imdb_reviews_to_csv.py --mode auto --title-ids tt0111161 --max-reviews 20
```

## 4) 关于动态页面和限速

- requests 模式：走“首屏 HTML + `_ajax` 分页”，处理 `paginationKey`。
- Playwright 模式：真实浏览器点击 `Load More`，适配动态加载。
- IMDb 有风控（429、WAF challenge 等），如果频繁拦截：
- 提高 `REQUEST_INTERVAL_SECONDS`（建议 3~5 秒）。
- 优先 `--mode playwright --headed`。
- 先做一次 `--pw-prepare-only`，保存后复用 `--pw-storage-state`。
- 传入 `COOKIE_STRING` 或切换更干净的网络/IP。

## 5) 输出字段

CSV 字段如下：

- `title_id`
- `review_id`
- `author`
- `review_date`
- `rating_10`
- `review_title`
- `review_text`
- `helpfulness`

说明：如果使用 `--title-map-xlsx`，`title_id` 这一列会写入 Excel 里的电影名（不是 `tt...` 代码）。
