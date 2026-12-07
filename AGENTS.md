# AGENTS.md：畀 AI 助手 / 新對話嘅工作守則

> 呢份係**公開版**簡要守則（會 commit 入 repo）。如果專案目錄有 `AI_HANDOFF.md`（技術細節）同 `AI_MEMORY.md`
> （用家偏好、決策記錄、未完成事項），**先讀晒嗰兩份**；兩份都係本機專用，唔會 commit，入面嘅私人資料唔可以抄落任何會 commit 嘅檔案。
>
> 用家用**廣東話**溝通，請用廣東話（繁體）回覆。用家代名詞未講過，唔好假設。

---

## 1. 呢個專案做咩

由影片網站（viu.com、viu.tv、Netflix、Disney+、Prime Video……）同 TMDB 抓劇集 / 電影 / 演員資料，
轉做香港繁體中文，再用瀏覽器（Selenium + Edge）寫入 TMDB 嘅 zh-HK 翻譯。

```
start.bat → monitor_gui.py（監控面板，代為啟動 start.py 並自動回答啟動問題）
start.py → 依賴 / OpenCC 字典 / 啟動問題 → tmdb_importer.main()
  single：逐條輸入「影片網址 + TMDB 網址」
  bulk：讀 data/bulk_videos.xlsx 揀咗嘅工作表 → extractor_worker（抓取 + 決策，寫 data/details_cache/details_X.xlsx）
        → uploader_worker（瀏覽器寫 TMDB）→ Done 值批次寫返 Excel
```

| 檔案 | 作用 |
|---|---|
| `tmdb_importer.py` | 主流程、worker 執行緒、工作表切換、每張工作表用唔用 API / 用邊個帳號 |
| `extractors/*_extractor.py` | 各網站抓取 |
| `extractors/tmdb_extractor_api.py` | 用 TMDB API 讀資料 + 決定寫邊啲欄位（`decide_*` 函數，兩個模式共用） |
| `extractors/tmdb_extractor_web.py` / `tmdb_extractor.py` | 唔用 API：登入後讀 TMDB 編輯頁（zh-TW / zh-CN / zh-HK），寫 zh-HK 快照 `details_X_zh_hk.json` |
| `importers/tmdb_uploader.py` | 瀏覽器填 TMDB 表格；分集用季頁 kendo grid；儲存前後同伺服器核對 |
| `others/tmdb_accounts.py` | 每張工作表用唔同 TMDB 帳號、登入核對、每日統計 |
| `others/utils.py` | 文字正規化 `normalize_text`、候選值決策、暫停 / 中斷、儲存間隔 |
| `others/ai_s2t.py` | 簡轉繁 AI 校對（只處理簡體來源） |
| `others/excel_handler.py` | Excel 讀寫、譯名表、Done 批次寫入 |
| `monitor_gui.py` | 監控面板（用正則解析 log 字眼） |

---

## 2. 硬性守則

1. **改變行為之前先問用家**：提出方案，等批准。用家重視「保留所有原有功能同條件」。純 bug 修正都要講清楚影響。
2. **唔好讀出、印出或者外傳**任何密碼 / API key / token（`configs.json`、`ai_config.json`）。log 只可以寫帳號代號同用戶名。
3. **未問唔好改**：`configs.json`、`ai_config.json`、`opencc_data/dictionary/customize.txt`、`data/tw_hk_name.xlsx`。要改先備份（備份放 gitignored 嘅 `data/`）。
4. **真正上傳 TMDB = 改公開資料**，未得用家同意唔好跑。讀取測試用 `python -m extractors.tmdb_extractor test <TMDB 網址>`（獨立 profile、port 9330，唔會儲存）。
5. **Commit / push 要用家講先做**，只 commit 自己改嘅檔案；發佈流程見本機 `AI_HANDOFF.md` §10（唔係直接由開發資料夾 push）。
6. **只關閉程式自己開嘅瀏覽器**（`others/owned_procs.py` 記錄嘅 PID / 程式嘅 profile），唔好殺用家其他 Edge / Chrome。
7. **唔好幫手繞過 Cloudflare / 機械人偵測**（偽裝指紋、自動解驗證等）。
8. 用家被 kill 咗嘅背景任務，未叫唔好自己重開。

---

## 3. 已知陷阱

- **`import tmdb_importer` 會清空 `./log`**：測試腳本唔好喺專案目錄 import 佢（用暫存資料夾做 cwd）。
- 檔案大多係 **CRLF**，改完要保留。
- `data/bulk_videos.xlsx` 會被主程式同時讀寫；改之前確認 `start.py` 冇運行並備份。
- **監控面板靠 log 字眼同啟動問題文字運作**：改 log 字眼 / 問題文字，要同步改 `monitor_gui.py`（`RunState` 正則、`AUTO_ANSWERS`、`RUN_OPTIONS`）。
- `importer.log` 有 `ThreadNameFilter`，新增具名執行緒要加入清單。
- **TMDB 網址可能帶 slug**（`/tv/330613-some-title/season/1`、`/tv/333064-0/...`）：由網址 / 連結攞 ID 嘅正則一定要容許 `-xxx` 後綴。
- 唔用 API 模式：每開一頁 TMDB 編輯頁相隔 5–10 秒；分集用 `/tv/{id}/season/{n}/remote/episodes?language=..&translate=false` 一次讀全季。
- TMDB 有時撳 Update 都唔儲存，只彈好快消失嘅訊息：uploader 會記錄頁面訊息到 `data/tmdb_refusals.log` 再冷卻重試。
- 覆蓋規則係用家定嘅：來源冇資料 → 保留 TMDB；overwrite = n 只寫「規範化後嘅 TMDB 原文」（例如「裡」→「裏」），唔可以用來源文字取代。唔好擅自改。
- `configs.json` 讀寫要用 UTF-8（`utf-8-sig`），Windows 預設 cp950 會讀壞中文。
- 環境：Windows、Microsoft Store 版 Python 3.13（套件喺 user site，`python -I` 會搵唔到）；console 係 cp950，印中文用 `PYTHONIOENCODING=utf-8`。

---

## 4. 測試

- 冇正式測試套件。喺暫存資料夾寫小腳本（`sys.path.insert(0, <專案路徑>)`）；需要 OpenCC 就 cwd = 專案根目錄，但唔好 import `tmdb_importer`。
- 改 Excel 嘅測試用副本。
- 測試唔好叫 AI：`ai_s2t.refine = lambda pre, txt, *a, **k: txt`。
- 改完 Python 至少 `ast.parse` 一次；涉及 TMDB 頁面嘅改動用上面嘅唔儲存讀取測試。

---

## 5. 回覆用家

- 講清楚做咗咩、點樣測試、結果、仲有咩未做；未驗證嘅嘢唔好講成已確認。
- 每次改完提一句「未 commit」或者 commit / push 狀態。
