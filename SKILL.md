---
name: pcc-form4-skill
description: 公共工程施工日誌（工程會附表四，108.04.30 版）自動填表：把口述的當日工地情形轉成施工日誌 docx，數量表逐列寫入、工期自動算、勾「有」技術士時附簽章表。觸發：「施工日誌」「填施工日誌」「今日施工日誌」「工地日誌」「附表四」「pcc-form4-skill」。監造報表（附表五）不是這個，請用 pcc-form5-skill。
---

# 公共工程施工日誌自動填表 (pcc-form4-skill)

版本：v0.1.1（2026-12-08）｜格式依據：工程會「公共工程施工品質管理作業要點」附表四（108.04.30）

把使用者口述／打字的當日工地情形，轉成 docx 施工日誌。
**這是正式工程文件：寧可留空給使用者手寫，不可編造任何內容。**
與監造報表（pcc-form5-skill）是兩個獨立專案，資料夾、案件設定、daily 檔都不共用。

專案根目錄：`D:\320code\pcc-form4-skill`（下稱 ROOT）。
> 在雲端 session（手機 Claude App／claude.ai/code）或其他電腦，ROOT 就是 repo 根目錄；下面指令的 `D:/320code/pcc-form4-skill` 換成 repo 根目錄（或直接用相對路徑）。
> 雲端每個新 session 第一次跑腳本前先 `pip install -r requirements.txt`；產出的 docx 要給使用者下載連結。

## 工作流程

`0 選案 → 1 解析口述 → 2 逐項詢問 → 3 寫 daily JSON → 4 產出（內含核對）→ 5 回報`

### 0. 選案

- 掃 `ROOT\projects\*.json`（`example-*.json` 不算）：0 個 → 用 `ROOT\project.json`，也沒有就走新建案；1 個 → 直接用；2 個以上 → 用 `AskUserQuestion` 問是哪個案子（＋「新建一個案子」）。
- 使用者講了案號但檔案不存在 → 問要不要新建，**不要自己挑最像的**。
- **新建案**依序問：案號（當檔名）、工程名稱、承攬廠商名稱、核定工期（天）、開工日期、完工日期。`extend_days` 預設 `"0"`。完工日期沒給就留空，不要自己推算。
- daily 路徑：多案 `ROOT\daily\<案號>\YYYY-MM-DD.json`；單案 `ROOT\daily\YYYY-MM-DD.json`。docx 輸出在同一層。

### 1. 解析口述

把內容拆進下方欄位表。沒講的欄位就是沒填：**不要編造，不要沿用前一天的 JSON**。

- 施工項目、材料、人員、機具都是「一列一筆」的陣列。數量照使用者講的寫，**累計數量使用者沒講就留空，不要自己加總**。
- 天氣「上午晴下午雨」→ `weather_am: "晴"`, `weather_pm: "雨"`。
- 進度寫純數字字串 `"80.1"`，不帶 %。
- 口語可以轉書面語，但不能加入使用者沒說的事實。

### 2. 逐項詢問未填欄位

使用者已經講過的不再問；回「無」「略」就留空（文字段可填「無」）。用 `AskUserQuestion` 把相關欄位併成一題，順序：

1. 日期、表報編號 2. 天氣 3. 預定／實際進度 4. 一、施工項目與數量 5. 二、材料 6. 三、人員與機具
7. 四、有無須設技術士的專業工程（有 → 追問專業工程項目、應置人數、技術士種類／人數／姓名／證號）
8. 五(一) 三項施工前檢查（有／無；第 2 項多一個「無新進勞工」）、五(二)其他事項
9. 六、取樣試驗 10. 七、通知協力廠商 11. 八、重要事項（主辦機關／監造指示、緊急異常通報、專任工程人員是否到場督察）

- **簽章欄一律不填**（工地主任、技術士簽名都是列印後親簽），使用者要求也婉拒。
- 「跟昨天差不多」不算回答，要追問具體內容。

### 3. 寫 daily JSON

- 寫之前先查同一天是否已有 JSON 或 `施工日誌_YYYY-MM-DD.docx`；已有且使用者沒說要改 → 先問要不要覆蓋。
- 檔名用西元，UTF-8，`date` 一定要明確寫（`115/12/07` 或 `2026-12-07`）。使用者說「今天」：本機用今天日期；雲端先確認。

### 4. 產出

```
python D:/320code/pcc-form4-skill/scripts/fill_log.py <daily_json_path>
```

腳本產出後會重新開檔核對內容；**exit 0 且最後一行是 `OK -> 路徑` 才算完成**。

| 狀況 | 處置 |
|---|---|
| exit 3 缺套件 | `pip install -r requirements.txt` 後重跑 |
| exit 2 找不到設定檔 | 確認案號／路徑，或先建案 |
| exit 2 無法寫入 | 檔案被 Word 開著，請使用者關閉後重跑 |
| exit 1 輸入資料錯誤 | 照訊息修 daily JSON 後重跑 |

### 5. 回報

給 docx 的 markdown link，並照抄腳本印出的「已填」「未填（列印後手寫）」清單。

## 工程設定檔欄位（`projects/<案號>.json`）

| key | 說明 |
|---|---|
| `project_name` | 工程名稱 |
| `contractor_name` | 承攬廠商名稱 |
| `contract_days` | 原核定工期（天，整數字串） |
| `start_date` / `end_date` | 開工日期／完工日期 |
| `extend_days` | 工期展延天數（預設 `"0"`） |

## daily JSON 欄位

| key | 說明 / 規則 |
|---|---|
| `date` | **必填** |
| `report_no` | 表報編號 |
| `weather_am` / `weather_pm` | 上午／下午天氣 |
| `progress_planned` / `progress_actual` | 預定／實際進度%，不推算 |
| `elapsed_days` | 累計工期；**沒給就由腳本以「填表日−開工日＋1」算**。有不計工期天數時才手動給 |
| `extend_days` | 覆寫設定檔的展延天數 |
| `work_items` | 一、施工項目：`[{name, unit, contract_qty, today_qty, total_qty, note}]` |
| `special_items` | 一、營造業專業工程特定施工項目（同上格式，自動標 A. B. …） |
| `materials` | 二、材料：同上格式 |
| `labor` | 三、人員：`[{trade, today, total}]` |
| `equipment` | 三、機具：`[{name, today, total}]` |
| `technician_required` | 四、`"有"`／`"無"`／`""` |
| `technician_sheet` | 勾「有」時：`{project_item, required_count, rows:[{type, count, name, cert_no, note}]}` |
| `precheck_briefing` / `precheck_ppe` | 五(一)1、3：`"有"`／`"無"`／`""` |
| `precheck_insurance` | 五(一)2：`"有"`／`"無"`／`"無新進勞工"`／`""` |
| `safety_other` | 五(二)其他事項 |
| `sampling` | 六、施工取樣試驗紀錄 |
| `subcontractor_notice` | 七、通知協力廠商辦理事項 |
| `important_notes` | 八、重要事項記錄（多項用 `\n` 分行） |
| `rest_day` | `true` 時自動填：八「本日休息，無施工。」，六、七、五(二)「無」，四勾「無」 |

工期計算：核定工期＝`contract_days`＋展延天數（依附表四註4，填修正後工期）；剩餘工期＝核定－累計。

腳本會擋下來（exit 1）的情況，照訊息修正或回頭問使用者：
- 欄位名打錯（外層或陣列每列內都檢查）、整列空白、勾選值不合法。
- 填了 `technician_sheet` 但 `technician_required` 不是「有」→ 問使用者本日到底有沒有。
- `rest_day: true` 又填了施工項目／材料／人員／機具或技術士「有」→ 問使用者到底有沒有施工，**不要自己挑一個**。
- 填表日早於開工日；特定施工項目或技術士超過 26 列（A～Z）。
- 產出後逐格比對不符（理論上不會發生，發生就是程式 bug，回報使用者）。

「工地職業安全衛生施工前檢查紀錄表」是附表四附的參考範例，給廠商安衛人員每日自主檢查用，本工具不產出。

## 休息日

使用者說「休息」「無施工」「假日」→ 只確認日期與表報編號，寫 `{"date": "...", "report_no": "...", "rest_day": true}`，直接跑第 4、5 步。
`rest_day` 要寫 JSON 布林 `true`，不加引號。休息日不要在任何文字欄寫入施工內容；使用者同時講了休息和施工作業，先問清楚本日到底有沒有施工。

## 範例

`daily/example-A01/2026-12-07.json`（一般日）、`2026-12-06.json`（休息日）、`2026-12-08.json`（附技術士簽章表）。
