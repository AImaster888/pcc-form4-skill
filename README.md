# pcc-form4-skill：公共工程施工日誌自動填表

**版本：v0.1.1（2026-12-08）**｜**授權：MIT**（見 [LICENSE](LICENSE)）

在工地**用講的**說今天做了什麼，交給 Claude Code（或 Codex）整理後，產出工程會格式的**公共工程施工日誌** Word 檔（docx）。

- 格式依據：行政院公共工程委員會「公共工程施工品質管理作業要點」**附表四**（108.04.30），原檔放在 `reference/`。
- 與監造報表（附表五，[pcc-form5-skill](https://github.com/AImaster888/pcc-form5-skill)）是**獨立專案**，案件設定與每日資料分開存放。
- **兩種用法，都直接產出 Word 檔**：
  1. **手機（雲端）**：手機、平板、Mac、PC 都能用（Claude App 的 Code 分頁或瀏覽器開 claude.ai/code），見〈[在工地用手機寫（雲端）](#在工地用手機寫雲端任何裝置)〉。
  2. **裝在自己電腦**：目前只支援 Windows（PowerShell + Python 3.10+），見下方〈安裝〉。

## 範例（Demo，資料皆為虛構）

範例工程「OO 路段排水改善工程（範例）」（[`projects/example-A01.json`](projects/example-A01.json)，工期 120 天、115/09/01 開工），三天的輸入與產出：

| 日期 | 情境 | 輸入（daily JSON） | 產出（Word） |
|---|---|---|---|
| 115/12/06 | 休息日（一句話） | [2026-12-06.json](daily/example-A01/2026-12-06.json) | [施工日誌_2026-12-06.docx](daily/example-A01/%E6%96%BD%E5%B7%A5%E6%97%A5%E8%AA%8C_2026-12-06.docx) |
| 115/12/07 | 一般施工日（U 型側溝、材料、人員機具、施工前檢查、重要事項） | [2026-12-07.json](daily/example-A01/2026-12-07.json) | [施工日誌_2026-12-07.docx](daily/example-A01/%E6%96%BD%E5%B7%A5%E6%97%A5%E8%AA%8C_2026-12-07.docx) |
| 115/12/08 | 有須設技術士的專業工程 → 自動附技術士簽章表 | [2026-12-08.json](daily/example-A01/2026-12-08.json) | [施工日誌_2026-12-08.docx](daily/example-A01/%E6%96%BD%E5%B7%A5%E6%97%A5%E8%AA%8C_2026-12-08.docx) |

12/07 那份對應的口述大概是：「12 月 7 日，上午晴、下午多雲，預定 82.5、實際 80.1。U 型側溝今天裝 24 公尺，預鑄溝進場 12 節、查驗合格，模板工 4 人、普通工 3 人、挖土機一台……」

**自己試跑範例**（不用建案，也不用私有 repo）：

- 電腦：`python scripts\fill_log.py daily\example-A01\2026-12-07.json`
- 手機雲端：在 Claude App 的 Code 分頁選本 repo，說「先 `pip install -r requirements.txt`，再跑 `python scripts/fill_log.py daily/example-A01/2026-12-07.json`，給我 docx 下載連結」

## 安裝（Windows 電腦）

```powershell
git clone https://github.com/AImaster888/pcc-form4-skill.git
cd pcc-form4-skill
.\setup.ps1
```

裝好後重啟 Claude Code，說「施工日誌」就會開始問你當天內容（第一次會問你工程基本資料並建案）。

## 在工地用手機寫（雲端，任何裝置）

不用帶電腦：在工地拿手機口述，雲端跑完給你 Word 檔下載，回辦公室再列印、簽名。

**原理**：程式不在你的手機上跑，而是 Claude 的雲端電腦從 GitHub 抓你的 repo 來跑。
所以手機、平板、Mac、PC 都能用，只要能開 Claude App 的 **Code** 分頁，或用瀏覽器開 claude.ai/code。

**要同時具備四個條件**：

1. 你的工程設定檔已經放在 **GitHub** 上（雲端只讀得到 GitHub 上的東西）
2. 那個 repo 是**私有**的（裡面有真實工程資料）
3. Claude 付費方案，並在 Claude Code 連好 GitHub
4. 工地有網路

> 本 repo 是公開的，**工程設定檔刻意不上傳**（`.gitignore` 擋掉 `project.json`、`projects/*.json`、`daily/*`），所以直接用本 repo 在雲端會讀不到你的工程資料。要照下面做一份私有副本。

### 一次性設定

1. **建私有副本**：GitHub 右上角 **+** → **Import repository**，來源填
   `https://github.com/AImaster888/pcc-form4-skill.git`，可見性選 **Private**。
   （不要用 Fork：公開 repo 的 Fork 一定是公開的。）
2. **放工程設定檔**：在你的私有 repo 網頁上 **Add file → Create new file**，檔名 `projects/<案號>.json`，
   內容照 `project.example.json` 的格式填（欄位見 [SKILL.md](SKILL.md)〈工程設定檔欄位〉），按 Commit。
   （用網頁新增不受 `.gitignore` 影響；用 git 指令的話要 `git add -f`。）
3. **確認是私有**：repo 頁面名稱旁邊要顯示 **Private**。之後也一直維持私有。

### 每天使用

1. 手機開 Claude App → **Code** → 選你的私有 repo
2. 口述當日內容（例如「施工日誌，12/7，上午晴下午多雲……」），照 AI 追問回答
3. 第一次跑會先安裝套件（`pip install -r requirements.txt`），等它跑完
4. 產出後點 App 給的下載連結，把 docx 存到手機；回辦公室列印、簽名

**注意**：

- 雲端主機時區不是台灣，AI 會先跟你確認日期，照實回答即可
- 雲端每次都是全新環境，產出的檔案不會自動存回你的電腦，**記得下載**
- 改了工程設定（例如工期展延），要改 GitHub 上那份，雲端才看得到

## 資料夾

| 路徑 | 內容 |
|---|---|
| `projects/<案號>.json` | 案件固定資料（工程名稱、廠商、工期、開完工日） |
| `daily/<案號>/YYYY-MM-DD.json` | 每日輸入資料 |
| `daily/<案號>/施工日誌_YYYY-MM-DD.docx` | 產出的施工日誌 |
| `scripts/fill_log.py` | 產生＋自動核對 |
| `reference/` | 工程會原始表單（ODT／PDF） |

## 手動執行

```powershell
python scripts\fill_log.py daily\example-A01\2026-12-07.json
```

## 會自動幫你做的

- 累計工期＝填表日－開工日＋1；核定工期＝原工期＋展延天數；剩餘工期＝核定－累計。（有不計工期天數時在 daily 給 `elapsed_days` 覆寫）
- 四勾「有」時，後面自動附「技術士簽章表」。
- 休息日一句話產出。
- 產出後重開檔核對，列出未填欄位，方便列印後手寫。

## 不會做的

- 不填任何簽章欄。
- 不自己加總累計數量、不推算進度：沒講的就留空。

## 測試

```powershell
pip install -r requirements-dev.txt
python -m pytest -q tests
```

## 版本歷程

見 [CHANGELOG.md](CHANGELOG.md)。

- v0.1.1（2026-12-08）：補 MIT 授權、雲端（手機）用法、從 GitHub clone 的安裝步驟。
- v0.1.0（2026-12-07）：初版。
