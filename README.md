# pcc-form4-skill：公共工程施工日誌自動填表

**版本：v0.1.0（2026-12-07）**

把口述的當日工地情形，交給 Claude Code（或 Codex）整理後，產出工程會格式的**公共工程施工日誌** docx。

- 格式依據：行政院公共工程委員會「公共工程施工品質管理作業要點」**附表四**（108.04.30），原檔放在 `reference/`。
- 與監造報表（附表五，`pcc-form5-skill`）是**獨立專案**，案件設定與每日資料分開存放。

## 安裝

```powershell
cd D:\320code\pcc-form4-skill
.\setup.ps1
```

裝好後重啟 Claude Code，說「施工日誌」就會開始問你當天內容。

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

見 [CHANGELOG.md](CHANGELOG.md)。v0.1.0（2026-12-07）初版。
