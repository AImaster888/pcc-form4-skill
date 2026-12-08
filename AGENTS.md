# 施工日誌自動填表（給 Codex 的入口）

完整流程只有一份，在 `SKILL.md`，先整份讀完再開始。Codex 差異：

1. 路徑：`D:/320code/pcc-form4-skill`（或你 clone 下來的位置）就是 repo 根目錄，可直接用相對路徑，例：`python scripts/fill_log.py daily/<案號>/2026-12-07.json`。
2. SKILL.md 說用 `AskUserQuestion` 的地方，改成純文字逐題問。
3. 測試：`python -m pytest -q tests`。
