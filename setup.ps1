# pcc-form4-skill 安裝：裝依賴＋把 SKILL.md 複製到 ~/.claude/skills/pcc-form4-skill/
# 複製時把 SKILL.md 裡的預設路徑 D:\320code\pcc-form4-skill 換成這份 repo 的實際位置（clone 到哪裡都能用）。
# 本腳本不修改 repo 內任何檔案。用法：在 repo 根目錄執行 .\setup.ps1
$ErrorActionPreference = "Stop"
$root = $PSScriptRoot
Write-Host "Repo 路徑：$root" -ForegroundColor Cyan
pip install -r (Join-Path $root "requirements.txt") -q
if ($LASTEXITCODE -ne 0) { Write-Host "pip 安裝失敗" -ForegroundColor Red; exit 1 }
$skillDir = Join-Path $env:USERPROFILE ".claude\skills\pcc-form4-skill"
New-Item -ItemType Directory -Force -Path $skillDir | Out-Null
$text = [IO.File]::ReadAllText((Join-Path $root "SKILL.md"), [Text.Encoding]::UTF8)
$text = $text.Replace("D:\320code\pcc-form4-skill", $root).Replace("D:/320code/pcc-form4-skill", $root.Replace("\", "/"))
[IO.File]::WriteAllText((Join-Path $skillDir "SKILL.md"), $text, (New-Object Text.UTF8Encoding $false))
Write-Host "已安裝到 $skillDir（路徑已換成 $root）。重啟 Claude Code 後說「施工日誌」即可使用。" -ForegroundColor Green
