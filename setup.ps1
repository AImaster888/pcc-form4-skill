# pcc-form4-skill 安裝：裝依賴＋把 SKILL.md 複製到 ~/.claude/skills/pcc-form4-skill/
$ErrorActionPreference = "Stop"
pip install -r requirements.txt -q
if ($LASTEXITCODE -ne 0) { Write-Host "pip 安裝失敗" -ForegroundColor Red; exit 1 }
$skillDir = Join-Path $env:USERPROFILE ".claude\skills\pcc-form4-skill"
New-Item -ItemType Directory -Force -Path $skillDir | Out-Null
Copy-Item "SKILL.md" (Join-Path $skillDir "SKILL.md") -Force
Write-Host "已安裝到 $skillDir。重啟 Claude Code 後說「施工日誌」即可使用。" -ForegroundColor Green
