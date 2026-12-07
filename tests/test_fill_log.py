# -*- coding: utf-8 -*-
import json, sys
from pathlib import Path

import pytest
from docx import Document

sys.path.insert(0, str(Path(__file__).resolve().parent.parent / "scripts"))
import fill_log  # noqa: E402

PROJECT = {
    "project_name": "測試工程", "contractor_name": "測試營造",
    "contract_days": "120", "start_date": "115/09/01", "end_date": "115/12/29", "extend_days": "0",
}


def run(tmp_path, daily, project=PROJECT):
    p = tmp_path / "project.json"
    p.write_text(json.dumps(project, ensure_ascii=False), encoding="utf-8")
    d = tmp_path / "d.json"
    d.write_text(json.dumps(daily, ensure_ascii=False), encoding="utf-8")
    fill_log.main([str(d), "--project", str(p)])
    out = tmp_path / f"施工日誌_{fill_log.parse_date(daily['date'], 'date').isoformat()}.docx"
    doc = Document(out)
    cells = [c.text for t in doc.tables for r in t.rows for c in r.cells]
    return doc, cells


def test_工期自動計算(tmp_path):
    _, cells = run(tmp_path, {"date": "2026-12-07"})
    i = cells.index("累計工期")
    assert cells[i + 1] == "98 天"
    assert cells[cells.index("剩餘工期") + 1] == "22 天"


def test_展延天數併入核定工期(tmp_path):
    _, cells = run(tmp_path, {"date": "115/12/07", "extend_days": "10"})
    assert cells[cells.index("核定工期") + 1] == "130 天"
    assert cells[cells.index("剩餘工期") + 1] == "32 天"


def test_休息日預設值(tmp_path):
    _, cells = run(tmp_path, {"date": "115/12/06", "rest_day": True})
    assert any("本日休息，無施工。" in c for c in cells)
    assert any("□有 ■無（此項" in c for c in cells)


def test_勾選框(tmp_path):
    _, cells = run(tmp_path, {"date": "115/12/07", "precheck_insurance": "無新進勞工", "precheck_ppe": "有"})
    blob = "\n".join(cells)
    assert "□有 □無 ■無新進勞工" in blob
    assert "防護具：■有 □無" in blob


def test_數量表逐列寫入(tmp_path):
    items = [{"name": "側溝", "unit": "m", "contract_qty": "850", "today_qty": "24", "total_qty": "702"}]
    doc, _ = run(tmp_path, {"date": "115/12/07", "work_items": items})
    rows = [[c.text for c in r.cells] for r in doc.tables[1].rows]
    assert ["側溝", "m", "850", "24", "702", ""] in rows


def test_勾有才附技術士簽章表(tmp_path):
    doc, _ = run(tmp_path, {"date": "115/12/07", "technician_required": "無"})
    assert len(doc.tables) == 2
    doc, _ = run(tmp_path, {"date": "115/12/07", "technician_required": "有",
                            "technician_sheet": {"project_item": "鋼筋工程", "rows": [{"type": "鋼筋技術士"}]}})
    assert len(doc.tables) == 3


def test_技術士列標A到F(tmp_path):
    doc, _ = run(tmp_path, {"date": "115/12/07", "technician_required": "有",
                            "technician_sheet": {"rows": [{"type": "鋼筋技術士", "count": "2"}]}})
    col0 = [r.cells[0].text for r in doc.tables[2].rows][2:]
    assert col0 == ["A 鋼筋技術士", "B", "C", "D", "E", "F"]


def test_竄改後逐格比對會失敗(tmp_path):
    items = [{"name": "側溝", "today_qty": "24"}]
    run(tmp_path, {"date": "115/12/07", "work_items": items, "progress_actual": "2"})
    ctx = fill_log.build_context({"date": "115/12/07", "work_items": items, "progress_actual": "2"}, PROJECT)
    paragraphs, tables = fill_log.plan(ctx)
    out = tmp_path / "施工日誌_2026-12-07.docx"
    fill_log.verify(paragraphs, tables, out)  # 原檔通過
    doc = Document(out)
    for c in doc.tables[1].rows[2].cells:
        if c.text == "24":
            c.text = "999"
    doc.save(out)
    with pytest.raises(SystemExit) as e:
        fill_log.verify(paragraphs, tables, out)
    assert e.value.code == 1


def test_竄改簽章表標題會失敗(tmp_path):
    daily = {"date": "115/12/07", "technician_required": "有"}
    run(tmp_path, daily)
    paragraphs, tables = fill_log.plan(fill_log.build_context(daily, PROJECT))
    out = tmp_path / "施工日誌_2026-12-07.docx"
    doc = Document(out)
    for p in doc.paragraphs:
        if p.text == "公共工程施工日誌之技術士簽章表":
            p.runs[0].text = "錯誤的標題"
    doc.save(out)
    with pytest.raises(SystemExit):
        fill_log.verify(paragraphs, tables, out)


def test_勾有但簽章表沒資料列入未填(tmp_path, capsys):
    run(tmp_path, {"date": "115/12/07", "technician_required": "有"})
    assert "技術士表 專業工程項目" in capsys.readouterr().out


BAD_INPUTS = [
    {"date": "115/12/07", "precheck_ppe": []},                                 # 勾選型別錯
    {"date": "115/12/07", "rest_day": "false"},                                # rest_day 要布林
    {"date": "115/12/07", "weather": "晴"},                                   # 外層欄位打錯
    {"date": "15/12/07"},                                                      # 民國年不完整
    {"date": "115/08/01"},                                                     # 早於開工日
    {"date": "115/08/01", "elapsed_days": "1"},                               # 手給累計工期也不能早於開工日
    {"date": "115/12/07", "precheck_ppe": "是"},                               # 勾選值不合法
    {"date": "115/12/07", "work_items": [{"name": "側溝", "today_qyt": "24"}]},  # 列內欄位打錯
    {"date": "115/12/07", "work_items": [{}]},                                 # 整列空白
    {"date": "115/12/07", "technician_sheet": {"rows": [{"name": "張三"}]}},   # 有簽章表卻沒勾「有」
    {"date": "115/12/07", "technician_required": "有", "technician_sheet": "oops"},
    {"date": "115/12/07", "special_items": [{"name": f"項{i}"} for i in range(27)]},
    {"date": "115/12/07", "rest_day": True, "work_items": [{"name": "施工作業"}]},  # 休息日又有施工
    {"date": "115/12/07", "rest_day": True, "technician_required": "有"},
]


@pytest.mark.parametrize("daily", BAD_INPUTS)
def test_輸入錯誤回傳1(tmp_path, daily):
    with pytest.raises(SystemExit) as e:
        run(tmp_path, daily)
    assert e.value.code == 1
