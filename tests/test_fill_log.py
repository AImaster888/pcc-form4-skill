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
    fill_log.main([str(d), "--project", str(p), "--force"])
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


def test_不計工期天數併入核定工期(tmp_path):
    # 附表四註 4：核定工期含展延工期及不計工期天數；累計工期照日曆天
    _, cells = run(tmp_path, {"date": "115/12/07", "extend_days": "10", "non_counted_days": "5"})
    assert cells[cells.index("核定工期") + 1] == "135 天"
    assert cells[cells.index("累計工期") + 1] == "98 天"
    assert cells[cells.index("剩餘工期") + 1] == "37 天"
    assert cells[cells.index("工期展延天數") + 1] == "10 天"


def test_不計工期天數可寫在工程設定檔(tmp_path):
    _, cells = run(tmp_path, {"date": "115/12/07"}, {**PROJECT, "non_counted_days": "3"})
    assert cells[cells.index("核定工期") + 1] == "123 天"


def test_超過工期會提醒(tmp_path, capsys):
    _, cells = run(tmp_path, {"date": "116/01/05"})
    assert cells[cells.index("剩餘工期") + 1] == "-7 天"
    assert "剩餘工期為 -7 天" in capsys.readouterr().out


def _no(p):
    return [x.text for x in Document(p).paragraphs]


def test_同一天重產累計v2v3(tmp_path, capsys):
    d, p = _write(tmp_path, {"date": "115/12/07", "report_no": "1"})
    fill_log.main([str(d), "--project", str(p)])
    for no in ("2", "3"):
        d.write_text(json.dumps({"date": "115/12/07", "report_no": no}), encoding="utf-8")
        fill_log.main([str(d), "--project", str(p)])
    assert "表報編號：1" in _no(tmp_path / "施工日誌_2026-12-07.docx")  # 舊版保留
    assert "表報編號：2" in _no(tmp_path / "施工日誌_2026-12-07_v2.docx")
    assert "表報編號：3" in _no(tmp_path / "施工日誌_2026-12-07_v3.docx")
    out = capsys.readouterr().out
    assert "另存為新版 施工日誌_2026-12-07_v3.docx" in out
    assert out.rstrip().endswith("施工日誌_2026-12-07_v3.docx")
    assert not list(tmp_path.glob(".施工日誌_*"))


def test_缺號也往後累計不補洞(tmp_path):
    d, p = _write(tmp_path, {"date": "115/12/07", "report_no": "9"})
    for n in ("", "_v3"):  # 使用者刪掉了 v2
        (tmp_path / f"施工日誌_2026-12-07{n}.docx").write_bytes(b"old")
    (tmp_path / "施工日誌_2026-12-07_其他.docx").write_bytes(b"x")  # 不相干的檔不影響編號
    fill_log.main([str(d), "--project", str(p)])
    assert "表報編號：9" in _no(tmp_path / "施工日誌_2026-12-07_v4.docx")
    assert not (tmp_path / "施工日誌_2026-12-07_v2.docx").exists()
    assert (tmp_path / "施工日誌_2026-12-07_v3.docx").read_bytes() == b"old"


def test_force_覆蓋原檔不另存(tmp_path):
    d, p = _write(tmp_path, {"date": "115/12/07", "report_no": "1"})
    fill_log.main([str(d), "--project", str(p)])
    d.write_text(json.dumps({"date": "115/12/07", "report_no": "2"}), encoding="utf-8")
    fill_log.main([str(d), "--project", str(p), "--force"])
    assert "表報編號：2" in _no(tmp_path / "施工日誌_2026-12-07.docx")
    assert not (tmp_path / "施工日誌_2026-12-07_v2.docx").exists()


def test_out_指定輸出路徑(tmp_path):
    p = tmp_path / "project.json"
    p.write_text(json.dumps(PROJECT, ensure_ascii=False), encoding="utf-8")
    d = tmp_path / "d.json"
    d.write_text(json.dumps({"date": "115/12/07"}), encoding="utf-8")
    fill_log.main([str(d), "--project", str(p), "--out", str(tmp_path / "試跑.docx")])
    assert (tmp_path / "試跑.docx").exists()
    assert not (tmp_path / "施工日誌_2026-12-07.docx").exists()


def _write(tmp_path, daily):
    p = tmp_path / "project.json"
    p.write_text(json.dumps(PROJECT, ensure_ascii=False), encoding="utf-8")
    d = tmp_path / "d.json"
    d.write_text(json.dumps(daily, ensure_ascii=False), encoding="utf-8")
    return d, p


def test_不碰既有的同名暫存檔(tmp_path):
    keep = tmp_path / "施工日誌_2026-12-07.tmp.docx"
    keep.write_bytes(b"user file")
    d, p = _write(tmp_path, {"date": "115/12/07"})
    fill_log.main([str(d), "--project", str(p)])
    assert keep.read_bytes() == b"user file"
    assert not list(tmp_path.glob(".施工日誌_*"))  # 自己的暫存檔有清掉


def test_比對失敗不留檔也不建正式檔(tmp_path, monkeypatch):
    d, p = _write(tmp_path, {"date": "115/12/07"})

    def bad_verify(*_):
        sys.exit(1)
    monkeypatch.setattr(fill_log, "verify", bad_verify)
    with pytest.raises(SystemExit) as e:
        fill_log.main([str(d), "--project", str(p)])
    assert e.value.code == 1
    assert not (tmp_path / "施工日誌_2026-12-07.docx").exists()
    assert not list(tmp_path.glob(".施工日誌_*"))


def test_比對失敗不會動到舊檔(tmp_path, monkeypatch):
    d, p = _write(tmp_path, {"date": "115/12/07", "report_no": "1"})
    fill_log.main([str(d), "--project", str(p)])
    before = (tmp_path / "施工日誌_2026-12-07.docx").read_bytes()
    monkeypatch.setattr(fill_log, "verify", lambda *_: sys.exit(1))
    with pytest.raises(SystemExit):
        fill_log.main([str(d), "--project", str(p), "--force"])
    assert (tmp_path / "施工日誌_2026-12-07.docx").read_bytes() == before


def test_檢查後才出現的同名檔也不覆蓋(tmp_path, monkeypatch):
    d, p = _write(tmp_path, {"date": "115/12/07"})
    target = tmp_path / "施工日誌_2026-12-07.docx"
    real_verify = fill_log.verify

    def verify_then_race(*args):
        real_verify(*args)
        target.write_bytes(b"other process")  # 模擬比對期間別的程序建了同名檔
    monkeypatch.setattr(fill_log, "verify", verify_then_race)
    fill_log.main([str(d), "--project", str(p)])
    assert target.read_bytes() == b"other process"  # 沒被覆蓋
    assert (tmp_path / "施工日誌_2026-12-07_v2.docx").exists()  # 改存新版


def _no_link(*_):
    raise OSError("硬連結不支援")


def test_不支援硬連結時也能產出(tmp_path, monkeypatch):
    monkeypatch.setattr(fill_log.os, "link", _no_link)
    d, p = _write(tmp_path, {"date": "115/12/07", "report_no": "5"})
    fill_log.main([str(d), "--project", str(p)])
    assert "表報編號：5" in [x.text for x in Document(tmp_path / "施工日誌_2026-12-07.docx").paragraphs]


def test_不支援硬連結時也不覆蓋後來出現的同名檔(tmp_path, monkeypatch):
    monkeypatch.setattr(fill_log.os, "link", _no_link)
    d, p = _write(tmp_path, {"date": "115/12/07"})
    target = tmp_path / "施工日誌_2026-12-07.docx"
    real_verify = fill_log.verify

    def verify_then_race(*args):
        real_verify(*args)
        target.write_bytes(b"other process")
    monkeypatch.setattr(fill_log, "verify", verify_then_race)
    fill_log.main([str(d), "--project", str(p)])
    assert target.read_bytes() == b"other process"
    assert (tmp_path / "施工日誌_2026-12-07_v2.docx").exists()
    assert not list(tmp_path.glob(".施工日誌_*"))


@pytest.mark.parametrize("fail_at", ["write", "close"])
def test_備援寫入失敗不留半個檔(tmp_path, monkeypatch, fail_at):
    monkeypatch.setattr(fill_log.os, "link", _no_link)
    d, p = _write(tmp_path, {"date": "115/12/07"})
    real_open = open

    class BadFile:
        def __init__(self, f):
            self.f = f
            self.closes = 0

        def write(self, data):
            if fail_at == "write":
                raise OSError("磁碟滿了")
            self.f.write(data[:10])  # 模擬只寫進一部分

        def close(self):
            self.closes += 1
            self.f.close()
            if fail_at == "close" and self.closes == 1:
                raise OSError("刷新緩衝區失敗")

    def fake_open(path, mode="r", *a, **k):
        f = real_open(path, mode, *a, **k)
        return BadFile(f) if mode == "xb" else f
    monkeypatch.setattr("builtins.open", fake_open)
    with pytest.raises(OSError):
        fill_log.main([str(d), "--project", str(p)])
    assert not (tmp_path / "施工日誌_2026-12-07.docx").exists()
    assert not list(tmp_path.glob(".施工日誌_*"))


@pytest.mark.parametrize("target", ["d.json", "project.json", "x.txt"])
def test_out_不能蓋掉輸入檔或非docx(tmp_path, target):
    d, p = _write(tmp_path, {"date": "115/12/07"})
    before = {f.name: f.read_bytes() for f in tmp_path.iterdir()}
    with pytest.raises(SystemExit) as e:
        fill_log.main([str(d), "--project", str(p), "--out", str(tmp_path / target), "--force"])
    assert e.value.code == 1
    assert {f.name: f.read_bytes() for f in tmp_path.iterdir()} == before


def test_out_既有檔要加force(tmp_path):
    d, p = _write(tmp_path, {"date": "115/12/07", "report_no": "9"})
    out = tmp_path / "另存.docx"
    out.write_bytes(b"old")
    with pytest.raises(SystemExit) as e:
        fill_log.main([str(d), "--project", str(p), "--out", str(out)])
    assert e.value.code == 2 and out.read_bytes() == b"old"
    fill_log.main([str(d), "--project", str(p), "--out", str(out), "--force"])
    assert "表報編號：9" in [x.text for x in Document(out).paragraphs]


def test_未填清單逐列列出(tmp_path, capsys):
    items = [{"name": "AC 路面刨鋪", "unit": "m2", "contract_qty": "3200", "today_qty": "0"}]
    run(tmp_path, {"date": "115/12/07", "work_items": items, "technician_required": "有",
                   "technician_sheet": {"project_item": "鋼筋工程", "required_count": "2",
                                        "rows": [{"type": "鋼筋技術士", "count": "2"}]}},
        {**PROJECT, "end_date": ""})
    out = capsys.readouterr().out
    assert "一、施工項目 第 1 列（AC 路面刨鋪）：累計數量" in out
    assert "技術士表 A 列（鋼筋技術士）：姓名、證書字號" in out
    assert "完工日期" in out


def test_未填清單會列出名稱空白(tmp_path, capsys):
    run(tmp_path, {"date": "115/12/07", "work_items": [{"unit": "m", "today_qty": "5"}],
                   "labor": [{"today": "3"}]})
    out = capsys.readouterr().out
    assert "一、施工項目 第 1 列：名稱、契約數量、累計數量" in out
    assert "三、人員 第 1 列：工別、累計" in out


def test_工作天案件要手動給累計工期(tmp_path):
    proj = {**PROJECT, "day_type": "工作天"}
    with pytest.raises(SystemExit) as e:
        run(tmp_path, {"date": "115/12/07"}, proj)
    assert e.value.code == 1
    _, cells = run(tmp_path, {"date": "115/12/07", "elapsed_days": "70"}, proj)
    assert cells[cells.index("累計工期") + 1] == "70 天"
    assert cells[cells.index("剩餘工期") + 1] == "50 天"


def test_沒有工期快照會提醒(tmp_path, capsys):
    run(tmp_path, {"date": "115/12/07"})
    assert "沒有記 extend_days、non_counted_days" in capsys.readouterr().out
    run(tmp_path, {"date": "115/12/07", "extend_days": "0", "non_counted_days": "0"})
    assert "沒有記" not in capsys.readouterr().out


def test_簽章提醒依註3(tmp_path, capsys):
    run(tmp_path, {"date": "115/12/07"})
    out = capsys.readouterr().out
    assert "註 3" in out and "工地負責人" in out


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
    {"date": "115/12/07", "extend_days": "-10"},                              # 展延天數負數
    {"date": "115/12/07", "elapsed_days": "-3"},                              # 累計工期負數
    {"date": "115/12/07", "non_counted_days": "-1"},                          # 不計工期天數負數
    {"date": "115/12/07", "important_notes": "壞\u0001字"},                    # Word 存不了的控制字元
    {"date": "115/12/07", "work_items": [{"name": "側\u0007溝"}]},
    {"date": "115/12/07", "sampling": "壞￾字"},                          # XML 不允許的非字元
]


@pytest.mark.parametrize("daily", BAD_INPUTS)
def test_輸入錯誤回傳1(tmp_path, daily):
    with pytest.raises(SystemExit) as e:
        run(tmp_path, daily)
    assert e.value.code == 1
