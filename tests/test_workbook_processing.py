from pathlib import Path
from types import SimpleNamespace
from unittest.mock import Mock

import pytest
from openpyxl import Workbook, load_workbook
from openpyxl.styles import PatternFill

from config_manager import ColumnMapping, GradingSettings, save_rules
from main import ExcelOrganizerApp, ExcelProcessError, ExcelProcessor, validate_range
from rule_excel import ImportResult, ImportRow
from rule_models import VALID_LEVELS, CustomRule


class SheetMock:
    """以人工合成的活頁簿模擬處理流程使用到的 COM 成員。"""

    Name = "合成健檢"
    Columns = SimpleNamespace(Count=16384)
    Rows = SimpleNamespace(Count=1048576)

    def __init__(self, sheet, colors):
        self.sheet = sheet
        self.colors = colors
        self.Cells = Mock(side_effect=lambda row, col: CellMock(self, row, col))
        self.Cells.Find.side_effect = self.find_last_column

    def find_last_column(self, **options):
        assert options["LookIn"] == -4123
        assert options["SearchOrder"] == options["SearchDirection"] == 2
        return SimpleNamespace(Column=max(
            cell.column for row in self.sheet.iter_rows() for cell in row if cell.value is not None
        ))

    def Range(self, first, last):
        def clear():
            for row in range(first.row, last.row + 1):
                self.sheet.cell(row, first.col).value = None

        return SimpleNamespace(ClearContents=clear, MergeCells=False)


class CellMock:
    MergeCells = False

    def __init__(self, sheet, row, col):
        self.sheet = sheet
        self.row = row
        self.col = col
        self.Interior = SimpleNamespace(ColorIndex=sheet.colors.get((row, col), -4142))

    def End(self, direction):
        assert direction == -4159 and self.row == 1
        return SimpleNamespace(Column=max(cell.column for cell in self.sheet.sheet[1] if cell.value is not None))

    @property
    def Value(self):
        return self.sheet.sheet.cell(self.row, self.col).value

    @Value.setter
    def Value(self, value):
        self.sheet.sheet.cell(self.row, self.col).value = value


@pytest.fixture
def setup_workbook(tmp_path, monkeypatch):
    def create(rows, colors=None):
        source, output = tmp_path / "source.xlsx", tmp_path / "result.xlsx"
        book = Workbook()
        book.active.title = SheetMock.Name
        for row in rows:
            book.active.append(row)
        book.active["C2"].fill = PatternFill("solid", fgColor="F0A012")
        book.create_sheet("未處理")["A1"] = "=1+2"
        book.save(source)
        processor = ExcelProcessor(log_callback=Mock())

        def open_excel(file_path, read_only):
            assert read_only
            workbook = load_workbook(file_path)
            sheet = SheetMock(workbook.active, colors or {})

            def save_as(path, *, FileFormat):
                assert FileFormat == 51
                assert Path(path).suffix == ".xlsx"
                assert Path(path) != source
                workbook.save(path)

            processor.workbook = SimpleNamespace(
                Worksheets=[sheet], Close=lambda **_: workbook.close(), SaveAs=save_as,
            )

        monkeypatch.setattr(processor, "_open_excel", open_excel)
        return processor, source, output

    return create


@pytest.mark.parametrize("start", [2, 4])
def test_color_range_aliases_and_original_file_protection(start, setup_workbook):
    rows = [
        ["甲", "甲", " 一級 ", "管理級數", "乙", "第三級", "總評", "二級"],
        [2, 3, "參考", "原管理", 1, "保護3", "原總評", "保護2"],
        ["甲參考", "乙參考", "保護1", "原管理", 1, "保護3", "原總評", "保護2"],
        ["甲資料", "重複甲", "舊1", "原管理", "乙資料", "舊3", "原總評", "舊2"],
        ["超出區間", None, "範圍外1", "原管理", None, "範圍外3", "原總評", "範圍外2", "=1+5"],
    ]
    colors = {(4, 5): 3, (3, 1): 34, (3, 2): 6}
    processor, source, output = setup_workbook(rows, colors)
    before = source.read_bytes()
    stats = processor.process_excel_data(str(source), SheetMock.Name, "A1:H4", str(output), GradingSettings(start))
    assert source.read_bytes() == before
    assert stats.scanned_rows == 5 - start
    workbook = load_workbook(output)
    sheet = workbook.active
    assert [c.value for c in sheet[1]] == rows[0] + [None, "第四級"]
    assert sheet["I5"].value == "=1+5"
    assert workbook["未處理"]["A1"].value == "=1+2"
    assert sheet["C2"].fill.fgColor.rgb == "00F0A012"
    assert sheet["C4"].value == "甲；"
    assert sheet["J4"].value == "乙；"
    assert sheet["F4"].value is None and sheet["H4"].value is None
    assert [sheet[cell].value for cell in ("D4", "G4", "C5", "F5", "H5")] == ["原管理", "原總評", "範圍外1", "範圍外3", "範圍外2"]
    assert sheet["C2"].value == ("甲；乙；" if start == 2 else "參考")
    assert sheet["H3"].value == ("甲；" if start == 2 else "保護2")
    assert sheet["F3"].value == ("甲；" if start == 2 else "保護3")
    workbook.close()


@pytest.mark.parametrize("aliases", [
    list(VALID_LEVELS), ["一級", "二級", "三級", "四級"], [],
])
def test_reuse_all_or_append_all_without_management_fields(aliases, setup_workbook):
    processor, source, output = setup_workbook([["來源", *aliases], ["資料", *(["舊"] * len(aliases))]])
    processor.process_excel_data(str(source), SheetMock.Name, "A1:A2", str(output))
    workbook = load_workbook(output)
    assert [cell.value for cell in workbook.active[1]] == ["來源", *(aliases or VALID_LEVELS)]
    assert [cell.value for cell in workbook.active[2]] == ["資料", "來源；", None, None, None]
    workbook.close()


def test_duplicate_output_must_be_selected_and_other_candidate_remains(setup_workbook):
    rows = [["項目", "一級", "第一級", "二級", "三級", "四級"], ["值", "原一", "原二"]]
    processor, source, output = setup_workbook(rows)
    args = (str(source), SheetMock.Name, "A1:F2", str(output))
    with pytest.raises(ExcelProcessError, match="B 欄 — 一級、C 欄 — 第一級"):
        processor.process_excel_data(*args)
    chooser = Mock(return_value=None)
    with pytest.raises(ExcelProcessError, match="尚未確認"):
        processor.process_excel_data(*args, choose=chooser)
    assert not output.exists()
    chooser.return_value = 3
    processor.process_excel_data(*args, choose=chooser)
    workbook = load_workbook(output)
    assert (workbook.active["B2"].value, workbook.active["C2"].value) == ("原一", "項目；")
    workbook.close()


def test_rules_only_use_moved_header_after_confirmation(setup_workbook):
    processor, source, output = setup_workbook([["總膽固醇", "三酸甘油酯", "性別"], [500, 150, "男"]])
    rule = CustomRule("A", "男", ">=", "第三級", value=100, header="三酸甘油酯")
    args = (str(source), SheetMock.Name, "A1:B2", str(output), [rule])
    with pytest.raises(ExcelProcessError, match="A 欄預期.*總膽固醇.*\n.*B 欄"):
        processor.process_custom_data(*args)
    assert not output.exists()
    chooser = Mock(return_value=2)
    processor.process_custom_data(*args, choose=chooser)
    workbook = load_workbook(output)
    assert workbook.active["F2"].value == "三酸甘油酯；"
    assert rule.column == "A"
    workbook.close()
    chooser.assert_called_once()
    with pytest.raises(ExcelProcessError, match="分析範圍外.*B"):
        processor.process_custom_data(str(source), SheetMock.Name, "A1:A2", str(output), [rule], choose=chooser)


@pytest.mark.parametrize("level", VALID_LEVELS)
@pytest.mark.parametrize("color_mode", [True, False])
def test_metabolic_uses_shared_rows_and_appends_only_once(level, color_mode, setup_workbook):
    rows = [
        ["代謝症候群", "性別", "＊腰圍", "ＳＢＰ", "DBP", "飯前血糖", "TG", "HDL", "胸部X光"],
        ["參考", "男", 90, 130, 85, 100, 150, 40],
        ["數值", "女", 80, 130, 85, 100, 149, 50, "未見肺結節，有浸潤"],
        [None, "女", 80, 129, 84, None, 150, "無效"],
        [None, "女", 70, 129, 84, 99, 100, 60],
    ]
    colors = {(3, 1): {"第一級": -4142, "第二級": 34, "第三級": 6, "第四級": 3}[level]}
    processor, source, output = setup_workbook(rows, colors)
    args = (str(source), SheetMock.Name, "A1:A5", str(output))
    settings = GradingSettings(3, True, level)
    if color_mode:
        stats = processor.process_excel_data(*args, settings)
    else:
        rules = [CustomRule("A", "共用", "contains_any", level, keywords=["數值"])]
        stats = processor.process_custom_data(*args, rules, settings)
    workbook = load_workbook(output)
    target_col = 10 + VALID_LEVELS.index(level)
    assert workbook.active.cell(3, target_col).value == "代謝症候群；"
    assert all(workbook.active.cell(row, target_col).value is None for row in (2, 4, 5))
    assert stats.metabolic_counts == {"符合": 1, "不符合": 1, "待確認": 1}
    assert any("第 4 列" in call.args[0] and "空腹血糖" in call.args[0] for call in processor.log_callback.call_args_list)
    workbook.close()


def test_metabolic_appends_after_custom_keyword_result_and_can_be_disabled(setup_workbook):
    rows = [
        ["胸部X光", "性別", "腰圍", "SBP", "DBP", "FPG", "TG", "HDL"],
        ["未見肺結節，但有浸潤", "女", 80, 130, 85, 100, 149, 50],
    ]
    processor, source, output = setup_workbook(rows)
    rules = [CustomRule("A", "共用", "contains_any", "第三級", header="胸部X光", keywords=["肺結節", "浸潤"], exclude_keywords=["未見肺結節"])]
    args = (str(source), SheetMock.Name, "A1:A2", str(output), rules)
    stats = processor.process_custom_data(*args, GradingSettings(2, False))
    assert not stats.metabolic_counts
    workbook = load_workbook(output)
    assert workbook.active["K2"].value == "胸部X光；"
    workbook.close()
    stats = processor.process_custom_data(*args, GradingSettings(2, True), confirm=lambda *_: True)
    assert stats.metabolic_counts["符合"] == 1
    workbook = load_workbook(output)
    assert workbook.active["K2"].value == "胸部X光；代謝症候群；"
    workbook.close()


def test_metabolic_ambiguous_missing_and_saved_mapping(setup_workbook):
    processor, _, _ = setup_workbook([["甲"]])
    headers = {1: "性別", 2: "腰圍", 3: "SBP", 4: "DBP", 5: "FPG", 6: "飯前血糖", 7: "TG", 8: "HDL"}
    settings = GradingSettings(2, True)
    with pytest.raises(ExcelProcessError, match="E 欄 — FPG、F 欄 — 飯前血糖"):
        processor._metabolic_columns(headers, settings, None)
    assert processor._metabolic_columns(headers, settings, lambda *_: 6)["空腹血糖"] == 6
    saved = GradingSettings(2, True, "第一級", {"空腹血糖": ColumnMapping("E", "FPG")})
    assert processor._metabolic_columns(headers, saved, None)["空腹血糖"] == 5
    headers[5] = "飯後血糖"
    with pytest.raises(ExcelProcessError, match="目前為「飯後血糖」"):
        processor._metabolic_columns(headers, saved, None)
    headers[6] = "血糖"
    headers[9] = "空腹血糖 (mmol/L)"
    headers[10] = "檢驗代號 X01"
    chooser = Mock(return_value=None)
    with pytest.raises(ExcelProcessError, match="尚未確認"):
        processor._metabolic_columns(headers, settings, chooser)
    assert set(chooser.call_args.args[2]) == {10}


def test_output_paths_cannot_alias_the_source_or_overwrite_without_consent(setup_workbook):
    processor, source, output = setup_workbook([["項目"], ["值"]])
    same_inode = source.with_name("hardlink.xlsx")
    same_inode.hardlink_to(source)
    for target in (source, same_inode):
        with pytest.raises(ExcelProcessError, match="同一實際檔案"):
            processor.process_excel_data(str(source), SheetMock.Name, "A1:A2", str(target))
    output.write_bytes(b"existing")
    with pytest.raises(ExcelProcessError, match="尚未確認覆蓋"):
        processor.process_excel_data(str(source), SheetMock.Name, "A1:A2", str(output), confirm=lambda *_: False)
    assert output.read_bytes() == b"existing"


def test_reject_output_changed_after_confirmation(setup_workbook):
    processor, source, output = setup_workbook([["項目"], ["值"]])
    output.write_bytes(b"existing")

    def confirm(*_):
        output.write_bytes(b"new concurrent output")
        return True

    with pytest.raises(ExcelProcessError, match="處理期間已有變更"):
        processor.process_excel_data(str(source), SheetMock.Name, "A1:A2", str(output), confirm=confirm)
    assert output.read_bytes() == b"new concurrent output"
    assert not list(output.parent.glob("~LAM-*"))


@pytest.mark.parametrize("row", [1, 0, "2.5", "6", True])
def test_invalid_data_start_rows(row):
    with pytest.raises(ExcelProcessError, match="資料起始列"):
        validate_range("A1:H5", row)


class FakeVariable:
    def __init__(self, value=None):
        self.value = value

    def get(self):
        return self.value

    def set(self, value):
        self.value = value


@pytest.mark.parametrize("mode,expected_count", [("replace", 1), ("merge", 2)])
def test_import_transaction_confirmation_rollback_and_success(tmp_path, monkeypatch, mode, expected_count):
    old_rule = CustomRule("A", "共用", "exact", "第一級", value="舊", header="合成")
    new_rule = CustomRule("A", "共用", "exact", "第二級", value="新", header="合成")
    old_settings, new_settings = GradingSettings(), GradingSettings(4, True, "第四級")
    app = SimpleNamespace(
        rules=[old_rule], rules_path=tmp_path / "rules.json",
        data_start_var=FakeVariable("2"), metabolic_enabled_var=FakeVariable(False),
        metabolic_level_var=FakeVariable("第三級"), metabolic_mappings={},
        saved_settings=old_settings, _refresh_metabolic_controls=Mock(), _refresh_rules=Mock(),
        _ask_confirmation=Mock(return_value=False), show_error_message=Mock(), _append_log=Mock(),
    )
    for name in ("_set_settings", "_get_settings", "_describe_settings_import", "_apply_rule_import"):
        setattr(app, name, getattr(ExcelOrganizerApp, name).__get__(app))
    result = ImportResult([ImportRow(2, order=1, rule=new_rule)], settings=new_settings)
    preview = Mock()
    save_rules(app.rules_path, app.rules, old_settings)
    previous_content = app.rules_path.read_bytes()
    handler = ExcelOrganizerApp._confirm_excel_import

    handler(app, preview, result, mode)
    assert "匯入後設定" in app._ask_confirmation.call_args.args[1]
    assert app.rules == [old_rule] and app._get_settings() == old_settings
    app._ask_confirmation.return_value = True
    with monkeypatch.context() as scoped:
        scoped.setattr("main.save_rules", Mock(side_effect=OSError("synthetic failure")))
        handler(app, preview, result, mode)
    assert app.rules == [old_rule] and app._get_settings() == old_settings
    assert app.rules_path.read_bytes() == previous_content
    preview.destroy.assert_not_called()
    app.show_error_message.assert_called_once()

    monkeypatch.setattr("main.messagebox.showinfo", Mock())
    handler(app, preview, result, mode)
    assert len(app.rules) == expected_count and app.rules[-1] == new_rule
    assert app._get_settings() == new_settings and app.saved_settings == new_settings
    preview.destroy.assert_called_once()

    result.rows[0].errors.append("關鍵字無效")
    app._ask_confirmation.reset_mock()
    handler(app, preview, result, mode)
    app._ask_confirmation.assert_not_called()
