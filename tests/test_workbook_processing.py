from dataclasses import replace
from pathlib import Path
from types import SimpleNamespace
from unittest.mock import MagicMock, Mock

import pytest
from openpyxl import Workbook, load_workbook
from openpyxl.styles import PatternFill

from config_manager import ColumnMapping, GradingSettings, save_rules
from main import ExcelOrganizerApp, ExcelProcessError, ExcelProcessor, validate_range
from rule_excel import ImportResult, ImportRow
from rule_models import VALID_LEVELS, CustomRule, ExamItem, Prerequisite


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
            cell.column for cell in self.sheet._cells.values() if cell.value is not None
        ))

    def Range(self, first, last):
        def clear():
            for row in range(first.row, last.row + 1):
                self.sheet.cell(row, first.col).value = None

        class DataRange:
            MergeCells = False

            def ClearContents(self):
                clear()

            @property
            def Value(self_range):
                grid = tuple(tuple(
                    "" if self.sheet.cell(row, col).value == '=IF(TRUE,"","非空白")' else self.sheet.cell(row, col).value
                    for col in range(first.col, last.col + 1)
                ) for row in range(first.row, last.row + 1))
                scalar = len(grid) == 1 and len(grid[0]) == 1
                return grid[0][0] if scalar else grid

        return DataRange()


class CellMock:
    MergeCells = False

    def __init__(self, sheet, row, col):
        self.sheet = sheet
        self.row = row
        self.col = col
        self.Interior = SimpleNamespace(ColorIndex=sheet.colors.get((row, col), -4142))

    def End(self, direction):
        assert direction == -4159 and self.row == 1
        return SimpleNamespace(Column=max(cell.column for cell in self.sheet.sheet._cells.values() if cell.row == 1 and cell.value is not None))

    @property
    def Value(self):
        return self.sheet.sheet.cell(self.row, self.col).value

    @Value.setter
    def Value(self, value):
        self.sheet.sheet.cell(self.row, self.col).value = value


@pytest.fixture
def setup_workbook(tmp_path, monkeypatch):
    def create(rows, colors=None, existing_review=False):
        source, output = tmp_path / "source.xlsx", tmp_path / "result.xlsx"
        book = Workbook()
        book.active.title = SheetMock.Name
        for row in rows:
            book.active.append(row)
        book.active["C2"].fill = PatternFill("solid", fgColor="F0A012")
        book.create_sheet("未處理")["A1"] = "=1+2"
        if existing_review:
            book.create_sheet("待人工確認")["A1"] = "保留原工作表"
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

            sheets = MagicMock()
            sheets.Item.side_effect = lambda index: SimpleNamespace(Name=workbook.worksheets[index - 1].title)
            sheets.Count = len(workbook.worksheets)
            sheets.__iter__ = Mock(side_effect=lambda: iter(SimpleNamespace(Name=name) for name in workbook.sheetnames))
            worksheets = MagicMock()
            worksheets.__iter__ = Mock(side_effect=lambda: iter([sheet]))

            class ReviewSheetMock:
                Rows = SimpleNamespace(Count=1048576)

                def __init__(self, target):
                    self.target = target

                @property
                def Name(self):
                    return self.target.title

                @Name.setter
                def Name(self, name):
                    self.target.title = name

                def Cells(self, row, col):
                    return row, col

                def Range(self, first, last):
                    target = self.target

                    class ReviewRange:
                        @property
                        def Value(self):
                            raise AssertionError("僅寫入")

                        @Value.setter
                        def Value(self, values):
                            assert (len(values), len(values[0])) == (last[0] - first[0] + 1, last[1] - first[1] + 1)
                            for row, data in enumerate(values, first[0]):
                                for col, value in enumerate(data, first[1]):
                                    cell = target.cell(row, col)
                                    if isinstance(value, str) and value.startswith("'"):
                                        cell.value = value[1:]
                                        cell.data_type = "s"
                                    else:
                                        cell.value = value

                    return ReviewRange()

            worksheets.Add.side_effect = lambda **kwargs: ReviewSheetMock(workbook.create_sheet())
            processor.workbook = SimpleNamespace(
                Worksheets=worksheets, Sheets=sheets, Close=lambda **_: workbook.close(), SaveAs=save_as,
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
    assert stats.metabolic_counts == {"符合": 1, "不符合": 1, "待確認": 1, "無相關檢查結果，略過": 0}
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


def test_conditional_header_only_execution_review_and_safe_excel_opt_in(setup_workbook):
    from test_conditional_grading import XRAY_ITEM, rule, xray_rules

    rows = [
        ["工號", "胸部Ｘ光評語", " *血糖 ", "胸部X光結果", "腰圍"],
        ["參考值", None, "原樣", None, "原樣"],
        ["E01", "輕微胸椎側彎、疑有肺部小結節", 50, "異常", 7],
        ["E02", "=合成未分類", "無法解析", "異常", 7],
        ["E03", "測試用第四級病灶", 300, "無明顯異樣", 17],
        ["E04", None, None, None, None],
        ["E05", "測試用第四級病灶", "未檢查", None, None],
    ]
    processor, source, output = setup_workbook(rows, existing_review=True)
    workbook = load_workbook(source)
    workbook.active["B4"].data_type = "s"
    workbook.save(source)
    workbook.close()
    original_bytes = source.read_bytes()
    rules = [*xray_rules(), rule("血糖", ">", "第三級", value=100), rule("腰圍", ">", "第四級", value=9)]
    rules[-1].item_id = "waist"
    settings = GradingSettings(
        3, default_fallback="第一級",
        exam_items={"xray": XRAY_ITEM, "waist": ExamItem("waist", header="腰圍", fallback="不分級")},
    )
    args = (str(source), SheetMock.Name, "A1:E7", str(output), rules)
    stats = processor.process_custom_data(*args, settings, choose=Mock(side_effect=AssertionError("唯一表頭不應詢問")))
    assert len(stats.reviews) == 3
    assert {entry.row for entry in stats.reviews} == {4, 7}
    assert all("E0" not in entry.value for entry in stats.reviews)
    assert source.read_bytes() == original_bytes
    assert rules[0].column == ""
    book = load_workbook(output)
    assert book.sheetnames == [SheetMock.Name, "未處理", "待人工確認"]
    assert book["待人工確認"]["A1"].value == "保留原工作表"
    graded = list(book.active.iter_rows(min_row=2, min_col=6, max_col=9, values_only=True))
    assert graded == [
        (None, None, None, None),
        ("*血糖；", "胸部X光；", None, None),
        (None, None, None, None),
        ("胸部X光；", None, "*血糖；", "腰圍；"),
        (None, None, None, None),
        (None, None, None, None),
    ]
    book.close()
    processor.process_custom_data(*args, replace(settings, review_sheet=True), confirm=lambda *_: True)
    book = load_workbook(output)
    review = book["待人工確認 (2)"]
    assert review.max_row == 4 and review["A1"].value == "工作表"
    assert review["A2"].value == SheetMock.Name
    assert any(cell.value == "=合成未分類" and cell.data_type == "s" for cell in review["E"])
    assert all("=合成未分類" not in call.args[0] for call in processor.log_callback.call_args_list)
    assert book["待人工確認"]["A1"].value == "保留原工作表"
    assert book["未處理"]["A1"].value == "=1+2"
    book.close()


def test_prerequisite_outside_range_or_missing(setup_workbook):
    processor, source, output = setup_workbook([["分析結果", "前置"], [22, 9]])
    rule = CustomRule("", "共用", ">", "第四級", header="分析結果", value=20,
                      prerequisite=Prerequisite(header="缺少的欄位", operator=">", value=5))
    args = (str(source), SheetMock.Name, "A1:A2", str(output), [rule])
    with pytest.raises(ExcelProcessError, match="前置條件.*找不到表頭"):
        processor.process_custom_data(*args)
    assert not output.exists()
    rule.prerequisite.header = "前置"
    stats = processor.process_custom_data(*args)
    assert stats.level_counts["第四級"] == 1


def test_ambiguous_header_only_requires_explicit_selection(setup_workbook):
    processor, source, output = setup_workbook([["檢驗", "檢驗"], [1, 22]])
    rule = CustomRule("", "共用", ">", "第四級", header="檢驗", value=20)
    args = (str(source), SheetMock.Name, "A1:B2", str(output), [rule])
    with pytest.raises(ExcelProcessError, match="多個候選"):
        processor.process_custom_data(*args)
    with pytest.raises(ExcelProcessError, match="尚未確認"):
        processor.process_custom_data(*args, choose=lambda *_: None)
    assert not output.exists()
    stats = processor.process_custom_data(*args, choose=lambda *_: 2)
    assert stats.level_counts["第四級"] == 1
    assert rule.column == ""


def test_excel_merge_rejects_conflicting_item_ids_and_preserves_other_items(tmp_path, monkeypatch):
    existing = ExamItem("xray", header="X", decision="highest")
    app = SimpleNamespace(
        rules=[], advanced_settings=GradingSettings(exam_items={"xray": existing}),
        _describe_settings_import=Mock(return_value="設定"), _ask_confirmation=Mock(return_value=True),
        _apply_rule_import=Mock(), show_error_message=Mock(), _append_log=Mock(),
    )
    preview = Mock()
    handler = ExcelOrganizerApp._confirm_excel_import
    conflicting = ImportResult([], settings=GradingSettings(exam_items={"xray": replace(existing, decision="first_match")}))
    handler(app, preview, conflicting, "merge")
    app._ask_confirmation.assert_not_called()
    app._apply_rule_import.assert_not_called()
    assert "xray" in app.show_error_message.call_args.args[0]

    compatible = ImportResult([], settings=GradingSettings(exam_items={"new": ExamItem("new", header="Y")}))
    monkeypatch.setattr("main.messagebox.showinfo", Mock())
    handler(app, preview, compatible, "merge")
    assert set(app._apply_rule_import.call_args.args[1].exam_items) == {"xray", "new"}


def test_existing_rule_uses_unique_configured_item_without_duplicates(setup_workbook):
    processor, source, output = setup_workbook([["檢驗"], [4], [20]])
    rule = CustomRule("", "共用", ">", "第三級", header="檢驗", value=10)
    item = ExamItem("configured", header="檢驗", output_name="項目", fallback="第一級")
    args = (str(source), SheetMock.Name, "A1:A3", str(output), [rule])
    conflicting = ExamItem("another", header="檢驗")
    with pytest.raises(ExcelProcessError, match="有多個檢查項目"):
        processor.process_custom_data(*args, GradingSettings(exam_items={"configured": item, "another": conflicting}))
    assert not output.exists()
    stats = processor.process_custom_data(*args, GradingSettings(exam_items={"configured": item}))
    assert stats.level_counts["第一級"] == 1 and stats.level_counts["第三級"] == 1
    workbook = load_workbook(output)
    assert workbook.active["B2"].value == "項目；"
    assert workbook.active["B3"].value is None
    assert workbook.active["D3"].value == "項目；"
    workbook.close()


@pytest.mark.parametrize("auto_end,expected_rows", [(True, 70), (False, 1997)])
def test_sparse_workbook_effective_range_and_metabolic_skips(setup_workbook, auto_end, expected_rows):
    headings = ["姓名", "工號", "性別", "檢驗", "腰圍", "SBP", "DBP", "FPG", "TG", "HDL", "第一級"]
    rows = [headings, ["參考", None, None, 500], [None, None, None, 600]]
    rows += [[None, None, "男", 0, *([None] * 6)] if row != 36 else ["合成", "E00", "男"] for row in range(4, 74)]
    rows[4][4] = 95
    rows[4][7] = 120
    rows[5][3] = "無法解析"
    rows[6][4:10] = [95, 132, 80, 120, 100, 50]
    processor, source, output = setup_workbook(rows)
    book = load_workbook(source)
    sheet = book.active
    sheet["D74"] = '=IF(TRUE,"","非空白")'
    sheet["D75"] = "   "
    sheet["D76"].fill = PatternFill("solid", fgColor="FF0000")
    sheet["K2"] = "參考保留"
    sheet["K36"] = "舊結果"
    sheet["K1500"] = "舊尾端結果"
    sheet["K2001"] = "超出範圍保留"
    sheet["A100"] = "只有姓名"
    sheet["D2001"] = 999
    book.save(source)
    book.close()
    progress = Mock()
    processor.progress_callback = progress
    rule = CustomRule("", "共用", ">", "第三級", value=10, header="檢驗")
    settings = GradingSettings(4, True, default_fallback="第一級")
    stats = processor.process_custom_data(str(source), SheetMock.Name, "A1:D2000", str(output), [rule], settings, auto_end=auto_end)
    assert (stats.configured_range, stats.actual_range) == ("A1:D2000", f"A4:D{73 if auto_end else 2000}")
    assert (stats.scanned_rows, stats.valid_rows, stats.skipped_rows) == (expected_rows, 69, expected_rows - 69)
    assert stats.metabolic_counts == {"符合": 1, "不符合": 0, "待確認": 1, "無相關檢查結果，略過": expected_rows - 2}
    assert [(entry.row, entry.item) for entry in stats.reviews] == [(5, "代謝症候群"), (6, "檢驗")]
    assert [call.args for call in processor.log_callback.call_args_list if "待確認" in call.args[0]] == [
        (next(call.args[0] for call in processor.log_callback.call_args_list if "第 5 列" in call.args[0]),)
    ]
    assert progress.call_args.args == (expected_rows, expected_rows)
    book = load_workbook(output)
    sheet = book.active
    assert (sheet["K2"].value, sheet["K4"].value, sheet["K36"].value) == ("參考保留", "檢驗；", None)
    assert sheet["K1500"].value is None and sheet["K2001"].value == "超出範圍保留"
    assert sheet["D74"].value == '=IF(TRUE,"","非空白")' and sheet["D76"].fill.fgColor.rgb == "00FF0000"
    book.close()


def test_blank_workbook_does_not_create_or_replace_output(setup_workbook):
    processor, source, output = setup_workbook([
        ["姓名", "工號", "性別", "檢驗", "一級"],
        ["合成", "E00", "男", '=IF(TRUE,"","非空白")', "過期"],
    ])
    output.write_bytes(b"old output")
    before = source.read_bytes()
    with pytest.raises(ExcelProcessError, match="沒有有效檢查資料"):
        processor.process_excel_data(str(source), SheetMock.Name, "A1:E2000", str(output))
    assert output.read_bytes() == b"old output" and source.read_bytes() == before


def test_outside_prerequisite_and_metabolic_columns_extend_last_row(setup_workbook):
    processor, source, output = setup_workbook([
        ["檢驗", "前置", "性別", "腰圍", "SBP", "DBP", "FPG", "TG", "HDL"],
        [15, 5, "男"], [None, 3, "女"], [None, None, "男", 95], [None, None, "女"],
    ])
    rule = CustomRule("", "共用", ">", "第二級", header="檢驗", value=10,
                      prerequisite=Prerequisite(header="前置", operator=">", value=1))
    stats = processor.process_custom_data(str(source), SheetMock.Name, "A1:A2000", str(output),
                                          [rule], GradingSettings(2, True))
    assert stats.actual_range == "A2:A4" and stats.valid_rows == 3
    assert stats.level_counts["第二級"] == 1 and stats.metabolic_counts["待確認"] == 1


def test_unexamined_text_can_still_match_explicit_rule(setup_workbook):
    processor, source, output = setup_workbook([["檢驗"], ["未檢查"]])
    rule = CustomRule("", "共用", "exact", "第二級", header="檢驗", value="未檢查")
    stats = processor.process_custom_data(str(source), SheetMock.Name, "A1:A2000", str(output), [rule])
    assert stats.valid_rows == 1 and stats.level_counts["第二級"] == 1
