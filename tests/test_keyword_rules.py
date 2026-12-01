from contextlib import contextmanager

import pytest
from openpyxl import load_workbook

from config_manager import ColumnMapping, GradingSettings, load_rule_document, save_rules
from rule_engine import evaluate_custom_level, evaluate_rule, find_rule_conflicts
from rule_excel import RuleExcelError, create_rule_excel_template, export_rules_to_excel, parse_rules_excel
from rule_models import CustomRule, parse_keywords
from rule_view import collect_rule_statuses


def keyword(operator="contains_any", terms=None, exclusions=None, **changes):
    kwargs = dict(column="AP", gender="共用", operator=operator, level="第三級", header="胸部X光",
                  keywords=terms if terms is not None else ["肺結節", "浸潤"],
                  exclude_keywords=exclusions if exclusions is not None else ["未見肺結節", "無肺結節"])
    rule = CustomRule(**(kwargs | changes))
    rule.validate()
    return rule


@pytest.mark.parametrize("report,any_match,all_match", [
    ("右肺肺結節", True, False),
    ("未見肺結節", False, False),
    ("無肺結節", False, False),
    ("未見肺結節，但有浸潤", True, False),
    ("未見肺結節，但右肺有肺結節和浸潤", True, True),
    ("肺結節與浸潤", True, True),
    ("  ", False, False),
    (None, False, False),
    (True, False, False),
    ({"report": "肺結節"}, False, False),
])
def test_keyword_match_and_occurrence_specific_exclusion(report, any_match, all_match):
    assert evaluate_rule(report, keyword()) is any_match
    assert evaluate_rule(report, keyword("contains_all")) is all_match


def test_keyword_case_numbers_and_priority():
    assert parse_keywords(" XR ; xr；\n 100\n肺結節\n ") == ["XR", "100", "肺結節"]
    specific = keyword(terms=["XR"], gender="男", level="第四級")
    common = keyword(terms=["xr", "100"], level="第一級")
    second = keyword(terms=["XR"], level="第二級")
    assert evaluate_custom_level("xR-100", "男", [common, second, specific]).level == "第四級"
    assert evaluate_custom_level("xR-100", "女", [common, second, specific]).level == "第一級"
    assert evaluate_rule(100, common)


def test_keyword_conflict_types_distinguish_known_and_possible():
    same = keyword(terms=["浸潤", "肺結節"], level="第四級")
    other = keyword(terms=["肺紋"])
    exact = CustomRule("AP", "共用", "exact", "第二級", value="有浸潤")
    assert find_rule_conflicts([keyword(), same])[0].kind == "same_condition"
    assert find_rule_conflicts([keyword(), keyword()])[0].is_duplicate
    assert find_rule_conflicts([keyword(), other])[0].kind == "possible_keyword_match"
    assert find_rule_conflicts([keyword(), exact])[0].kind == "overlap"
    assert "關鍵字可能同時出現，依規則順序判定" in collect_rule_statuses([keyword(), other])[0].messages
    with pytest.raises(ValueError, match="至少"):
        keyword(terms=[" ", ""])


def test_json_excel_roundtrip_exclusions_settings_and_order(tmp_path):
    mappings = {"腰圍": ColumnMapping("AA", "＊腰圍"), "性別": ColumnMapping("C", "性別")}
    settings = GradingSettings(4, True, "第四級", mappings)
    rules = [
        keyword("contains_all", terms=["肺結節", "=XR"], note="合成範例"),
        CustomRule("M", "女", "range", "第一級", minimum=1, maximum=2, header="數值"),
    ]
    json_path = tmp_path / "rules.json"
    xlsx_path = tmp_path / "rules.xlsx"
    save_rules(json_path, rules, settings)
    read_rules, ignored, read_settings, legacy = load_rule_document(json_path)
    assert (read_rules, ignored, read_settings, legacy) == (rules, 0, settings, False)
    export_rules_to_excel(xlsx_path, read_rules, settings=read_settings)
    result = parse_rules_excel(xlsx_path)
    assert (result.rules, result.settings, result.has_errors) == (rules, settings, False)
    save_rules(json_path, result.rules, result.settings)
    assert load_rule_document(json_path) == (rules, 0, settings, False)
    with load_workbook_for_test(xlsx_path) as wb:
        assert wb["規則"]["H2"].data_type == "s"
        assert "包含全部關鍵字" in list(wb["規則"].data_validations.dataValidation)[1].formula1




@contextmanager
def load_workbook_for_test(path):
    workbook = load_workbook(path)
    try:
        yield workbook
    finally:
        workbook.close()


def test_excel_legacy_settings_and_invalid_settings(tmp_path):
    path = tmp_path / "rules.xlsx"
    export_rules_to_excel(path, [keyword()])
    with load_workbook_for_test(path) as wb:
        wb.remove(wb["設定"])
        wb.save(path)
    result = parse_rules_excel(path)
    assert result.settings == GradingSettings()
    assert any("舊版" in warning for warning in result.global_warnings)
    create_rule_excel_template(path)
    result = parse_rules_excel(path)
    assert result.rules == [] and not result.has_errors
    with load_workbook_for_test(path) as wb:
        wb["設定"]["B2"] = 1
        wb.save(path)
    with pytest.raises(RuleExcelError, match="資料起始列"):
        parse_rules_excel(path)


def test_excel_import_separators_and_blank_keyword_validation(tmp_path):
    path = tmp_path / "rules.xlsx"
    export_rules_to_excel(path, [keyword()])
    with load_workbook_for_test(path) as wb:
        wb["規則"]["H2"] = "xr；\n肺結節;XR"
        wb["規則"]["L2"] = "未見肺結節\n無肺結節"
        wb.save(path)
    rule, = parse_rules_excel(path).rules
    assert rule.keywords == ["xr", "肺結節"]
    assert rule.exclude_keywords == ["未見肺結節", "無肺結節"]
    with load_workbook_for_test(path) as wb:
        wb["規則"]["H2"] = "；\n;"
        wb.save(path)
    assert parse_rules_excel(path).has_errors
