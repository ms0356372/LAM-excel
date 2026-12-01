from dataclasses import replace
import json

import pytest
from openpyxl import load_workbook

from config_manager import ColumnMapping, GradingSettings, load_rule_document, save_rules
from item_engine import BoundItem, BoundRule, evaluate_item
from rule_engine import find_rule_conflicts
from rule_excel import RuleExcelError, export_rules_to_excel, parse_rules_excel
from rule_models import MANUAL_REVIEW, NO_GRADE, CustomRule, ExamItem, Prerequisite, VALID_LEVELS
from rule_view import collect_rule_statuses
from source_location import locate_source


def rule(header, operator, level, **kwargs):
    candidate = CustomRule(column=kwargs.pop("column", ""), gender=kwargs.pop("gender", "共用"),
                           operator=operator, level=level, header=header, **kwargs)
    candidate.validate()
    return candidate


@pytest.mark.parametrize("column,header,state,candidates", [
    ("A", "", "matched", (1,)),
    ("A", "飯前血糖", "mismatch", (2,)),
    ("B", "飯前血糖", "matched", (2,)),
    ("", "飯前血糖", "matched", (2,)),
    ("", "腰圍", "matched", (4,)),
    ("", "＊腰圍", "matched", (3,)),
    ("", "＊＊腰圍", "ambiguous", (3, 4)),
    ("", "TG", "ambiguous", (5, 6)),
    ("", "HDL-C", "missing", ()),
    ("", "飯後血糖", "missing", ()),
])
def test_source_resolution_precedence_and_no_fuzzy_matching(column, header, state, candidates):
    worksheet = {1: "工號", 2: " 飯前血糖 ", 3: "*腰圍", 4: "腰圍", 5: "ＴＧ", 6: "TG", 7: "LDL-C"}
    resolved = locate_source(column, header, worksheet, worksheet)
    assert (resolved.state, resolved.candidates) == (state, candidates)


def test_source_validation_and_conflict_identity():
    with pytest.raises(ValueError, match="至少填寫一項"):
        rule("", "exact", "第一級", value="合成")
    first = rule("飯前血糖", ">", "第二級", value=10)
    other = rule("三酸甘油酯", ">", "第三級", value=10)
    assert find_rule_conflicts([first, other]) == []
    assert find_rule_conflicts([first, replace(first, level="第三級")])[0].kind == "same_condition"
    statuses = collect_rule_statuses([first, replace(first, column="B", header="", level="第三級")], {"B": "飯前血糖"})
    assert all("相同條件不同分級" in status.messages for status in statuses)


@pytest.mark.parametrize("value,expected,review", [
    (10, "第一級", False), (220, "第二級", False), (330, "第三級", False), (420, "第四級", False),
    ("7", "第一級", False), ("++", "第三級", False), ("小於0.1", "第三級", False),
    (None, None, False), ("", None, False), ("未檢查", None, False), ("-", None, False),
    ("不明", None, True), ("#VALUE!", None, True), (False, None, True),
])
def test_numeric_fallback_is_only_for_valid_unmatched_results(value, expected, review):
    rules = [rule("檢驗", ">", level, value=threshold) for level, threshold in [
        ("第四級", 400), ("第三級", 300), ("第二級", 200),
    ]]
    rules += [rule("檢驗", "exact", "第三級", value=text) for text in ("++", "小於0.1")]
    item = BoundItem(1, "檢驗", "第一級", rules=[BoundRule(entry, 1) for entry in rules])
    result = evaluate_item(item, {1: value}, "共用")
    assert (result.level, bool(result.reason)) == (expected, review)


def test_fallback_precedence_empty_sources_and_explicit_marker_rule():
    entry = rule("檢驗", ">", "第四級", value=6, gender="女")
    base = BoundItem(1, "檢驗", "第一級", rules=[BoundRule(entry, 1)])
    assert evaluate_item(base, {1: "不明"}, "男").reason
    assert evaluate_item(replace(base, fallback=NO_GRADE), {1: 1}, "男").level is None
    assert evaluate_item(replace(base, fallback=MANUAL_REVIEW), {1: 1}, "男").reason
    exact = rule("評語", "exact", "第二級", value="-")
    assert evaluate_item(BoundItem(1, "評語", NO_GRADE, rules=[BoundRule(exact, 1)]), {1: "-"}, None).level == "第二級"


def test_prerequisites_conflicts_highest_and_gender():
    before = Prerequisite(header="前置", operator="range", minimum=1, maximum=2)
    specific = rule("來源", ">", "第二級", value=10, gender="男", prerequisite=before, item_id="test")
    common = rule("來源", ">", "第四級", value=10, item_id="test")
    first = rule("來源", ">", "第一級", value=10, gender="男", item_id="test")
    highest = BoundItem(1, "項目", NO_GRADE, "highest", [BoundRule(first, 1), BoundRule(specific, 1, 2), BoundRule(common, 1)])
    assert evaluate_item(highest, {1: 11, 2: 1}, "男").level == "第二級"
    assert evaluate_item(highest, {1: 11, 2: 3}, "男").level == "第一級"
    assert evaluate_item(highest, {1: 11, 2: 1}, "女").level == "第四級"
    assert evaluate_item(highest, {1: 11, 2: "無效"}, "男").review_column == 2
    assert evaluate_item(replace(highest, decision="first_match"), {1: 11, 2: None}, "男").level == "第一級"
    mutually_exclusive = replace(specific, prerequisite=Prerequisite(header="前置", operator=">", value=2))
    assert find_rule_conflicts([specific, mutually_exclusive]) == []
    overlapping = replace(specific, prerequisite=Prerequisite(header="前置", operator=">", value=1))
    assert find_rule_conflicts([specific, overlapping])[0].kind == "possible_conditional_match"
    statuses = collect_rule_statuses([specific, overlapping], exam_items={"test": ExamItem("test", header="來源", decision="highest")})
    assert any("取最高級數" in text for text in statuses[0].messages)


XRAY_ITEM = ExamItem("xray", header="胸部X光結果", output_name="胸部X光", decision="highest", fallback=MANUAL_REVIEW)
XRAY_FIRST = ["輕微胸椎側彎", "雙側肺尖肋膜增厚", "冠狀動脈支架置放", "肺野術後", "疑乳房術後"]
XRAY_SECOND = ["疑有肺結節或乳頭陰影", "疑有肺部小結節", "疑似明顯乳頭影像或肺部病灶", "胸椎退化",
               "疑似乳頭影像", "肺野輕微纖維化", "疑似陳舊性肺結核", "主動脈弓鈣化", "測試用第二級關鍵字"]


def xray_rules():
    gate = Prerequisite(header="胸部X光結果", operator="exact", value="異常")
    rules = [rule("胸部X光結果", "exact", "第一級", value="無明顯異樣", item_id="xray")]
    for level, keywords, exclusions in [
        ("第一級", XRAY_FIRST, []),
        ("第二級", XRAY_SECOND, ["未見疑有肺部小結節"]),
        ("第二級", ["胸椎側彎", "肋膜增厚"], XRAY_FIRST[:2]),
        ("第三級", ["測試用第三級病灶"], []),
        ("第四級", ["測試用第四級病灶", "肺結核"], ["陳舊性肺結核", "未見活動性肺結核"]),
    ]:
        rules.append(rule("胸部X光評語", "contains_any", level, keywords=keywords, exclude_keywords=exclusions,
                          prerequisite=gate, item_id="xray"))
    return rules


@pytest.mark.parametrize("result,comment,expected,review", [
    ("無明顯異樣", "輕微胸椎側彎", "第一級", False),
    ("無明顯異樣", "測試用第二級關鍵字", "第一級", False),
    *(("異常", text, "第一級", False) for text in XRAY_FIRST),
    *(("異常", text, "第二級", False) for text in XRAY_SECOND),
    ("異常", "輕微胸椎側彎、疑有肺部小結節", "第二級", False),
    ("異常", "輕微胸椎側彎、胸椎退化、疑有肺部小結節", "第二級", False),
    ("異常", "輕微胸椎側彎、另見胸椎側彎", "第二級", False),
    ("異常", "疑有肺部小結節、測試用第三級病灶", "第三級", False),
    ("異常", "疑有肺部小結節、測試用第四級病灶", "第四級", False),
    ("異常", "未見活動性肺結核，但有胸椎退化", "第二級", False),
    ("異常", "疑似陳舊性肺結核，另見活動性肺結核", "第四級", False),
    ("異常", "未見疑有肺部小結節；另有疑有肺部小結節", "第二級", False),
    ("異常", "未知檢查描述", None, True),
    ("異常", None, None, True),
    (None, None, None, False),
    (None, "有異常評語", None, True),
])
def test_synthetic_xray_workflow(result, comment, expected, review):
    rules = [BoundRule(entry, 1 if not entry.prerequisite else 2, 1 if entry.prerequisite else None)
             for entry in xray_rules()]
    item = BoundItem(1, "胸部X光", MANUAL_REVIEW, "highest", rules)
    match = evaluate_item(item, {1: result, 2: comment}, None)
    assert (match.level, bool(match.reason)) == (expected, review)


@pytest.mark.parametrize("operator,condition", [
    ("range", {"minimum": 2, "maximum": 3}),
    (">", {"value": 2}), (">=", {"value": 2}), ("<", {"value": 6}), ("<=", {"value": 6}),
    ("exact", {"value": "狀態"}), ("contains_any", {"keywords": ["X", "Y"], "exclude_keywords": ["未見X"]}),
    ("contains_all", {"keywords": ["X", "Y"]}),
])
def test_v22_json_excel_round_trip(tmp_path, operator, condition):
    rules = xray_rules()
    rules.append(rule("值", ">", "第二級", value=10, prerequisite=Prerequisite(header="標記", operator=operator, **condition)))
    settings = GradingSettings(4, True, "第二級", {"性別": ColumnMapping("F", "性別")},
                               "第一級", True, {"xray": XRAY_ITEM})
    json_path = tmp_path / "rules.json"
    excel_path = tmp_path / "rules.xlsx"
    save_rules(json_path, rules, settings)
    assert json.loads(json_path.read_text())["version"] == 3
    json_rules, _, json_settings, legacy = load_rule_document(json_path)
    assert (json_rules, json_settings, legacy) == (rules, settings, False)
    export_rules_to_excel(excel_path, json_rules, settings=json_settings)
    imported = parse_rules_excel(excel_path)
    assert not imported.has_errors
    assert (imported.rules, imported.settings) == (rules, settings)
    assert all(not entry.column for entry in imported.rules)
    for entries in (rules, imported.rules):
        xray = [BoundRule(entry, 2 if entry.prerequisite else 1, 1 if entry.prerequisite else None)
                for entry in entries if entry.item_id == "xray"]
        assert evaluate_item(BoundItem(1, "胸部X光", MANUAL_REVIEW, "highest", xray),
                             {1: "異常", 2: "輕微胸椎側彎、疑有肺部小結節"}, "女").level == "第二級"


def test_v21_json_keeps_metabolic_settings_and_uses_new_compatible_defaults(tmp_path):
    path = tmp_path / "v21.json"
    path.write_text(json.dumps({
        "version": 2, "rules": [{"column": "AP", "operator": "exact", "value": "合成", "level": "第二級"}],
        "settings": {"data_start_row": 4, "metabolic_enabled": True, "metabolic_level": "第四級"},
    }))
    rules, _, settings, _ = load_rule_document(path)
    assert rules[0].prerequisite is None
    assert settings == GradingSettings(4, True, "第四級")


@pytest.mark.parametrize("breakage,match", [
    ("duplicate", "重複"), ("decision", "判定方式"), ("fallback", "未命中處理"),
])
def test_contradictory_excel_item_settings_are_rejected(tmp_path, breakage, match):
    path = tmp_path / "rules.xlsx"
    export_rules_to_excel(path, xray_rules(), settings=GradingSettings(exam_items={"xray": XRAY_ITEM}))
    workbook = load_workbook(path)
    sheet = workbook["檢查項目"]
    if breakage == "duplicate":
        sheet.append([cell.value for cell in sheet[2]])
    elif breakage == "decision":
        sheet["E2"] = "無效"
    else:
        sheet["F2"] = "第五級"
    workbook.save(path)
    workbook.close()
    with pytest.raises(RuleExcelError, match=match):
        parse_rules_excel(path)


def test_excel_unknown_id_and_partial_prerequisite_block_import(tmp_path):
    path = tmp_path / "rules.xlsx"
    export_rules_to_excel(path, xray_rules(), settings=GradingSettings(exam_items={"xray": XRAY_ITEM}))
    workbook = load_workbook(path)
    workbook["規則"]["M2"] = "unknown-id"
    workbook["規則"]["N2"] = "A"
    workbook.save(path)
    workbook.close()
    result = parse_rules_excel(path)
    assert result.has_errors
    assert any("前置條件" in message for message in result.rows[0].errors)
    assert any("不存在的檢查項目" in message for message in result.rows[0].errors)


def test_excel_round_trip_keeps_exact_comparison_text_for_numeric_json_values(tmp_path):
    from rule_engine import evaluate_rule

    exact = rule("數值文字", "exact", "第三級", value=7.0,
                 prerequisite=Prerequisite(header="狀態", operator="exact", value=2.0))
    path = tmp_path / "numeric_exact.xlsx"
    export_rules_to_excel(path, [exact])
    restored, = parse_rules_excel(path).rules
    assert evaluate_rule("7.0", restored) and not evaluate_rule("7", restored)
    assert evaluate_rule("2.0", restored.prerequisite) and not evaluate_rule("2", restored.prerequisite)


def test_rule_status_highest_notices_and_true_warning_roundtrip(tmp_path):
    from rule_view import filter_rule_indexes, status_summary

    settings = GradingSettings(exam_items={"xray": XRAY_ITEM})
    rules = xray_rules()
    statuses = collect_rule_statuses(rules, exam_items=settings.exam_items)
    assert {status.severity for status in statuses} == {"info"}
    assert filter_rule_indexes(rules, statuses, {}, status="提示") == list(range(len(rules)))
    assert "提示 6｜警告 0" in status_summary(statuses)
    rules.append(replace(rules[1], level="第四級"))
    statuses = collect_rule_statuses(rules, exam_items=settings.exam_items)
    assert statuses[1].severity == "warning"
    assert "相同條件不同分級" in statuses[1].messages and statuses[1].notices
    path = tmp_path / "rules.xlsx"
    export_rules_to_excel(path, rules, settings=settings)
    book = load_workbook(path)
    assert book["規則"]["K2"].value.startswith("提示")
    assert book["規則"]["K3"].value.startswith("警告")
    book.close()
    preview = parse_rules_excel(path)
    assert [row.severity for row in preview.rows] == [status.severity for status in statuses]
    assert preview.rows[1].notices and preview.rows[1].warnings
    bad = replace(rules[0], item_id="unknown")
    assert collect_rule_statuses([bad], exam_items=settings.exam_items)[0].severity == "error"
