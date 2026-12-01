import pytest

from metabolic_engine import field_candidates, screen_metabolic

NORMAL = {
    "性別": "男", "腰圍": 89.9, "收縮壓": 129, "舒張壓": 84,
    "空腹血糖": 99, "三酸甘油酯": 149, "HDL-C": 40,
}


@pytest.mark.parametrize("gender,field,normal,abnormal", [
    ("男", "腰圍", 89.9, 90),
    ("女", "腰圍", 79.9, 80),
    ("男", "收縮壓", 129, 130),
    ("男", "舒張壓", 84, 85),
    ("男", "空腹血糖", 99, 100),
    ("男", "三酸甘油酯", 149, 150),
    ("男", "HDL-C", 40, 39.9),
    ("女", "HDL-C", 50, 49.9),
])
def test_threshold(gender, field, normal, abnormal):
    base = NORMAL | {"性別": gender, "腰圍": 70, "HDL-C": 50}
    independent = {"腰圍": 95, "收縮壓": 130, "空腹血糖": 100, "三酸甘油酯": 150, "HDL-C": 39}
    independent.pop("收縮壓" if field == "舒張壓" else field)
    base.update(dict(list(independent.items())[:2]))
    assert screen_metabolic(base | {field: normal}).status == "不符合"
    assert screen_metabolic(base | {field: abnormal}).status == "符合"


@pytest.mark.parametrize("count", range(6))
def test_zero_to_five_abnormal_indicators(count):
    abnormal = [("腰圍", 90), ("收縮壓", 130), ("空腹血糖", 100), ("三酸甘油酯", 150), ("HDL-C", 39)]
    assert screen_metabolic(NORMAL | dict(abnormal[:count])).status == ("符合" if count >= 3 else "不符合")


def test_pressure_counts_once_and_uses_three_states():
    both_high = NORMAL | {"收縮壓": 130, "舒張壓": 85, "三酸甘油酯": 150}
    assert screen_metabolic(both_high).status == "不符合"
    elevated = both_high | {"空腹血糖": 100, "收縮壓": None}
    assert screen_metabolic(elevated).status == "符合"
    pending = elevated | {"舒張壓": 84}
    result = screen_metabolic(pending)
    assert result.status == "待確認"
    assert any("收縮壓" in reason for reason in result.reasons)


@pytest.mark.parametrize("invalid", [None, "", "血糖", "6 mmol/L", "NaN", "Infinity", True, -1])
def test_missing_invalid_or_unknown_units(invalid):
    result = screen_metabolic(NORMAL | {"腰圍": 90, "三酸甘油酯": 150, "空腹血糖": invalid})
    assert result.status == "待確認"
    assert any("空腹血糖" in reason for reason in result.reasons)
    assert screen_metabolic(NORMAL | {"空腹血糖": invalid}).status == "不符合"


def test_unknown_gender_and_missing_data_can_still_confirm_three():
    values = NORMAL | {"性別": "不明", "空腹血糖": "１００", "收縮壓": 130, "三酸甘油酯": 150}
    assert screen_metabolic(values).status == "符合"
    result = screen_metabolic(values | {"空腹血糖": None})
    assert result.status == "待確認"
    assert any("性別不明" in reason for reason in result.reasons)


def test_alias_matching_does_not_guess_unrelated_values():
    headers = {1: "血糖", 2: " 飯後血糖 ", 3: "　＊飯前血糖　", 4: "ＦＰＧ", 5: "LDL-C", 6: "ＨＤＬ"}
    assert field_candidates("空腹血糖", headers) == [3, 4]
    assert field_candidates("HDL-C", headers) == [6]
