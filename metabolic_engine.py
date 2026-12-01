"""台灣成人代謝症候群的數值篩檢。"""

from dataclasses import dataclass
from math import isfinite
from typing import Mapping
from unicodedata import normalize

METABOLIC_FIELDS = {
    "性別": ("性別",),
    "腰圍": ("腰圍",),
    "收縮壓": ("收縮壓", "SBP"),
    "舒張壓": ("舒張壓", "DBP"),
    "空腹血糖": ("空腹血糖", "飯前血糖", "FPG"),
    "三酸甘油酯": ("三酸甘油酯", "TG"),
    "HDL-C": ("HDL-C", "HDL", "高密度脂蛋白膽固醇", "高密度脂蛋白"),
}


def normalize_header(value: str) -> str:
    return normalize("NFKC", value).strip().lstrip("*").strip().casefold()


def field_candidates(field: str, headers: Mapping[int, str]) -> list[int]:
    names = {normalize_header(alias) for alias in METABOLIC_FIELDS[field]}
    return [column for column, header in headers.items() if normalize_header(header) in names]


def field_is_compatible(field: str, header: str) -> bool:
    """手動對應仍須排除明確屬於其他檢查項目或不同單位的表頭。"""
    label = normalize_header(header).replace(" ", "")
    for other, aliases in METABOLIC_FIELDS.items():
        if other != field and label in {normalize_header(alias) for alias in aliases}:
            return False
    if any(term in label for term in ("一般血糖", "隨機血糖", "飯後血糖", "ldl", "低密度脂蛋白", "總膽固醇", "bmi")) or label == "血糖":
        return False
    return not any(unit in label for unit in ("mmol/", "mol/", "kpa", "mg/l", "g/l", "吋", "英寸", "(in)", "(mm)"))


@dataclass(frozen=True)
class ScreeningResult:
    status: str
    reasons: tuple[str, ...]


def _number(value) -> float | None:
    if not isinstance(value, (int, float, str)) or isinstance(value, bool):
        return None
    try:
        number = float(normalize("NFKC", value).strip() if isinstance(value, str) else value)
    except (ValueError, OverflowError):
        return None
    return number if isfinite(number) and number >= 0 else None


def screen_metabolic(values: Mapping[str, object]) -> ScreeningResult:
    """欄位對應已確認單位為 cm、mmHg、mg/dL。帶未知單位的值視為缺漏。"""
    gender = str(values.get("性別", "")).strip()
    numbers = {name: _number(values.get(name)) for name in METABOLIC_FIELDS if name != "性別"}
    reasons = [f"{key}缺漏、數值無效或單位不明" for key, value in numbers.items() if value is None]
    if gender not in {"男", "女"}:
        reasons.append("性別不明，無法套用腰圍及 HDL-C 門檻")

    def high(name, threshold):
        number = numbers[name]
        return None if number is None else number >= threshold

    systolic = high("收縮壓", 130)
    diastolic = high("舒張壓", 85)
    pressure = True if True in (systolic, diastolic) else None if None in (systolic, diastolic) else False
    hdl = numbers["HDL-C"]
    indicators = (
        high("腰圍", 90 if gender == "男" else 80) if gender in {"男", "女"} else None,
        pressure,
        high("空腹血糖", 100),
        high("三酸甘油酯", 150),
        hdl < (40 if gender == "男" else 50) if hdl is not None and gender in {"男", "女"} else None,
    )
    abnormal = indicators.count(True)
    status = "符合" if abnormal >= 3 else "不符合" if abnormal + indicators.count(None) < 3 else "待確認"
    return ScreeningResult(status, tuple(reasons))
