"""以單一檢查項目為單位判定分級與需人工確認的資料。"""

from dataclasses import dataclass, field

from rule_engine import NUMERIC_OPERATORS, evaluate_rule, is_blank_value, to_number
from rule_models import MANUAL_REVIEW, VALID_LEVELS, CustomRule

_UNEXAMINED = {"未檢查", "未受檢", "未測", "未做", "未施測", "n/a", "na", "-", "--", "—"}
_EXCEL_ERRORS = {"#N/A", "#VALUE!", "#REF!", "#DIV/0!", "#NUM!", "#NAME?", "#NULL!", "#SPILL!", "#CALC!"}
_EXCEL_COM_ERRORS = {-2146828288 + code for code in (2000, 2007, 2015, 2023, 2029, 2036, 2042, 2045, 2050)}


def is_unexamined(value) -> bool:
    return is_blank_value(value) or (isinstance(value, str) and value.strip().casefold() in _UNEXAMINED)


def is_invalid(value) -> bool:
    if isinstance(value, str):
        return value.strip().upper() in _EXCEL_ERRORS
    if isinstance(value, bool) or not isinstance(value, (float, int)):
        return True
    return value in _EXCEL_COM_ERRORS or to_number(value) is None


@dataclass(frozen=True)
class BoundRule:
    rule: CustomRule
    column: int
    prerequisite_column: int | None = None


@dataclass
class BoundItem:
    column: int
    name: str
    fallback: str
    decision: str = "first_match"
    rules: list[BoundRule] = field(default_factory=list)


@dataclass(frozen=True)
class ItemResult:
    level: str | None = None
    review_column: int | None = None
    reason: str = ""


@dataclass(frozen=True)
class ReviewEntry:
    worksheet: str
    row: int
    item: str
    source: str
    value: str
    reason: str

    def values(self) -> tuple[str | int, ...]:
        return self.worksheet, self.row, self.item, self.source, self.value, self.reason


REVIEW_HEADERS = ("工作表", "Excel 列號", "檢查項目", "來源欄位及表頭", "原始檢查值", "原因")


def evaluate_item(item: BoundItem, values: dict[int, object], gender) -> ItemResult:
    """優先檢查性別專用群組。各群組的命中及未知均用相同順序處理。"""
    gender = str(gender).strip()
    groups = [[bound for bound in item.rules if bound.rule.gender == "共用"]]
    if gender in {"男", "女"}:
        groups.insert(0, [bound for bound in item.rules if bound.rule.gender == gender])

    relevant = {item.column, *(bound.column for group in groups for bound in group)}
    if all(is_blank_value(values[col]) for col in relevant):
        return ItemResult()
    invalid = None
    unmatched_column = item.column
    for group in groups:
        best = None
        unresolved = None
        for bound in group:
            rule = bound.rule
            value = values[bound.column]
            if bound.prerequisite_column is not None:
                pre_col = bound.prerequisite_column
                before = values[pre_col]
                condition = rule.prerequisite
                if is_blank_value(before) or is_invalid(before) or (
                    condition.operator in NUMERIC_OPERATORS and to_number(before) is None
                ):
                    if not is_unexamined(value) or not is_unexamined(values[item.column]):
                        unresolved = unresolved or ItemResult(
                            review_column=pre_col, reason="必要前置條件缺漏或無法解析"
                        )
                    continue
                if not evaluate_rule(before, condition):
                    if is_unexamined(before) and (not is_unexamined(value) or not is_unexamined(values[item.column])):
                        unresolved = unresolved or ItemResult(review_column=pre_col, reason="必要前置條件缺漏或無法解析")
                    continue
                if is_blank_value(value):
                    unresolved = unresolved or ItemResult(review_column=bound.column, reason="前置條件成立，但判斷來源沒有結果")
                    continue
            if is_blank_value(value):
                continue
            if is_unexamined(value) and not evaluate_rule(value, rule):
                if bound.prerequisite_column is not None:
                    unresolved = unresolved or ItemResult(review_column=bound.column, reason="前置條件成立，但判斷來源沒有結果")
                continue
            if is_invalid(value) or (rule.operator in NUMERIC_OPERATORS and to_number(value) is None):
                invalid = invalid or ItemResult(review_column=bound.column, reason="檢查結果無法解析")
                continue
            if evaluate_rule(value, rule):
                if item.decision == "first_match":
                    return unresolved or ItemResult(rule.level)
                if best is None or VALID_LEVELS.index(rule.level) > VALID_LEVELS.index(best):
                    best = rule.level
            elif unmatched_column == item.column and bound.column != item.column:
                unmatched_column = bound.column
        if unresolved:
            return unresolved
        if best:
            return ItemResult(best)
    primary = values[item.column]
    if invalid:
        return invalid
    if is_unexamined(primary):
        return ItemResult()
    numeric_primary = any(bound.column == item.column and bound.rule.operator in NUMERIC_OPERATORS
                          for bound in item.rules)
    if is_invalid(primary) or (numeric_primary and to_number(primary) is None):
        return ItemResult(review_column=item.column, reason="檢查結果無法解析")
    if item.fallback == MANUAL_REVIEW or (isinstance(primary, str) and primary.strip() == "異常"):
        return ItemResult(review_column=unmatched_column, reason="有效檢查結果未命中規則")
    return ItemResult(item.fallback if item.fallback in VALID_LEVELS else None)
