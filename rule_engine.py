"""不依賴 GUI 或 Excel COM 的自訂規則判斷引擎。"""

from __future__ import annotations

from dataclasses import dataclass
from math import inf, isfinite
from typing import Any, Iterable

from rule_models import KEYWORD_OPERATORS, CustomRule, Prerequisite
from source_location import normalized_header


NUMERIC_OPERATORS = {"range", ">", ">=", "<", "<="}


@dataclass(frozen=True)
class EvaluationResult:
    level: str | None
    numeric_conversion_failed: bool = False


@dataclass(frozen=True)
class RuleConflict:
    """兩條規則之間的衝突資訊；索引對應傳入規則清單。"""

    first_index: int
    second_index: int
    kind: str

    @property
    def is_duplicate(self) -> bool:
        return self.kind == "duplicate"

    @property
    def is_same_condition(self) -> bool:
        return self.kind == "same_condition"


def is_blank_value(value: Any) -> bool:
    return value is None or (isinstance(value, str) and value.strip() == "")


def to_number(value: Any) -> float | None:
    if isinstance(value, bool) or is_blank_value(value):
        return None
    try:
        number = float(value.strip() if isinstance(value, str) else value)
        return number if isfinite(number) else None
    except (TypeError, ValueError, OverflowError):
        return None


def _positions(text: str, term: str):
    start = text.find(term)
    while start != -1:
        yield start
        start = text.find(term, start + 1)


def _matches_keywords(value: Any, rule: CustomRule | Prerequisite) -> bool:
    if not isinstance(value, (str, int, float)) or isinstance(value, bool):
        return False
    text = str(value).casefold()
    spans = []
    for word in rule.exclude_keywords:
        term = word.casefold()
        spans.extend((start, start + len(term)) for start in _positions(text, term))

    def matches(word):
        term = word.casefold()
        return any(
            not any(left <= start and start + len(term) <= right for left, right in spans)
            for start in _positions(text, term)
        )

    match = all if rule.operator == "contains_all" else any
    return bool(rule.keywords) and match(matches(word) for word in rule.keywords)


def evaluate_rule(value: Any, rule: CustomRule | Prerequisite) -> bool:
    """判斷單一值是否符合規則；數值轉換失敗安全地回傳 False。"""
    if is_blank_value(value):
        return False
    if rule.operator == "exact":
        return str(value).strip() == str(rule.value).strip()
    if rule.operator in KEYWORD_OPERATORS:
        return _matches_keywords(value, rule)
    number = to_number(value)
    if number is None:
        return False
    if rule.operator == "range":
        return float(rule.minimum) <= number <= float(rule.maximum)
    target = float(rule.value)
    return {
        ">": number > target,
        ">=": number >= target,
        "<": number < target,
        "<=": number <= target,
    }[rule.operator]


def evaluate_custom_level(value: Any, gender: Any, rules: Iterable[CustomRule]) -> EvaluationResult:
    """專用性別規則優先、各群組依列表順序採 first match wins。"""
    ordered = list(rules)
    normalized_gender = str(gender).strip() if gender is not None else ""
    groups: list[list[CustomRule]] = []
    if normalized_gender in {"男", "女"}:
        groups.append([rule for rule in ordered if rule.gender == normalized_gender])
    groups.append([rule for rule in ordered if rule.gender == "共用"])
    numeric_failed = False
    for group in groups:
        for rule in group:
            if rule.operator in NUMERIC_OPERATORS and to_number(value) is None and not is_blank_value(value):
                numeric_failed = True
            if evaluate_rule(value, rule):
                return EvaluationResult(rule.level, numeric_failed)
    return EvaluationResult(None, numeric_failed)


def rules_have_same_condition(first: CustomRule, second: CustomRule) -> bool:
    """判斷運算子和條件是否完全相同（不比較分級）。"""
    if first.operator != second.operator:
        return False
    if first.operator == "range":
        return float(first.minimum) == float(second.minimum) and float(first.maximum) == float(second.maximum)
    if first.operator == "exact":
        return str(first.value).strip() == str(second.value).strip()
    if first.operator in KEYWORD_OPERATORS:
        return (
            {term.casefold() for term in first.keywords} == {term.casefold() for term in second.keywords}
            and {term.casefold() for term in first.exclude_keywords} == {term.casefold() for term in second.exclude_keywords}
        )
    return float(first.value) == float(second.value)


def rules_overlap(first: CustomRule, second: CustomRule) -> bool:
    """精確判斷兩條規則是否存在至少一個可同時符合的值。"""
    if first.operator in KEYWORD_OPERATORS or second.operator in KEYWORD_OPERATORS:
        if first.operator == "exact":
            return evaluate_rule(str(first.value).strip(), second)
        if second.operator == "exact":
            return evaluate_rule(str(second.value).strip(), first)
        return rules_have_same_condition(first, second)
    if first.operator == "exact" and second.operator == "exact":
        return str(first.value).strip() == str(second.value).strip()
    if first.operator == "exact":
        return _numeric_rule_matches(first.value, second)
    if second.operator == "exact":
        return _numeric_rule_matches(second.value, first)

    first_low, first_low_closed, first_high, first_high_closed = _numeric_bounds(first)
    second_low, second_low_closed, second_high, second_high_closed = _numeric_bounds(second)
    low = max(first_low, second_low)
    high = min(first_high, second_high)
    if low < high:
        return True
    if low > high:
        return False
    first_contains = _bound_contains(first_low, first_low_closed, first_high, first_high_closed, low)
    second_contains = _bound_contains(second_low, second_low_closed, second_high, second_high_closed, low)
    return first_contains and second_contains


def _same_source(first, second) -> bool:
    if first.header and second.header and normalized_header(first.header) != normalized_header(second.header):
        return False
    if first.column and second.column:
        return first.column == second.column
    return bool(first.header and second.header)


def _same_group(first, second) -> bool:
    if first.item_id or second.item_id:
        return bool(first.item_id) and first.item_id == second.item_id
    return _same_source(first, second)


def _prerequisite_relation(first, second) -> str:
    if first is None and second is None:
        return "same"
    if first is None or second is None or not _same_source(first, second):
        return "possible"
    if rules_have_same_condition(first, second):
        return "same"
    if first.operator not in KEYWORD_OPERATORS and second.operator not in KEYWORD_OPERATORS:
        if not rules_overlap(first, second):
            return "exclusive"
    return "possible"


def find_rule_conflicts(rules: list[CustomRule]) -> list[RuleConflict]:
    """只比較相同欄位、相同性別群組內的規則。"""
    conflicts: list[RuleConflict] = []
    for first_index, first in enumerate(rules):
        for second_index in range(first_index + 1, len(rules)):
            second = rules[second_index]
            if not _same_group(first, second) or first.gender != second.gender:
                continue
            relation = _prerequisite_relation(first.prerequisite, second.prerequisite)
            if relation == "exclusive":
                continue
            if not _same_source(first, second):
                conflicts.append(RuleConflict(first_index, second_index, "possible_conditional_match"))
                continue
            same_condition = relation == "same" and rules_have_same_condition(first, second)
            if not rules_overlap(first, second):
                if first.operator in KEYWORD_OPERATORS and second.operator in KEYWORD_OPERATORS:
                    conflicts.append(RuleConflict(first_index, second_index, "possible_keyword_match"))
                continue
            if same_condition and first.level == second.level:
                kind = "duplicate"
            elif same_condition:
                kind = "same_condition"
            else:
                kind = "overlap" if relation == "same" else "possible_conditional_match"
            conflicts.append(RuleConflict(first_index, second_index, kind))
    return conflicts


def find_override_pairs(rules: list[CustomRule]) -> list[tuple[int, int]]:
    """找出男／女專用規則與同欄共用規則可能同時命中的組合。"""
    pairs: list[tuple[int, int]] = []
    for specific_index, specific in enumerate(rules):
        if specific.gender not in {"男", "女"}:
            continue
        for common_index, common in enumerate(rules):
            if (common.gender == "共用" and _same_group(specific, common) and _same_source(specific, common)
                    and _prerequisite_relation(specific.prerequisite, common.prerequisite) == "same"
                    and rules_overlap(specific, common)):
                pairs.append((specific_index, common_index))
    return pairs


def _numeric_bounds(rule: CustomRule) -> tuple[float, bool, float, bool]:
    if rule.operator == "range":
        return float(rule.minimum), True, float(rule.maximum), True
    value = float(rule.value)
    if rule.operator == ">":
        return value, False, inf, False
    if rule.operator == ">=":
        return value, True, inf, False
    if rule.operator == "<":
        return -inf, False, value, False
    return -inf, False, value, True


def _numeric_rule_matches(value: Any, rule: CustomRule) -> bool:
    number = to_number(value)
    if number is None:
        return False
    low, low_closed, high, high_closed = _numeric_bounds(rule)
    return _bound_contains(low, low_closed, high, high_closed, number)


def _bound_contains(low: float, low_closed: bool, high: float, high_closed: bool, value: float) -> bool:
    return (value > low or value == low and low_closed) and (value < high or value == high and high_closed)
