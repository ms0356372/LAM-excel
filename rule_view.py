"""自訂規則的唯讀呈現、搜尋與狀態彙整。"""

from __future__ import annotations

from dataclasses import dataclass, replace
from typing import Mapping

from rule_engine import find_override_pairs, find_rule_conflicts
from rule_models import OPERATOR_LABELS, CustomRule, ExamItem, format_rule_details
from source_location import locate_source
from openpyxl.utils.cell import column_index_from_string, get_column_letter


@dataclass(frozen=True)
class RuleStatus:
    severity: str
    messages: tuple[str, ...] = ()

    @property
    def text(self) -> str:
        if not self.messages:
            return "正常"
        if len(self.messages) == 1:
            return f"⚠ {self.messages[0]}"
        return f"⚠ {len(self.messages)} 個問題"


def collect_rule_statuses(
    rules: list[CustomRule], available_columns: set[str] | Mapping[str, str] | None = None,
    *, exam_items: Mapping[str, ExamItem] | None = None
) -> list[RuleStatus]:
    """以既有衝突檢查結果建立每條規則共用的顯示狀態。"""
    messages: list[list[str]] = [[] for _ in rules]
    severities = ["normal" for _ in rules]
    valid_rules: list[CustomRule] = []
    original_indexes: list[int] = []
    for index, rule in enumerate(rules):
        try:
            rule.validate()
        except ValueError as exc:
            detail = str(exc)
            if "下限不可大於上限" in detail:
                label = "區間異常"
            elif "必須是數字" in detail:
                label = "數值條件錯誤"
            else:
                label = detail
            messages[index].append(label); severities[index] = "error"
        else:
            valid_rules.append(rule); original_indexes.append(index)

    worksheet = (
        {column_index_from_string(letter): header for letter, header in available_columns.items()}
        if isinstance(available_columns, Mapping) else {}
    )
    eligible = {column: header for column, header in worksheet.items() if header}

    def bound_source(source):
        if source is None or not eligible:
            return source
        location = locate_source(source.column, source.header, worksheet, eligible)
        if location.column is None:
            return source
        return replace(source, column=get_column_letter(location.column), header=eligible[location.column])

    resolved_items = {}
    for item in (exam_items or {}).values():
        if not eligible:
            break
        location = locate_source(item.column, item.header, worksheet, eligible)
        if location.column is not None:
            resolved_items.setdefault(get_column_letter(location.column), []).append(item.item_id)
    effective_rules = []
    for rule in valid_rules:
        bound = bound_source(rule)
        item_ids = resolved_items.get(bound.column, [])
        item_id = rule.item_id or (item_ids[0] if len(item_ids) == 1 else "")
        effective_rules.append(replace(bound, prerequisite=bound_source(rule.prerequisite), item_id=item_id))
    for conflict in find_rule_conflicts(effective_rules):
        label = {
            "duplicate": "完全重複",
            "same_condition": "相同條件不同分級",
            "overlap": "規則重疊",
            "possible_keyword_match": "關鍵字可能同時出現，依規則順序判定",
            "possible_conditional_match": "前置條件或不同來源可能同時命中",
        }[conflict.kind]
        item = (exam_items or {}).get(effective_rules[conflict.first_index].item_id)
        if item and item.decision == "highest" and conflict.kind not in {"same_condition", "duplicate"}:
            label = label.replace("，依規則順序判定", "") + "，同時命中時取最高級數"
        for valid_index in (conflict.first_index, conflict.second_index):
            index = original_indexes[valid_index]
            if label not in messages[index]:
                messages[index].append(label)
                severities[index] = "warning"

    for specific, common in find_override_pairs(effective_rules):
        for valid_index in (specific, common):
            index = original_indexes[valid_index]
            if "與共用規則重疊" not in messages[index]:
                messages[index].append("與共用規則重疊")
                severities[index] = "warning"

    if isinstance(available_columns, Mapping):
        for index, rule in enumerate(rules):
            if severities[index] == "error":
                continue
            for title, source in (("來源", rule), ("前置", rule.prerequisite)):
                if source is None:
                    continue
                location = locate_source(source.column, source.header, worksheet, eligible)
                if location.column is None or not source.header:
                    messages[index].append(f"{title}：{location.detail}")
                    if not location.candidates:
                        severities[index] = "error"
                    elif severities[index] == "normal":
                        severities[index] = "warning"
    elif available_columns is not None:
        for index, rule in enumerate(rules):
            if rule.column and rule.column not in available_columns:
                messages[index].append("欄位不存在")
                severities[index] = "error"

    return [RuleStatus(severities[index], tuple(items)) for index, items in enumerate(messages)]


def rule_search_text(rule: CustomRule, header: str = "") -> str:
    return " ".join((rule.column, rule.header or header, rule.gender, OPERATOR_LABELS[rule.operator], format_rule_details(rule), rule.level)).casefold()


def filter_rule_indexes(
    rules: list[CustomRule], statuses: list[RuleStatus], headers: dict[str, str],
    search: str = "", gender: str = "全部", level: str = "全部",
    status: str = "全部",
) -> list[int]:
    needle = search.strip().casefold()
    result: list[int] = []
    for index, rule in enumerate(rules):
        item_status = statuses[index]
        if needle and needle not in rule_search_text(rule, headers.get(rule.column, "")):
            continue
        if gender != "全部" and rule.gender != gender:
            continue
        if level != "全部" and rule.level != level:
            continue
        if status != "全部" and {"正常": "normal", "警告": "warning", "錯誤": "error"}[status] != item_status.severity:
            continue
        result.append(index)
    return result
