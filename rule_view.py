"""自訂規則的唯讀呈現、搜尋與狀態彙整。"""

from __future__ import annotations

from dataclasses import dataclass, replace
from typing import Mapping

from rule_engine import find_override_pairs, find_rule_conflicts
from rule_models import OPERATOR_LABELS, CustomRule, ExamItem, format_rule_details
from source_location import locate_source
from openpyxl.utils.cell import column_index_from_string, get_column_letter


STATUS_LABELS = {"normal": "正常", "info": "提示", "warning": "警告", "error": "錯誤"}
STATUS_COLORS = {"info": "#e7f3ff", "warning": "#fff3cd", "error": "#f8d7da"}


def status_summary(items):
    counts = dict.fromkeys(STATUS_LABELS, 0)
    for item in items:
        counts[item.severity] += 1
    return "｜".join(f"{label} {counts[key]}" for key, label in STATUS_LABELS.items())


@dataclass(frozen=True)
class RuleStatus:
    severity: str
    messages: tuple[str, ...] = ()
    notices: tuple[str, ...] = ()

    @property
    def text(self) -> str:
        return STATUS_LABELS[self.severity]

    @property
    def export_text(self) -> str:
        return "｜".join((self.text, *self.messages))


def collect_rule_statuses(
    rules: list[CustomRule], available_columns: set[str] | Mapping[str, str] | None = None,
    *, exam_items: Mapping[str, ExamItem] | None = None
) -> list[RuleStatus]:
    """以既有衝突檢查結果建立每條規則共用的顯示狀態。"""
    messages: list[list[str]] = [[] for _ in rules]
    severities = ["normal" for _ in rules]
    notices: list[list[str]] = [[] for _ in rules]
    valid_rules: list[CustomRule] = []
    original_indexes: list[int] = []
    for index, rule in enumerate(rules):
        try:
            rule.validate()
            if exam_items is not None and rule.item_id and rule.item_id not in exam_items:
                raise ValueError(f"規則引用不存在的檢查項目：{rule.item_id}")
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
        expected = item and item.decision == "highest" and conflict.kind not in {"same_condition", "duplicate"}
        if expected:
            label = label.replace("，依規則順序判定", "") + "，同時命中時取最高級數"
        for valid_index in (conflict.first_index, conflict.second_index):
            index = original_indexes[valid_index]
            if label not in messages[index]:
                messages[index].append(label)
                if expected:
                    notices[index].append(label)
                    if severities[index] == "normal":
                        severities[index] = "info"
                else:
                    severities[index] = "warning"

    for specific, common in find_override_pairs(effective_rules):
        for valid_index in (specific, common):
            index = original_indexes[valid_index]
            if "與共用規則重疊" not in messages[index]:
                messages[index].append("與共用規則重疊")
                notices[index].append("與共用規則重疊")
                if severities[index] == "normal":
                    severities[index] = "info"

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
                    elif location.column is None:
                        if severities[index] != "error":
                            severities[index] = "warning"
                    else:
                        notices[index].append(messages[index][-1])
                        if severities[index] == "normal":
                            severities[index] = "info"
    elif available_columns is not None:
        for index, rule in enumerate(rules):
            if rule.column and rule.column not in available_columns:
                messages[index].append("欄位不存在")
                severities[index] = "error"

    return [RuleStatus(severities[index], tuple(items), tuple(notices[index])) for index, items in enumerate(messages)]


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
        if status != "全部" and STATUS_LABELS[item_status.severity] != status:
            continue
        result.append(index)
    return result
