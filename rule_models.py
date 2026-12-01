"""自訂分級規則的資料模型與驗證。"""

from __future__ import annotations

from dataclasses import asdict, dataclass, field
from math import isfinite
import re
from typing import Any
from unicodedata import normalize

from openpyxl.utils.cell import column_index_from_string


VALID_GENDERS = ("共用", "男", "女")
KEYWORD_OPERATORS = ("contains_any", "contains_all")
VALID_OPERATORS = ("range", ">", ">=", "<", "<=", "exact", *KEYWORD_OPERATORS)
VALID_LEVELS = ("第一級", "第二級", "第三級", "第四級")
OPERATOR_LABELS = {
    "range": "區間",
    ">": ">",
    ">=": ">=",
    "<": "<",
    "<=": "<=",
    "exact": "完全相符",
    "contains_any": "包含任一關鍵字",
    "contains_all": "包含全部關鍵字",
}
LABEL_TO_OPERATOR = {label: operator for operator, label in OPERATOR_LABELS.items()}


def parse_keywords(value: Any) -> list[str]:
    """保留原始拼法及順序，忽略空白與大小寫重複詞。"""
    if value is None:
        return []
    if isinstance(value, (str, int, float)) and not isinstance(value, bool):
        value = [str(value)]
    if not isinstance(value, list) or any(not isinstance(word, str) for word in value):
        raise ValueError("關鍵字必須為文字清單。")
    words: dict[str, str] = {}
    for entry in value:
        for word in re.split(r"[；;\r\n]+", entry):
            word = word.strip()
            if word:
                words.setdefault(word.casefold(), word)
    return list(words.values())


NO_GRADE = "不分級"
MANUAL_REVIEW = "待人工確認"
FALLBACKS = (NO_GRADE, *VALID_LEVELS, MANUAL_REVIEW)
DECISION_LABELS = {"first_match": "依規則順序", "highest": "最高級數"}


def normalize_column(value: Any) -> str:
    return normalize("NFKC", str(value or "")).strip().upper()


def validate_source(column: str, header: str) -> None:
    if not column and not header:
        raise ValueError("來源欄位與表頭至少填寫一項。")
    if column and not re.fullmatch(r"[A-Z]{1,3}", column):
        raise ValueError("規則來源欄位格式錯誤。")
    if column and column_index_from_string(column) > 16_384:
        raise ValueError("規則來源欄位超出 Excel 可用範圍。")


def validate_item_id(value: str) -> None:
    if not value or len(value) > 80 or any(char.isspace() for char in value):
        raise ValueError("檢查項目識別須為 1～80 個無空白字元。")


@dataclass(frozen=True)
class ExamItem:
    item_id: str
    column: str = ""
    header: str = ""
    output_name: str = ""
    decision: str = "first_match"
    fallback: str | None = None

    @classmethod
    def from_dict(cls, data: dict) -> ExamItem:
        if not isinstance(data, dict):
            raise ValueError("檢查項目設定必須是物件。")
        if any(key not in cls.__dataclass_fields__ for key in data):
            raise ValueError("檢查項目含有不支援的欄位。")
        item = cls(
            str(data.get("item_id") or "").strip(),
            normalize_column(data.get("column")),
            str(data.get("header") or "").strip(),
            str(data.get("output_name") or "").strip(),
            str(data.get("decision", "first_match")),
            None if data.get("fallback") in (None, "") else data["fallback"],
        )
        validate_item_id(item.item_id)
        validate_source(item.column, item.header)
        if item.decision not in DECISION_LABELS:
            raise ValueError(f"檢查項目 {item.item_id} 的判定方式無效。")
        if item.fallback is not None and item.fallback not in FALLBACKS:
            raise ValueError(f"檢查項目 {item.item_id} 的未命中處理無效。")
        return item


@dataclass
class Prerequisite:
    column: str = ""
    header: str = ""
    operator: str = ""
    value: Any = None
    minimum: float | None = None
    maximum: float | None = None
    keywords: list[str] = field(default_factory=list)
    exclude_keywords: list[str] = field(default_factory=list)

    @classmethod
    def from_dict(cls, data: dict) -> Prerequisite:
        if not isinstance(data, dict) or any(key not in cls.__dataclass_fields__ for key in data):
            raise ValueError("前置條件格式無效。")
        condition = cls(**data)
        condition.validate()
        return condition

    def validate(self) -> None:
        self.column = normalize_column(self.column)
        self.header = str(self.header or "").strip()
        self.operator = str(self.operator or "").strip()
        validate_source(self.column, self.header)
        validate_condition(self)
        if self.operator not in KEYWORD_OPERATORS and (self.keywords or self.exclude_keywords):
            raise ValueError("前置關鍵字與排除詞僅適用於關鍵字規則。")
        if self.operator != "range" and any(limit not in (None, "") for limit in (self.minimum, self.maximum)):
            raise ValueError("非區間前置條件不可填寫上下限。")
        if self.operator in ("range", *KEYWORD_OPERATORS) and self.value not in (None, ""):
            raise ValueError("前置條件包含不適用的判斷值。")


@dataclass
class CustomRule:
    """一條可序列化、可排序的自訂分級規則。"""

    column: str
    gender: str
    operator: str
    level: str
    value: Any = None
    minimum: float | None = None
    maximum: float | None = None
    header: str = ""
    note: str = ""
    keywords: list[str] = field(default_factory=list)
    exclude_keywords: list[str] = field(default_factory=list)

    item_id: str = ""
    prerequisite: Prerequisite | None = None

    def __post_init__(self) -> None:
        self.column = normalize_column(self.column)
        self.gender = str(self.gender).strip()
        self.operator = str(self.operator).strip()
        self.level = str(self.level).strip()
        self.header = str(self.header or "").strip()
        self.note = str(self.note or "").strip()
        self.item_id = str(self.item_id or "").strip()

    def validate(self) -> None:
        validate_source(self.column, self.header)
        if self.item_id:
            validate_item_id(self.item_id)
        if self.prerequisite is not None:
            self.prerequisite.validate()
        if self.gender not in VALID_GENDERS:
            raise ValueError("規則性別必須為共用、男或女。")
        if self.level not in VALID_LEVELS:
            raise ValueError("規則分級必須為第一級至第四級。")
        validate_condition(self)

    @property
    def condition_text(self) -> str:
        return format_rule_condition(self)

    def to_dict(self) -> dict[str, Any]:
        data = asdict(self)
        return {key: value for key, value in data.items() if value is not None}

    @classmethod
    def from_dict(cls, data: dict[str, Any]) -> "CustomRule":
        if not isinstance(data, dict):
            raise ValueError("規則內容必須是 JSON 物件。")
        rule = cls(
            column=data.get("column", ""), gender=data.get("gender", "共用"),
            operator=data.get("operator", ""), level=data.get("level", ""),
            value=data.get("value"),
            minimum=data.get("minimum", data.get("min")),
            maximum=data.get("maximum", data.get("max")),
            header=data.get("header", ""), note=data.get("note", ""),
            keywords=data.get("keywords", []), exclude_keywords=data.get("exclude_keywords", []),
            item_id=data.get("item_id", ""),
            prerequisite=Prerequisite.from_dict(data["prerequisite"]) if data.get("prerequisite") is not None else None,
        )
        rule.validate()
        return rule


def validate_condition(self: CustomRule | Prerequisite) -> None:
    if self.operator not in VALID_OPERATORS:
        raise ValueError("規則判斷方式無效。")
    if self.operator == "range":
        self.minimum = _number(self.minimum, "區間下限")
        self.maximum = _number(self.maximum, "區間上限")
        if self.minimum > self.maximum:
            raise ValueError("區間下限不可大於上限。")
    elif self.operator in {">", ">=", "<", "<="}:
        self.value = _number(self.value, "比較數值")
    elif self.operator in KEYWORD_OPERATORS:
        self.keywords = parse_keywords(self.keywords)
        self.exclude_keywords = parse_keywords(self.exclude_keywords)
        if not self.keywords:
            raise ValueError("請至少輸入一個關鍵字。")
    elif self.value is None or str(self.value).strip() == "":
        raise ValueError("完全相符的內容不可空白。")


def _number(value: Any, name: str) -> float:
    try:
        if isinstance(value, str):
            value = value.strip()
        if value == "" or value is None or isinstance(value, bool):
            raise ValueError
        number = float(value)
        if not isfinite(number):
            raise ValueError
        return number
    except (TypeError, ValueError, OverflowError) as exc:
        raise ValueError(f"{name}必須是數字。") from exc


def _display_number(value: Any) -> str:
    number = float(value)
    return str(int(number)) if number.is_integer() else str(number)


def format_rule_condition(rule: CustomRule) -> str:
    """將規則條件轉為列表、總覽及警告訊息共用的使用者文字。"""
    if rule.operator == "range":
        return f"{_display_number(rule.minimum)} ～ {_display_number(rule.maximum)}"
    if rule.operator == "exact":
        return f"完全相符：{str(rule.value).strip()}"
    if rule.operator in KEYWORD_OPERATORS:
        terms = "；".join(rule.keywords)
        excluded = "；".join(rule.exclude_keywords)
        return f"{terms}（排除：{excluded}）" if excluded else terms
    return f"{rule.operator} {_display_number(rule.value)}"


def format_rule_details(rule: CustomRule) -> str:
    text = format_rule_condition(rule)
    if rule.prerequisite is not None:
        condition = rule.prerequisite
        source = " ".join(part for part in (condition.column, condition.header) if part)
        text += f"｜前置：{source} {format_rule_condition(condition)}"
    if rule.item_id:
        text += f"｜項目：{rule.item_id}"
    return text
