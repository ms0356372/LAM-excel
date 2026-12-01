"""分級設定、JSON 版本遷移與安全讀寫。"""

from __future__ import annotations

import json
import os
import re
import sys
from dataclasses import asdict, dataclass, field
from pathlib import Path
from tempfile import NamedTemporaryFile

from openpyxl.utils.cell import column_index_from_string

from metabolic_engine import METABOLIC_FIELDS
from rule_models import VALID_LEVELS, CustomRule

RULE_FORMAT_VERSION = 2
EXCEL_MAX_ROWS = 1_048_576
EXCEL_MAX_COLUMNS = 16_384


def parse_start_row(value) -> int:
    if isinstance(value, float) and value.is_integer():
        value = int(value)
    text = str(value).strip()
    if not re.fullmatch(r"[0-9]{1,7}", text) or not 2 <= int(text) <= EXCEL_MAX_ROWS:
        raise ValueError("資料起始列必須為第 2 至 1048576 列之間的整數。")
    return int(text)


@dataclass(frozen=True)
class ColumnMapping:
    column: str
    header: str


@dataclass(frozen=True)
class GradingSettings:
    data_start_row: int = 2
    metabolic_enabled: bool = False
    metabolic_level: str = "第三級"
    metabolic_columns: dict[str, ColumnMapping] = field(default_factory=dict)

    def to_dict(self) -> dict:
        return asdict(self)

    @classmethod
    def from_dict(cls, data: dict) -> GradingSettings:
        if not isinstance(data, dict):
            raise ValueError("分級設定必須是物件。")
        start = parse_start_row(data.get("data_start_row", 2))
        enabled = data.get("metabolic_enabled", False)
        if not isinstance(enabled, bool):
            raise ValueError("代謝症候群啟用設定必須為是或否。")
        level = data.get("metabolic_level", "第三級")
        if level not in VALID_LEVELS:
            raise ValueError("代謝症候群分級必須為第一級至第四級。")
        raw = data.get("metabolic_columns", {})
        if not isinstance(raw, dict):
            raise ValueError("代謝症候群欄位對應格式錯誤。")
        columns = {}
        for name, mapping in raw.items():
            if name not in METABOLIC_FIELDS or not isinstance(mapping, dict):
                raise ValueError(f"代謝症候群欄位對應無效：{name}")
            column = str(mapping.get("column", "")).strip().upper()
            header = mapping.get("header")
            if (
                not re.fullmatch(r"[A-Z]{1,3}", column)
                or column_index_from_string(column) > EXCEL_MAX_COLUMNS
                or not isinstance(header, str) or not header.strip()
            ):
                raise ValueError(f"代謝症候群欄位對應須包含有效欄位字母與表頭：{name}")
            columns[name] = ColumnMapping(column, header.strip())
        if len({item.column for item in columns.values()}) != len(columns):
            raise ValueError("代謝症候群各指標必須使用不同的來源欄位。")
        return cls(start, enabled, level, columns)

    def describe(self) -> str:
        lines = [
            f"資料起始列：{self.data_start_row}",
            f"代謝症候群：{'啟用' if self.metabolic_enabled else '停用'}，符合時列入{self.metabolic_level}",
        ]
        lines.extend(f"{name}：{mapping.column} 欄 {mapping.header}" for name, mapping in self.metabolic_columns.items())
        if not self.metabolic_columns:
            lines.append("代謝症候群欄位：依工作表表頭辨識")
        return "\n".join(lines)


def default_rules_path() -> Path:
    base = Path(os.getenv("APPDATA", Path.home())) if getattr(sys, "frozen", False) else Path(__file__).resolve().parent
    return base / "Excel管理級數整理工具" / "custom_rules.json" if getattr(sys, "frozen", False) else base / "custom_rules.json"


def save_rules(path: str | Path, rules: list[CustomRule], settings: GradingSettings | None = None) -> None:
    destination = Path(path)
    destination.parent.mkdir(parents=True, exist_ok=True)
    payload = {
        "version": RULE_FORMAT_VERSION,
        "rules": [rule.to_dict() for rule in rules],
        "settings": (settings or GradingSettings()).to_dict(),
    }
    temporary = None
    try:
        with NamedTemporaryFile(mode="w", encoding="utf-8", dir=destination.parent, delete=False) as stream:
            temporary = Path(stream.name)
            json.dump(payload, stream, ensure_ascii=False, indent=2, allow_nan=False)
        temporary.replace(destination)
    finally:
        if temporary is not None:
            temporary.unlink(missing_ok=True)


def load_rule_document(path: str | Path) -> tuple[list[CustomRule], int, GradingSettings, bool]:
    source = Path(path)
    if not source.exists():
        return [], 0, GradingSettings(), True
    try:
        payload = json.loads(source.read_text(encoding="utf-8"))
        if not isinstance(payload, dict):
            raise ValueError("規則檔最外層必須是 JSON 物件。")
        version = payload.get("version")
        if type(version) is not int or version not in (1, RULE_FORMAT_VERSION) or not isinstance(payload.get("rules"), list):
            raise ValueError("不支援的規則檔格式。")
        legacy = version == 1
        settings = GradingSettings() if legacy else GradingSettings.from_dict(payload.get("settings"))
        active = [item for item in payload["rules"] if not isinstance(item, dict) or item.get("enabled", True) is not False]
        return [CustomRule.from_dict(item) for item in active], len(payload["rules"]) - len(active), settings, legacy
    except (OSError, TypeError, ValueError) as exc:
        raise ValueError(f"規則檔無法讀取：{exc}") from exc


def load_rules_with_legacy_info(path: str | Path) -> tuple[list[CustomRule], int]:
    rules, ignored, _, _ = load_rule_document(path)
    return rules, ignored


def load_rules(path: str | Path) -> list[CustomRule]:
    """載入規則，忽略舊格式中停用的規則。"""
    return load_rules_with_legacy_info(path)[0]
