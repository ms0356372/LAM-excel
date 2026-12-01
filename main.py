"""Excel 管理級數整理工具。

此程式需在 Windows 且已安裝 Microsoft Excel 的環境執行，透過 pywin32 讀取
Excel 原生 COM 屬性 Interior.ColorIndex，以保留格式、公式、巨集與工作表設定。
"""

from __future__ import annotations

import os
import queue
import re
import tempfile
import threading
from copy import deepcopy
from datetime import datetime
from dataclasses import dataclass, field, replace
from pathlib import Path
from typing import Any
from uuid import uuid4

import tkinter as tk
from tkinter import filedialog, messagebox, ttk

import customtkinter as ctk

from config_manager import (
    EXCEL_MAX_COLUMNS, EXCEL_MAX_ROWS, ColumnMapping, GradingSettings,
    default_rules_path, load_rule_document, parse_start_row, save_rules,
)
from metabolic_engine import METABOLIC_FIELDS, field_candidates, field_is_compatible, screen_metabolic
from rule_engine import (
    evaluate_custom_level,
    find_override_pairs,
    find_rule_conflicts,
    is_blank_value,
)
from rule_models import (
    KEYWORD_OPERATORS,
    LABEL_TO_OPERATOR,
    OPERATOR_LABELS,
    VALID_GENDERS,
    VALID_LEVELS,
    CustomRule,
    format_rule_condition,
    parse_keywords,
)
from rule_view import collect_rule_statuses, filter_rule_indexes
from rule_excel import (
    RuleExcelError, export_rules_to_excel,
    parse_rules_excel,
)


ctk.set_appearance_mode("System")
ctk.set_default_color_theme("blue")


DEFAULT_RANGE = "M1:R2000"
APP_VERSION = "2.1"
LEVEL_HEADERS = list(VALID_LEVELS)
LEVEL_ALIASES = {name: level for level in LEVEL_HEADERS for name in (level, level[1:])}
NON_SOURCE_HEADERS = {"管理級數", "總評", *LEVEL_ALIASES}
COLOR_TO_LEVEL = {-4142: "第一級", 34: "第二級", 6: "第三級", 3: "第四級"}
SAVE_FORMATS = {".xlsx": 51, ".xlsm": 52, ".xls": 56}

HELP_SECTIONS = [
    ("一、程式用途", """本工具用於整理 Excel 指定範圍中的儲存格資料，依照 Excel 原生的 Interior.ColorIndex 判斷管理級數，並將符合條件的欄位表頭整理到「第一級」、「第二級」、「第三級」、「第四級」對應欄位中。"""),
    ("二、支援的 Excel 格式", """支援：
• .xlsx
• .xlsm
• .xls

建議優先使用 .xlsx。
如果使用 .xlsm，程式會保留原有 VBA 巨集。"""),
    ("三、匯入 Excel 前注意事項", "Excel 第 1 列固定為表頭。關閉原始活頁簿後，選擇工作表、分析範圍及資料起始列。"),
    ("四、ColorIndex 判斷規則", """ColorIndex -4142 → 第一級
ColorIndex 34    → 第二級
ColorIndex 6     → 第三級
ColorIndex 3     → 第四級

其他 ColorIndex：不處理。

本程式判斷的是 Excel 原生 Interior.ColorIndex，不是單純依照畫面看到的 RGB 顏色判斷。"""),
    ("五、整理結果規則", """當某一個儲存格符合管理級數條件時，程式會取得該欄位第一列的表頭名稱，並寫入相同資料列的管理級數欄位。

例如：F1 = 噪音作業、F4 有資料，且 F4 的 ColorIndex = -4142，則該列「第一級」欄位會寫入：
噪音作業；

如果同一列有多個第一級項目，例如「噪音作業；」與「粉塵作業；」，最後會整理成：
噪音作業；粉塵作業；

排列順序依 Excel 欄位由左至右。"""),
    ("六、四個級數欄位", "重用第一級／一級至第四級／四級欄位，僅在工作表最右側補齊缺項。若同一級有多個欄位，請選擇輸出位置。管理級數與總評保留原樣。"),
    ("七、資料範圍", "例如 M1:R2000，資料起始列設為 4 時，僅讀取 M～R 欄第 4～2000 列並更新相同列的分級結果。"),
    ("八、代謝症候群", "可在兩種模式勾選並指定級數。男性腰圍 ≥90 cm、女性 ≥80 cm；收縮壓 ≥130 或舒張壓 ≥85 mmHg 合計一項；空腹血糖 ≥100、三酸甘油酯 ≥150、男性 HDL-C <40 或女性 <50 mg/dL。確認三項異常即符合，缺漏可能列為待確認。未納入用藥資訊的數值篩檢不等同完整臨床診斷。"),
    ("九、輸出", "另存為與原始檔相同格式的新檔。若輸出檔已存在，請先確認是否覆蓋。"),
]

CUSTOM_HELP_SECTIONS = [
    ("功能說明", "依 Excel 儲存格實際內容，按照使用者設定的規則，產生第一級至第四級。"),
    ("Excel 格式", "第一列必須為表頭。使用男／女專用規則時，第一列也必須有「性別」，內容使用「男」或「女」；性別欄可以位於分析範圍外。"),
    ("分析資料範圍", "例如 M1:R2000 代表只分析 M～R 的來源欄位，資料依「資料起始列」設定。所有規則欄位都必須位於範圍內。執行時會核對規則表頭。"),
    ("規則種類", "支援區間、>、>=、<、<=、完全相符、包含任一關鍵字、包含全部關鍵字。關鍵字每行一個，英文忽略大小寫；排除詞只排除該詞涵蓋的命中位置。"),
    HELP_SECTIONS[-2],
    ("比較範例", ">10.6 → 第三級\n<25.8 → 第二級\n數字或看起來是數字的文字都會嘗試轉換。"),
    ("完全相符範例", "++ → 第二級\n代謝症候群 → 第四級\n比較前會移除前後空白，但不是模糊搜尋。"),
    ("男女設定", "共用：男女皆使用。\n男／女：只套用相同性別。專用規則先判斷；若沒有符合，再使用共用規則。"),
    ("規則順序與衝突", "同一欄位與同一性別群組由上至下判斷，第一個符合的規則為準。可用上移／下移調整順序。新增或編輯時會精確檢查重疊；完全相同規則不得重複，其他重疊可由使用者確認後保存，列表會顯示 ⚠。開始整理前也會再次確認。男女專用規則與共用規則可能同時命中時只屬覆寫提醒，專用規則仍優先。"),
    ("規則列表", "規則列表顯示順序、欄位、表頭、性別、判斷方式、條件、分級及狀態。可新增、編輯、刪除、上移、下移及重新整理；順序會影響 first match wins。"),
    ("規則狀態", "狀態欄可協助檢查規則重疊、完全重複、相同條件不同分級、欄位不存在等問題；選取規則後可查看完整狀態。"),
    ("刪除規則", "存在的規則會直接生效。如果某條規則不再使用，請在規則列表選取後按「刪除規則」；系統不保留停用規則。"),
    ("規則總覽", "規則總覽使用只讀表格顯示全部規則，維持正式 first match wins 順序；可搜尋，並依性別、分級及狀態篩選。如需修改，請回到主畫面的規則列表。"),
    ("Excel 匯出", "可將目前全部規則匯出成 Excel，欄位為順序、欄位、表頭、性別、判斷方式、下限、上限、判斷值、分級、備註、檢查結果及排除關鍵字。另有設定工作表。沒有規則時可產生空白範本。"),
    ("Excel 匯入", "匯入前會依序執行格式檢查、規則驗證、衝突檢查並顯示預覽，不會直接覆蓋。確認後可選擇取代全部或合併；大量修改前建議先使用備份規則。舊版 Excel 若有「啟用」欄，是／TRUE／1 會讀取，否／FALSE／0 會忽略。"),
    ("注意事項", "空白儲存格會跳過。數值規則遇到無法轉換的文字不會判斷成功，也不會中斷。規則可存成 JSON；損壞的 JSON 不會阻止程式啟動。"),
]


class ExcelProcessError(Exception):
    """可顯示給使用者的 Excel 處理錯誤。"""


@dataclass(frozen=True)
class ExcelRange:
    """使用者輸入的 Excel 範圍。"""

    start_col: int
    start_row: int
    end_col: int
    end_row: int
    data_start_row: int = 2

    @property
    def data_row_count(self) -> int:
        return self.end_row - self.data_start_row + 1


@dataclass
class ProcessStats:
    """整理完成後回傳給 GUI 的統計資訊。"""

    worksheet_name: str = ""
    actual_range: str = ""
    scanned_rows: int = 0
    non_empty_cells: int = 0
    level_counts: dict[str, int] = field(default_factory=lambda: {name: 0 for name in LEVEL_HEADERS})
    ignored_color_cells: int = 0
    output_path: str = ""
    metabolic_counts: dict[str, int] = field(default_factory=dict)

    def _metabolic_message(self) -> str:
        if not self.metabolic_counts:
            return ""
        counts = "、".join(f"{label} {count} 人" for label, count in self.metabolic_counts.items())
        return f"\n代謝症候群數值篩檢：{counts}"

    def to_message(self) -> str:
        return (
            f"實際處理的工作表名稱：{self.worksheet_name}\n"
            f"實際處理的範圍：{self.actual_range}\n"
            f"掃描的資料列數：{self.scanned_rows}\n"
            f"掃描的非空白儲存格數：{self.non_empty_cells}\n"
            f"第一級寫入項目數：{self.level_counts['第一級']}\n"
            f"第二級寫入項目數：{self.level_counts['第二級']}\n"
            f"第三級寫入項目數：{self.level_counts['第三級']}\n"
            f"第四級寫入項目數：{self.level_counts['第四級']}\n"
            f"忽略的其他 ColorIndex 儲存格數：{self.ignored_color_cells}\n"
            f"輸出檔案路徑：{self.output_path}{self._metabolic_message()}"
        )


@dataclass
class CustomProcessStats(ProcessStats):
    applied_rules: int = 0
    numeric_conversion_failures: int = 0
    unmatched_cells: int = 0

    def to_message(self) -> str:
        return (
            f"實際處理的工作表名稱：{self.worksheet_name}\n"
            f"實際處理的範圍：{self.actual_range}\n"
            f"掃描的資料列數：{self.scanned_rows}\n"
            f"掃描的非空白儲存格數：{self.non_empty_cells}\n"
            f"套用規則數：{self.applied_rules}\n"
            f"第一級項目數：{self.level_counts['第一級']}\n"
            f"第二級項目數：{self.level_counts['第二級']}\n"
            f"第三級項目數：{self.level_counts['第三級']}\n"
            f"第四級項目數：{self.level_counts['第四級']}\n"
            f"無法轉換成數字的項目數：{self.numeric_conversion_failures}\n"
            f"未符合任何規則的項目數：{self.unmatched_cells}\n"
            f"輸出檔案路徑：{self.output_path}{self._metabolic_message()}"
        )


def column_letter_to_index(column_letters: str) -> int:
    """將欄名（例如 M、AA）轉為 1-based 欄號。"""
    value = 0
    for char in column_letters.upper():
        value = value * 26 + (ord(char) - ord("A") + 1)
    return value


def column_index_to_letter(column_index: int) -> str:
    """將 1-based 欄號轉為 Excel 欄名。"""
    letters = ""
    while column_index:
        column_index, remainder = divmod(column_index - 1, 26)
        letters = chr(65 + remainder) + letters
    return letters


def validate_range(range_text: str, data_start_row: int = 2) -> ExcelRange:
    """驗證並解析 A1:B2 形式的資料範圍。"""
    match = re.fullmatch(r"\s*([A-Za-z]{1,3})(\d+)\s*:\s*([A-Za-z]{1,3})(\d+)\s*", range_text or "")
    if not match:
        raise ExcelProcessError("資料範圍格式錯誤，請使用類似 M1:R2000 的格式。")

    start_col = column_letter_to_index(match.group(1))
    start_row = int(match.group(2))
    end_col = column_letter_to_index(match.group(3))
    end_row = int(match.group(4))

    if start_col > end_col or start_row > end_row:
        raise ExcelProcessError("資料範圍格式錯誤，請使用類似 M1:R2000 的格式。")
    if start_col < 1 or end_col > EXCEL_MAX_COLUMNS or start_row < 1 or end_row > EXCEL_MAX_ROWS:
        raise ExcelProcessError("指定範圍超出 Excel 可使用範圍。")
    if start_row != 1:
        raise ExcelProcessError("範圍起始列必須為第 1 列，因為第一列為來源表頭。")
    try:
        data_start_row = parse_start_row(data_start_row)
    except ValueError as exc:
        raise ExcelProcessError(str(exc)) from exc
    if data_start_row > end_row:
        raise ExcelProcessError("資料起始列不可大於分析範圍的結束列。")
    return ExcelRange(start_col, start_row, end_col, end_row, data_start_row)


def format_range(excel_range: ExcelRange) -> str:
    """將 ExcelRange 轉回 A1:B2 字串。"""
    return f"{column_index_to_letter(excel_range.start_col)}{excel_range.start_row}:{column_index_to_letter(excel_range.end_col)}{excel_range.end_row}"


def normalize_color_index(color_index: Any) -> int | None:
    """將 COM 回傳的 ColorIndex 轉為整數，無法轉換時回傳 None。"""
    try:
        return int(color_index)
    except (TypeError, ValueError):
        return None


def default_output_path(input_path: str) -> str:
    """依原始副檔名產生預設輸出路徑，xlsm 會維持 xlsm。"""
    path = Path(input_path)
    extension = path.suffix.lower()
    output_extension = extension if extension in {".xlsm", ".xls"} else ".xlsx"
    return str(path.with_name(f"{path.stem}_整理完成{output_extension}"))


class ExcelProcessor:
    """封裝所有 Excel COM 操作，避免 GUI 與資料處理邏輯混在一起。"""

    def __init__(self, progress_callback=None, log_callback=None) -> None:
        self.progress_callback = progress_callback
        self.log_callback = log_callback
        self.excel = None
        self.workbook = None
        self._com = None

    def log(self, message: str) -> None:
        if self.log_callback:
            self.log_callback(message)

    def update_progress(self, value: int, maximum: int) -> None:
        if self.progress_callback:
            self.progress_callback(value, maximum)

    def load_worksheet_names(self, file_path: str) -> list[str]:
        """以獨立 Excel 執行個體讀取工作表名稱。"""
        self._validate_input_file(file_path)
        try:
            self._open_excel(file_path, read_only=True)
            return [sheet.Name for sheet in self.workbook.Worksheets]
        finally:
            self.release_excel_objects(save_changes=False)

    def load_worksheet_info(self, file_path: str, worksheet_name: str) -> dict[int, str]:
        self._validate_input_file(file_path)
        try:
            self._open_excel(file_path, read_only=True)
            return self._worksheet_headers(self._get_worksheet(worksheet_name))
        finally:
            self.release_excel_objects(save_changes=False)

    @staticmethod
    def _worksheet_headers(worksheet) -> dict[int, str]:
        edge = worksheet.Cells(1, worksheet.Columns.Count)
        last_col = worksheet.Columns.Count if edge.Value is not None else edge.End(-4159).Column
        return {
            col: str(worksheet.Cells(1, col).Value or "").strip()
            for col in range(1, last_col + 1)
        }

    def process_excel_data(self, file_path, worksheet_name, range_text, output_path,
                           settings=None, *, choose=None, confirm=None) -> ProcessStats:
        return self._process(file_path, worksheet_name, range_text, output_path, settings, None, choose, confirm)

    def process_custom_data(self, file_path, worksheet_name, range_text, output_path, rules,
                            settings=None, *, choose=None, confirm=None) -> CustomProcessStats:
        return self._process(file_path, worksheet_name, range_text, output_path, settings, rules, choose, confirm)

    def _process(self, file_path, worksheet_name, range_text, output_path, settings, rules, choose, confirm):
        settings = settings or GradingSettings()
        settings = GradingSettings.from_dict(settings.to_dict())
        area = validate_range(range_text, settings.data_start_row)
        self._validate_paths(file_path, output_path)
        self._ensure_writable(output_path)
        try:
            self._open_excel(file_path, read_only=True)
            worksheet = self._get_worksheet(worksheet_name)
            if area.end_col > worksheet.Columns.Count or area.end_row > worksheet.Rows.Count:
                raise ExcelProcessError("指定範圍超出此活頁簿格式可使用的範圍。")
            headers = self._worksheet_headers(worksheet)
            source = self._source_headers(headers, area, color_mode=rules is None)
            rule_map, gender_col = self._prepare_rules(rules, headers, source, choose)
            metabolic_cols = self._metabolic_columns(headers, settings, choose)
            level_columns, missing = self._plan_level_columns(worksheet, headers, choose)
            output_version = self._confirm_output(file_path, output_path, confirm)
            result_ranges = [
                worksheet.Range(worksheet.Cells(area.data_start_row, col), worksheet.Cells(area.end_row, col))
                for col in level_columns.values()
            ]
            if any(result.MergeCells is not False for result in result_ranges) or any(
                worksheet.Cells(1, level_columns[level]).MergeCells for level in missing
            ):
                raise ExcelProcessError("分級結果範圍有合併儲存格，請先取消相關的合併。")
            for level in missing:
                worksheet.Cells(1, level_columns[level]).Value = level
            for result_range in result_ranges:
                result_range.ClearContents()
            self.log(f"分析範圍：{format_range(area)}，資料第 {area.data_start_row}～{area.end_row} 列")
            stats = self._scan(
                worksheet, worksheet_name, area, source, level_columns,
                rule_map, gender_col, metabolic_cols, settings.metabolic_level,
            )
            stats.output_path = output_path
            del result_ranges, result_range, worksheet
            self._publish_output(file_path, output_path, output_version)
            return stats
        finally:
            self.release_excel_objects(save_changes=False)

    def _source_headers(self, headers, area, *, color_mode):
        source = {}
        for col in range(area.start_col, area.end_col + 1):
            header = headers.get(col, "")
            if header in NON_SOURCE_HEADERS:
                continue
            if not header and color_mode:
                raise ExcelProcessError(f"來源範圍的 {column_index_to_letter(col)} 欄表頭不可為空白。")
            if header:
                source[col] = header
        return source

    @staticmethod
    def _choose_column(title, detail, candidates, headers, choose) -> int:
        labels = {col: f"{column_index_to_letter(col)} 欄 — {headers[col]}" for col in candidates}
        if not labels:
            raise ExcelProcessError(detail + "\n沒有可用的候選欄位。")
        prompt = detail + "\n候選欄位：" + "、".join(labels.values())
        if choose is None:
            raise ExcelProcessError(prompt)
        selected = choose(title, detail, labels)
        if selected not in labels:
            raise ExcelProcessError("欄位尚未確認，已取消整理。")
        return selected

    def _prepare_rules(self, rules, headers, source, choose):
        if rules is None:
            return None, None
        if not rules:
            raise ExcelProcessError("請至少建立一條自訂規則。")
        rule_map = {}
        resolutions = {}
        for rule in rules:
            rule.validate()
            col = column_letter_to_index(rule.column)
            actual = headers.get(col, "")
            if rule.header and rule.header != actual:
                key = (col, rule.header)
                if key not in resolutions:
                    candidates = [candidate for candidate, header in source.items() if header == rule.header]
                    other = [column_index_to_letter(index) for index, header in headers.items()
                             if header == rule.header and index not in source]
                    detail = f"{rule.column} 欄預期「{rule.header}」，實際為「{actual or '空白／不存在'}」。"
                    if other:
                        detail += f"\n分析範圍外或不可用的同名欄位：{'、'.join(other)}。"
                    resolutions[key] = self._choose_column("核對規則欄位", detail, candidates, headers, choose)
                col = resolutions[key]
            elif not rule.header:
                self.log(f"規則 {rule.column} 欄未保存表頭，依欄位字母判斷。")
            if col not in source:
                raise ExcelProcessError(f"規則欄位 {rule.column} 不在分析範圍、缺少表頭或屬於保留欄位。")
            rule_map.setdefault(col, []).append(rule)
        gender_cols = [col for col, header in headers.items() if header == "性別"]
        if any(rule.gender != "共用" for rule in rules) and len(gender_cols) != 1:
            gender_col = self._choose_column("選擇性別欄位", "男女專用規則需要對應「性別」欄。", gender_cols, headers, choose)
        else:
            gender_col = gender_cols[0] if len(gender_cols) == 1 else None
        return rule_map, gender_col

    def _metabolic_columns(self, headers, settings, choose):
        if not settings.metabolic_enabled:
            return {}
        usable = {col: header for col, header in headers.items() if header and header not in NON_SOURCE_HEADERS}
        columns = {}
        for name in METABOLIC_FIELDS:
            saved = settings.metabolic_columns.get(name)
            saved_col = column_letter_to_index(saved.column) if saved else None
            available = {col: header for col, header in usable.items() if field_is_compatible(name, header)}
            candidates = field_candidates(name, available)
            if saved and available.get(saved_col) == saved.header:
                col = saved_col
            elif not saved and len(candidates) == 1:
                col = candidates[0]
            else:
                detail = f"請確認「{name}」欄位。數值單位須為 cm、mmHg 或 mg/dL。"
                if saved:
                    detail += f"\n原本對應 {saved.column} 欄「{saved.header}」，目前為「{headers.get(saved_col) or '空白／不存在'}」。"
                col = self._choose_column("代謝症候群欄位", detail, candidates or list(available), available, choose)
            if col in columns.values():
                raise ExcelProcessError("代謝症候群各指標必須對應不同欄位，請修正欄位對應。")
            columns[name] = col
            self.log(f"代謝症候群 {name}：{column_index_to_letter(col)} 欄「{headers[col]}」")
        return columns

    def _plan_level_columns(self, worksheet, headers, choose):
        columns = {}
        for level in LEVEL_HEADERS:
            candidates = [col for col, header in headers.items() if LEVEL_ALIASES.get(header) == level]
            if len(candidates) > 1:
                columns[level] = self._choose_column("選擇分級結果欄位", f"「{level}」有多個候選欄位，請選擇要寫入的位置。", candidates, headers, choose)
            elif candidates:
                columns[level] = candidates[0]
        missing = [level for level in LEVEL_HEADERS if level not in columns]
        if missing:
            # xlFormulas, xlPart, xlByColumns, xlPrevious：包含空字串公式及無表頭資料。
            last = worksheet.Cells.Find(
                What="*", After=worksheet.Cells(1, 1), LookIn=-4123, LookAt=2,
                SearchOrder=2, SearchDirection=2, MatchCase=False, SearchFormat=False,
            )
            rightmost = max((col for col, name in headers.items() if name), default=0)
            if last is not None:
                rightmost = max(rightmost, last.Column)
            if rightmost + len(missing) > worksheet.Columns.Count:
                raise ExcelProcessError("工作表最右側沒有足夠空間建立分級欄位。")
            columns.update({level: rightmost + offset for offset, level in enumerate(missing, 1)})
        return columns, missing

    @staticmethod
    def _output_version(path):
        try:
            stat = Path(path).lstat()
        except FileNotFoundError:
            return None
        return stat.st_dev, stat.st_ino, stat.st_size, stat.st_mtime_ns, stat.st_ctime_ns

    def _confirm_output(self, file_path, output_path, confirm):
        self._validate_paths(file_path, output_path)
        version = self._output_version(output_path)
        if version is not None:
            if confirm is None or not confirm("覆蓋輸出檔案", f"輸出檔案已存在，確定覆蓋？\n{output_path}"):
                raise ExcelProcessError("輸出檔案尚未確認覆蓋，已取消整理。")
        return version

    def get_cell_color_index(self, cell) -> int | None:
        """取得 Excel 原生 Interior.ColorIndex。"""
        return normalize_color_index(cell.Interior.ColorIndex)

    def _publish_output(self, file_path, output_path, expected_version):
        target = Path(output_path).absolute()
        staged = target.with_name(f"~LAM-{uuid4().hex}{target.suffix}")
        try:
            self.save_output_file(str(staged))
            # Windows 必須先關閉 Excel 對暫存檔的控制代碼。
            self.release_excel_objects(save_changes=False)
            self._validate_paths(file_path, output_path)
            if self._output_version(target) != expected_version:
                raise ExcelProcessError("輸出檔案在處理期間已有變更，請重新確認後執行。")
            if expected_version is not None:
                staged.replace(target)
            elif os.name == "nt":
                staged.rename(target)  # Windows rename 不會覆蓋突然出現的檔案。
            else:
                os.link(staged, target)
        finally:
            staged.unlink(missing_ok=True)

    def save_output_file(self, output_path: str) -> None:
        extension = Path(output_path).suffix.lower()
        self.workbook.SaveAs(os.path.abspath(output_path), FileFormat=SAVE_FORMATS[extension])

    def release_excel_objects(self, save_changes: bool = False) -> None:
        workbook, self.workbook = self.workbook, None
        excel, self.excel = self.excel, None
        com, self._com = self._com, None
        try:
            if workbook is not None:
                workbook.Close(SaveChanges=save_changes)
        finally:
            try:
                if excel is not None:
                    excel.Quit()
            finally:
                if com is not None:
                    com.CoUninitialize()

    def _open_excel(self, file_path: str, read_only: bool) -> None:
        import pythoncom
        import win32com.client

        pythoncom.CoInitializeEx(pythoncom.COINIT_APARTMENTTHREADED)
        self._com = pythoncom
        self.excel = win32com.client.DispatchEx("Excel.Application")
        self.excel.Visible = False
        self.excel.DisplayAlerts = False
        self.excel.AutomationSecurity = 3  # msoAutomationSecurityForceDisable
        self.excel.EnableEvents = False
        self.workbook = self.excel.Workbooks.Open(os.path.abspath(file_path), UpdateLinks=0, ReadOnly=read_only)

    def _validate_input_file(self, file_path: str) -> None:
        if not file_path or not Path(file_path).exists():
            raise ExcelProcessError("Excel 檔案不存在，請重新選擇檔案。")
        if Path(file_path).suffix.lower() not in SAVE_FORMATS:
            raise ExcelProcessError("僅支援 .xlsx、.xlsm、.xls 檔案。")

    def _validate_paths(self, file_path: str, output_path: str) -> None:
        self._validate_input_file(file_path)
        if not output_path:
            raise ExcelProcessError("請選擇輸出檔案路徑。")
        source = Path(file_path)
        target = Path(output_path)
        if source.resolve() == target.resolve() or (target.exists() and source.samefile(target)):
            raise ExcelProcessError("輸出檔案不可與原始檔案指向同一實際檔案。")
        if target.is_symlink() or (target.exists() and not target.is_file()):
            raise ExcelProcessError("請選擇一般檔案作為輸出位置。")
        output_parent = target.resolve().parent
        if not output_parent.exists():
            raise ExcelProcessError("輸出路徑的資料夾不存在。")
        if Path(output_path).suffix.lower() not in SAVE_FORMATS:
            raise ExcelProcessError("輸出檔案副檔名需為 .xlsx、.xlsm 或 .xls。")
        if source.suffix.lower() != target.suffix.lower():
            raise ExcelProcessError("輸出檔案必須沿用原始副檔名，以保留工作簿格式與巨集。")

    def _ensure_writable(self, output_path: str) -> None:
        """以暫存檔測試輸出目錄寫入權限。"""
        directory = Path(output_path).resolve().parent
        try:
            with tempfile.NamedTemporaryFile(dir=directory, delete=True):
                pass
        except OSError as exc:
            raise ExcelProcessError(f"輸出路徑無法寫入：{exc}") from exc

    def _get_worksheet(self, worksheet_name: str):
        for sheet in self.workbook.Worksheets:
            if sheet.Name == worksheet_name:
                return sheet
        raise ExcelProcessError("工作表不存在，請重新選擇工作表。")

    def _scan(self, worksheet, worksheet_name, area, headers, level_columns,
              rule_map, gender_col, metabolic_cols, metabolic_level):
        stats_args = dict(
            worksheet_name=worksheet_name,
            actual_range=format_range(replace(area, start_row=area.data_start_row)),
            scanned_rows=area.data_row_count,
        )
        if rule_map is None:
            stats = ProcessStats(**stats_args)
        else:
            stats = CustomProcessStats(**stats_args, applied_rules=sum(map(len, rule_map.values())))
            headers = {col: header for col, header in headers.items() if col in rule_map}
        if metabolic_cols:
            stats.metabolic_counts = dict.fromkeys(("符合", "不符合", "待確認"), 0)
        for index, row in enumerate(range(area.data_start_row, area.end_row + 1), 1):
            results = {level: {} for level in LEVEL_HEADERS}
            gender = worksheet.Cells(row, gender_col).Value if gender_col else None
            for col, header in headers.items():
                cell = worksheet.Cells(row, col)
                value = cell.Value
                if is_blank_value(value):
                    continue
                stats.non_empty_cells += 1
                if rule_map is None:
                    level = COLOR_TO_LEVEL.get(self.get_cell_color_index(cell))
                    stats.ignored_color_cells += level is None
                else:
                    match = evaluate_custom_level(value, gender, rule_map[col])
                    level = match.level
                    stats.numeric_conversion_failures += match.numeric_conversion_failed
                    stats.unmatched_cells += level is None
                if level:
                    results[level][header] = None
            if metabolic_cols:
                values = {name: worksheet.Cells(row, col).Value for name, col in metabolic_cols.items()}
                screening = screen_metabolic(values)
                stats.metabolic_counts[screening.status] += 1
                if screening.status == "符合":
                    results[metabolic_level]["代謝症候群"] = None
                elif screening.status == "待確認":
                    self.log(f"第 {row} 列代謝症候群待確認：{'；'.join(screening.reasons)}")
            for level, names in results.items():
                if names:
                    cell = worksheet.Cells(row, level_columns[level])
                    text = "".join(f"{name}；" for name in names)
                    # Excel 需要以單引號輸入可能被當成公式的表頭文字。
                    cell.Value = "'" + text if text.startswith(("=", "+", "-", "@", "'")) else text
                    stats.level_counts[level] += len(names)
            if index % 10 == 0 or index == area.data_row_count:
                self.update_progress(index, area.data_row_count)
        return stats


class ExcelOrganizerApp(ctk.CTk):
    """雙模式 CustomTkinter GUI 主視窗。"""

    def __init__(self) -> None:
        super().__init__()
        self.title(f"Excel 管理級數整理工具 V{APP_VERSION}")
        self.geometry("1100x820")
        self.minsize(900, 700)
        self.message_queue: queue.Queue[tuple[str, Any]] = queue.Queue()
        self.file_path_var = tk.StringVar()
        self.output_path_var = tk.StringVar()
        self.range_var = tk.StringVar(value=DEFAULT_RANGE)
        self.data_start_var = tk.StringVar(value="2")
        self.metabolic_enabled_var = tk.BooleanVar(value=False)
        self.metabolic_level_var = tk.StringVar(value="第三級")
        self.metabolic_mappings: dict[str, ColumnMapping] = {}
        self.saved_settings = GradingSettings()
        self.loading_headers_for = None
        self.worksheet_var = tk.StringVar()
        self.rules_path = default_rules_path()
        self.rules: list[CustomRule] = []
        self.worksheet_headers: dict[int, str] = {}
        self.help_window: ctk.CTkToplevel | None = None
        self.rules_overview_window: ctk.CTkToplevel | None = None
        self._build_ui()
        self._load_default_rules()
        self.after(100, self._poll_queue)

    def _build_ui(self) -> None:
        self.grid_columnconfigure(0, weight=1)
        self.grid_rowconfigure(3, weight=1)
        header = ctk.CTkFrame(self, fg_color="transparent")
        header.grid(row=0, column=0, sticky="ew", padx=24, pady=(16, 8))
        header.grid_columnconfigure(0, weight=1)
        ctk.CTkLabel(header, text="Excel 管理級數整理工具", font=ctk.CTkFont(size=24, weight="bold")).grid(row=0, column=0, sticky="w")
        ctk.CTkLabel(header, text=f"V{APP_VERSION}", font=ctk.CTkFont(size=16, weight="bold"), text_color=("#1f6aa5", "#3b8ed0")).grid(row=0, column=1, padx=12)
        ctk.CTkButton(header, text="使用說明", width=100, command=self.show_help_window).grid(row=0, column=2)

        common = ctk.CTkFrame(self, corner_radius=12)
        common.grid(row=1, column=0, sticky="ew", padx=24, pady=(0, 10))
        common.grid_columnconfigure(1, weight=1)
        ctk.CTkLabel(common, text="Excel 檔案", anchor="w").grid(row=0, column=0, padx=(18, 10), pady=(14, 6))
        ctk.CTkEntry(common, textvariable=self.file_path_var).grid(row=0, column=1, sticky="ew", pady=(14, 6))
        ctk.CTkButton(common, text="選擇檔案", width=110, command=self.select_excel_file).grid(row=0, column=2, padx=(10, 18), pady=(14, 6))
        ctk.CTkLabel(common, text="工作表", anchor="w").grid(row=1, column=0, padx=(18, 10), pady=6)
        self.sheet_combo = ctk.CTkComboBox(common, variable=self.worksheet_var, values=[], state="readonly", command=self._worksheet_changed)
        self.sheet_combo.grid(row=1, column=1, sticky="ew", pady=6)
        ctk.CTkLabel(common, text="輸出檔案", anchor="w").grid(row=2, column=0, padx=(18, 10), pady=(6, 14))
        ctk.CTkEntry(common, textvariable=self.output_path_var).grid(row=2, column=1, sticky="ew", pady=(6, 14))
        ctk.CTkButton(common, text="選擇輸出位置", width=110, command=self.select_output_file).grid(row=2, column=2, padx=(10, 18), pady=(6, 14))

        range_controls = ctk.CTkFrame(common, fg_color="transparent")
        range_controls.grid(row=3, column=0, columnspan=3, sticky="ew", padx=18)
        ctk.CTkLabel(range_controls, text="分析資料範圍").pack(side="left", padx=(0, 10))
        ctk.CTkEntry(range_controls, textvariable=self.range_var, width=170).pack(side="left", padx=(0, 18))
        ctk.CTkLabel(range_controls, text="資料起始列").pack(side="left", padx=(0, 10))
        start_row = ctk.CTkEntry(range_controls, textvariable=self.data_start_var, width=75)
        start_row.pack(side="left")
        start_row.bind("<FocusOut>", self._save_valid_settings)

        metabolic_controls = ctk.CTkFrame(common, fg_color="transparent")
        metabolic_controls.grid(row=4, column=0, columnspan=3, sticky="ew", padx=18, pady=(6, 10))
        ctk.CTkCheckBox(
            metabolic_controls, text="自動計算代謝症候群並納入分級",
            variable=self.metabolic_enabled_var, command=self._metabolic_changed,
        ).pack(side="left", padx=(0, 15))
        ctk.CTkLabel(metabolic_controls, text="符合時列入").pack(side="left", padx=(0, 5))
        self.metabolic_level_combo = ctk.CTkComboBox(
            metabolic_controls, values=LEVEL_HEADERS, variable=self.metabolic_level_var,
            state="disabled", width=100, command=self._save_valid_settings,
        )
        self.metabolic_level_combo.pack(side="left", padx=(0, 8))
        self.metabolic_mapping_button = ctk.CTkButton(
            metabolic_controls, text="欄位對應", width=88,
            state="disabled", command=self._edit_metabolic_mapping,
        )
        self.metabolic_mapping_button.pack(side="left")
        self.metabolic_mapping_summary = ctk.CTkLabel(
            common, text="", anchor="w", justify="left", wraplength=820,
        )

        self.tabs = ctk.CTkTabview(self, command=self._tab_changed)
        self.tabs.grid(row=2, column=0, sticky="ew", padx=24, pady=(0, 10))
        color_tab = self.tabs.add("依顏色分級")
        custom_tab = self.tabs.add("自訂分級")
        self._build_color_tab(color_tab)
        self._build_custom_tab(custom_tab)

        activity = ctk.CTkFrame(self, corner_radius=12)
        activity.grid(row=3, column=0, sticky="nsew", padx=24, pady=(0, 18))
        activity.grid_columnconfigure(0, weight=1)
        activity.grid_rowconfigure(3, weight=1)
        self.start_button = ctk.CTkButton(activity, text="開始依顏色分級", height=42, font=ctk.CTkFont(size=15, weight="bold"), command=self.start_processing)
        self.start_button.grid(row=0, column=0, sticky="ew", padx=18, pady=(14, 8))
        self.progress = ctk.CTkProgressBar(activity, mode="determinate")
        self.progress.grid(row=1, column=0, sticky="ew", padx=18, pady=(0, 10)); self.progress.set(0)
        ctk.CTkLabel(activity, text="執行紀錄", font=ctk.CTkFont(size=14, weight="bold")).grid(row=2, column=0, sticky="w", padx=18)
        self.log_text = ctk.CTkTextbox(activity, wrap="word", height=130)
        self.log_text.grid(row=3, column=0, sticky="nsew", padx=18, pady=(6, 14))

    def _build_color_tab(self, tab) -> None:
        tab.grid_columnconfigure(1, weight=1)
        ctk.CTkLabel(tab, text="依 Excel 原生 ColorIndex 分級（保留 V1 判斷方式）").grid(row=0, column=0, columnspan=3, sticky="w", padx=12, pady=(8, 5))

    def _build_custom_tab(self, tab) -> None:
        tab.grid_columnconfigure(0, weight=1)
        toolbar = ctk.CTkFrame(tab, fg_color="transparent")
        toolbar.grid(row=0, column=0, sticky="ew", padx=8, pady=(6, 3))
        for index, (text, command) in enumerate((("備份規則", self.save_rules_dialog), ("載入規則", self.load_rules_dialog), ("匯出 Excel", self.export_rules_excel_dialog), ("匯入 Excel", self.import_rules_excel_dialog), ("規則總覽", self.show_rules_overview))):
            ctk.CTkButton(toolbar, text=text, width=82, command=command).grid(row=0, column=index, padx=(6, 0))
        filters = ctk.CTkFrame(tab)
        filters.grid(row=1, column=0, sticky="ew", padx=8, pady=3)
        self.rule_search_var = tk.StringVar(); self.rule_gender_filter = tk.StringVar(value="全部")
        self.rule_level_filter = tk.StringVar(value="全部"); self.rule_status_filter = tk.StringVar(value="全部")
        ctk.CTkLabel(filters, text="搜尋").pack(side="left", padx=(8, 3))
        search = ctk.CTkEntry(filters, textvariable=self.rule_search_var, width=170); search.pack(side="left", padx=(0, 8))
        self.rule_search_var.trace_add("write", lambda *_: self._refresh_rules())
        for label, variable, values in (
            ("性別", self.rule_gender_filter, ["全部", "共用", "男", "女"]),
            ("分級", self.rule_level_filter, ["全部", *LEVEL_HEADERS]),
            ("狀態", self.rule_status_filter, ["全部", "正常", "警告", "錯誤"]),
        ):
            ctk.CTkLabel(filters, text=label).pack(side="left", padx=(4, 2))
            ctk.CTkComboBox(filters, variable=variable, values=values, state="readonly", width=92, command=lambda _=None: self._refresh_rules()).pack(side="left", padx=(0, 3))

        table_box = ctk.CTkFrame(tab)
        table_box.grid(row=2, column=0, sticky="ew", padx=8, pady=(0, 3)); table_box.grid_columnconfigure(0, weight=1)
        ctk.CTkLabel(table_box, text="規則列表（依實際 first match wins 順序）", font=ctk.CTkFont(weight="bold")).grid(row=0, column=0, sticky="w", padx=8, pady=4)
        columns = ("order", "column", "header", "gender", "operator", "condition", "level", "status")
        self.rules_tree = ttk.Treeview(table_box, columns=columns, show="headings", height=6, selectmode="browse")
        headings = ("順序", "欄位", "表頭", "性別", "判斷方式", "條件", "分級", "狀態")
        widths = (52, 58, 130, 62, 90, 150, 82, 170)
        for key, heading, width in zip(columns, headings, widths):
            self.rules_tree.heading(key, text=heading); self.rules_tree.column(key, width=width, minwidth=40, anchor="w")
        scrollbar = ttk.Scrollbar(table_box, orient="vertical", command=self.rules_tree.yview)
        self.rules_tree.configure(yscrollcommand=scrollbar.set)
        self.rules_tree.grid(row=1, column=0, sticky="ew", padx=(8, 0)); scrollbar.grid(row=1, column=1, sticky="ns", padx=(0, 8))
        self.rules_tree.tag_configure("warning", background="#fff3cd"); self.rules_tree.tag_configure("error", background="#f8d7da")
        self.rules_tree.bind("<Double-1>", lambda _event: self._edit_selected_rule())
        self.rules_tree.bind("<<TreeviewSelect>>", lambda _event: self._show_selected_status())
        self.rules_summary = ctk.CTkLabel(table_box, text="", anchor="w")
        self.rules_summary.grid(row=2, column=0, columnspan=2, sticky="ew", padx=8, pady=(3, 0))
        self.rule_status_detail = ctk.CTkLabel(table_box, text="", anchor="w", text_color=("gray35", "gray70"))
        self.rule_status_detail.grid(row=3, column=0, columnspan=2, sticky="ew", padx=8)
        actions = ctk.CTkFrame(table_box, fg_color="transparent"); actions.grid(row=4, column=0, columnspan=2, pady=4)
        for text, command in (("新增規則", self.add_rule), ("編輯規則", self._edit_selected_rule), ("刪除規則", self._delete_selected_rule), ("上移", lambda: self._move_selected_rule(-1)), ("下移", lambda: self._move_selected_rule(1)), ("重新整理", self._refresh_rules)):
            ctk.CTkButton(actions, text=text, width=82, height=27, command=command).pack(side="left", padx=3)

    def _current_mode(self) -> str:
        return self.tabs.get()

    def _tab_changed(self) -> None:
        self.start_button.configure(text="開始自訂分級" if self._current_mode() == "自訂分級" else "開始依顏色分級")

    def _load_default_rules(self) -> None:
        try:
            self.rules, ignored, settings, _ = load_rule_document(self.rules_path)
            self._set_settings(settings)
            self.saved_settings = settings
        except ValueError as exc:
            self.rules = []
            self.after(200, lambda error=str(exc): messagebox.showwarning("規則載入警告", f"{error}\n將以空白規則啟動。"))
        else:
            if ignored:
                self.after(200, lambda: messagebox.showinfo("舊規則相容處理", f"已忽略 {ignored} 條舊版停用規則。"))
        self._refresh_rules()

    def _refresh_rules(self) -> None:
        if not hasattr(self, "rules_tree"):
            return
        self.rules_tree.delete(*self.rules_tree.get_children())
        headers = {rule.column: rule.header or self.worksheet_headers.get(column_letter_to_index(rule.column), "") for rule in self.rules}
        available = {column_index_to_letter(index): header for index, header in self.worksheet_headers.items()} if self.worksheet_headers else None
        self.rule_statuses = collect_rule_statuses(self.rules, available)
        indexes = filter_rule_indexes(
            self.rules, self.rule_statuses, headers, self.rule_search_var.get(),
            self.rule_gender_filter.get(), self.rule_level_filter.get(),
            self.rule_status_filter.get(),
        )
        for index in indexes:
            rule = self.rules[index]; status = self.rule_statuses[index]
            values = (index + 1, rule.column, headers[rule.column] or "—", rule.gender,
                      OPERATOR_LABELS[rule.operator], format_rule_condition(rule), rule.level, status.text)
            self.rules_tree.insert("", "end", iid=str(index), values=values, tags=(status.severity,))
        warnings = sum(status.severity == "warning" for status in self.rule_statuses)
        errors = sum(status.severity == "error" for status in self.rule_statuses)
        self.rules_summary.configure(text=f"總規則 {len(self.rules)} 條｜警告 {warnings}｜錯誤 {errors}｜目前顯示 {len(indexes)}")
        self.rule_status_detail.configure(text="")
        if self.rules_overview_window is not None and self.rules_overview_window.winfo_exists():
            self._refresh_rules_overview()

    def _selected_rule_index(self) -> int | None:
        selection = self.rules_tree.selection()
        return int(selection[0]) if selection else None

    def _edit_selected_rule(self) -> None:
        index = self._selected_rule_index()
        if index is not None: self.edit_rule(index)

    def _delete_selected_rule(self) -> None:
        index = self._selected_rule_index()
        if index is not None: self.delete_rule(index)

    def _move_selected_rule(self, delta: int) -> None:
        index = self._selected_rule_index()
        if index is not None: self.move_rule(index, delta)

    def _show_selected_status(self) -> None:
        index = self._selected_rule_index()
        if index is None: return
        messages = self.rule_statuses[index].messages
        self.rule_status_detail.configure(text="完整狀態：" + ("、".join(messages) if messages else "正常"))

    def add_rule(self) -> None: self._show_rule_editor(None)
    def edit_rule(self, index: int) -> None: self._show_rule_editor(index)

    def delete_rule(self, index: int) -> None:
        if messagebox.askyesno("刪除規則", "確定刪除此規則？"):
            self.rules.pop(index); self._auto_save(); self._refresh_rules()

    def move_rule(self, index: int, delta: int) -> None:
        target = index + delta
        if 0 <= target < len(self.rules):
            self.rules[index], self.rules[target] = self.rules[target], self.rules[index]
            self._auto_save(); self._refresh_rules()

    def _column_options(self) -> list[str]:
        if self.worksheet_headers:
            return [f"{column_index_to_letter(col)} - {header or '(空白表頭)'}" for col, header in self.worksheet_headers.items()]
        return [column_index_to_letter(col) for col in range(1, 53)]

    def _show_rule_editor(self, index: int | None) -> None:
        current = self.rules[index] if index is not None else None
        window = ctk.CTkToplevel(self); window.title("編輯規則" if current else "新增規則"); window.geometry("540x535"); window.transient(self); window.grab_set()
        window.grid_columnconfigure(1, weight=1)
        column = tk.StringVar(value=(current.column if current else self._column_options()[0]))
        gender = tk.StringVar(value=current.gender if current else "共用")
        operator = tk.StringVar(value=OPERATOR_LABELS[current.operator] if current else "區間")
        level = tk.StringVar(value=current.level if current else "第一級")
        value = tk.StringVar(value="" if not current or current.value is None else str(current.value))
        minimum = tk.StringVar(value="" if not current or current.minimum is None else str(current.minimum))
        maximum = tk.StringVar(value="" if not current or current.maximum is None else str(current.maximum))
        ctk.CTkLabel(window, text="來源欄位").grid(row=0, column=0, padx=18, pady=(20, 8), sticky="w")
        ctk.CTkComboBox(window, variable=column, values=self._column_options()).grid(row=0, column=1, padx=18, pady=(20, 8), sticky="ew")
        ctk.CTkLabel(window, text="性別").grid(row=1, column=0, padx=18, pady=8, sticky="w"); ctk.CTkComboBox(window, variable=gender, values=list(VALID_GENDERS), state="readonly").grid(row=1, column=1, padx=18, pady=8, sticky="ew")
        ctk.CTkLabel(window, text="判斷方式").grid(row=2, column=0, padx=18, pady=8, sticky="w")
        condition = ctk.CTkFrame(window, fg_color="transparent"); condition.grid(row=3, column=0, columnspan=2, sticky="ew", padx=12); condition.grid_columnconfigure(1, weight=1)
        keyword_text = ["\n".join(current.keywords), "\n".join(current.exclude_keywords)] if current else ["", ""]
        boxes = []

        def render(*_):
            for index, box in enumerate(boxes):
                keyword_text[index] = box.get("1.0", "end-1c")
            boxes.clear()
            for child in condition.winfo_children():
                child.destroy()
            op = LABEL_TO_OPERATOR[operator.get()]
            if op == "range":
                ctk.CTkLabel(condition, text="下限").grid(row=0, column=0, padx=6, pady=6); ctk.CTkEntry(condition, textvariable=minimum).grid(row=0, column=1, sticky="ew", padx=6, pady=6)
                ctk.CTkLabel(condition, text="上限").grid(row=1, column=0, padx=6, pady=6); ctk.CTkEntry(condition, textvariable=maximum).grid(row=1, column=1, sticky="ew", padx=6, pady=6)
            elif op in KEYWORD_OPERATORS:
                for index, label in enumerate(("關鍵字（每行一個）", "排除關鍵字（選填）")):
                    ctk.CTkLabel(condition, text=label).grid(row=index, column=0, padx=6, pady=6)
                    box = ctk.CTkTextbox(condition, height=72)
                    box.insert("1.0", keyword_text[index])
                    box.grid(row=index, column=1, sticky="ew", padx=6, pady=6)
                    boxes.append(box)
            else:
                ctk.CTkLabel(condition, text="內容" if op == "exact" else "數值").grid(row=0, column=0, padx=6, pady=6); ctk.CTkEntry(condition, textvariable=value).grid(row=0, column=1, sticky="ew", padx=6, pady=6)
        ctk.CTkComboBox(window, variable=operator, values=list(LABEL_TO_OPERATOR), state="readonly", command=render).grid(row=2, column=1, padx=18, pady=8, sticky="ew"); render()
        ctk.CTkLabel(window, text="分級").grid(row=4, column=0, padx=18, pady=8, sticky="w"); ctk.CTkComboBox(window, variable=level, values=LEVEL_HEADERS, state="readonly").grid(row=4, column=1, padx=18, pady=8, sticky="ew")
        def save() -> None:
            try:
                column_name = column.get().split(" - ", 1)[0].strip().upper()
                op = LABEL_TO_OPERATOR[operator.get()]
                header = ""
                if current and column.get() == current.column:
                    header = current.header
                elif re.fullmatch(r"[A-Z]{1,3}", column_name):
                    header = self.worksheet_headers.get(column_letter_to_index(column_name), "")
                item = CustomRule(
                    column_name, gender.get(), op, level.get(),
                    value=value.get() if op not in ("range", *KEYWORD_OPERATORS) else None,
                    minimum=minimum.get() if op == "range" else None,
                    maximum=maximum.get() if op == "range" else None,
                    header=header, note=current.note if current else "",
                    keywords=parse_keywords(boxes[0].get("1.0", "end-1c")) if boxes else [],
                    exclude_keywords=parse_keywords(boxes[1].get("1.0", "end-1c")) if boxes else [],
                )
                item.validate()
            except (ValueError, KeyError) as exc:
                messagebox.showerror("規則錯誤", str(exc), parent=window); return
            candidate_rules = list(self.rules)
            if index is None: candidate_rules.append(item); saved_index = len(candidate_rules) - 1
            else: candidate_rules[index] = item; saved_index = index
            related = [conflict for conflict in find_rule_conflicts(candidate_rules) if saved_index in (conflict.first_index, conflict.second_index)]
            duplicate = next((conflict for conflict in related if conflict.is_duplicate), None)
            if duplicate:
                messagebox.showerror("此規則已存在", "相同欄位、性別、判斷方式、條件與分級的規則已存在，請修改目前規則。", parent=window)
                return
            override_count = sum(saved_index in pair for pair in find_override_pairs(candidate_rules))
            if related or override_count:
                details = self._format_conflict_message(candidate_rules, saved_index, related, override_count)
                if not self._ask_confirmation("偵測到規則可能重疊", details, "仍然儲存", "返回修改", window):
                    return
            self.rules = candidate_rules
            self._auto_save(); self._refresh_rules(); window.destroy()
        actions = ctk.CTkFrame(window, fg_color="transparent"); actions.grid(row=5, column=0, columnspan=2, pady=20)
        ctk.CTkButton(actions, text="儲存", command=save).pack(side="left", padx=8); ctk.CTkButton(actions, text="取消", fg_color="gray50", command=window.destroy).pack(side="left", padx=8)

    def _format_conflict_message(self, rules: list[CustomRule], saved_index: int, conflicts, override_count: int) -> str:
        current = rules[saved_index]
        header = self.worksheet_headers.get(column_letter_to_index(current.column), "") or current.column
        lines = [f"欄位：{header}", f"目前規則：{format_rule_condition(current)} → {current.level}"]
        for conflict in conflicts:
            other_index = conflict.second_index if conflict.first_index == saved_index else conflict.first_index
            other = rules[other_index]
            lines.append(f"相關規則：{format_rule_condition(other)} → {other.level}")
            if conflict.is_same_condition:
                lines.append("原因：相同條件被設定為不同分級。")
            elif conflict.kind == "possible_keyword_match":
                lines.append("提醒：關鍵字可能出現在同一份報告。")
            else:
                lines.append("原因：兩條規則存在可同時符合的值。")
        if override_count:
            lines.append(f"覆寫提醒：另有 {override_count} 條同欄位的男女專用／共用規則可能同時命中；專用規則會優先。")
        lines.append("實際分析時將依規則順序，使用第一個符合的規則。")
        return "\n".join(lines)

    def _ask_confirmation(self, title: str, message: str, confirm_text: str, cancel_text: str, parent=None) -> bool:
        """顯示具有明確動作文字的 modal 確認視窗。"""
        dialog = ctk.CTkToplevel(parent or self)
        dialog.title(title)
        dialog.geometry("620x430")
        dialog.minsize(500, 320)
        dialog.transient(parent or self)
        dialog.grid_columnconfigure(0, weight=1)
        dialog.grid_rowconfigure(0, weight=1)
        result = {"confirmed": False}
        text = ctk.CTkTextbox(dialog, wrap="word", corner_radius=8)
        text.grid(row=0, column=0, sticky="nsew", padx=18, pady=(18, 10))
        text.insert("end", message)
        text.configure(state="disabled")
        actions = ctk.CTkFrame(dialog, fg_color="transparent")
        actions.grid(row=1, column=0, pady=(4, 18))

        def close(confirmed: bool = False) -> None:
            result["confirmed"] = confirmed
            dialog.grab_release()
            dialog.destroy()

        ctk.CTkButton(actions, text=confirm_text, command=lambda: close(True)).pack(side="left", padx=8)
        ctk.CTkButton(actions, text=cancel_text, fg_color="gray50", command=close).pack(side="left", padx=8)
        dialog.protocol("WM_DELETE_WINDOW", close)
        dialog.grab_set()
        dialog.wait_window()
        if parent is not None and parent.winfo_exists():
            parent.grab_set()
        return result["confirmed"]

    def _get_settings(self) -> GradingSettings:
        return GradingSettings(
            parse_start_row(self.data_start_var.get()),
            self.metabolic_enabled_var.get(),
            self.metabolic_level_var.get(),
            dict(self.metabolic_mappings),
        )

    def _set_settings(self, settings: GradingSettings) -> None:
        self.data_start_var.set(str(settings.data_start_row))
        self.metabolic_enabled_var.set(settings.metabolic_enabled)
        self.metabolic_level_var.set(settings.metabolic_level)
        self.metabolic_mappings = dict(settings.metabolic_columns)
        self._refresh_metabolic_controls()

    def _save_valid_settings(self, _event=None) -> None:
        try:
            settings = self._get_settings()
        except ValueError:
            return
        if settings != self.saved_settings:
            self._auto_save()

    def _metabolic_changed(self) -> None:
        self._refresh_metabolic_controls()
        self._save_valid_settings()

    def _refresh_metabolic_controls(self) -> None:
        enabled = self.metabolic_enabled_var.get()
        self.metabolic_level_combo.configure(state="readonly" if enabled else "disabled")
        self.metabolic_mapping_button.configure(state="normal" if enabled and self.worksheet_headers else "disabled")
        if not enabled:
            self.metabolic_mapping_summary.grid_remove()
            return
        headers = self.worksheet_headers
        details = []
        for name in METABOLIC_FIELDS:
            stored = self.metabolic_mappings.get(name)
            candidates = field_candidates(name, headers)
            if stored and headers.get(column_letter_to_index(stored.column)) == stored.header and field_is_compatible(name, stored.header):
                details.append(f"{name} {stored.column} 欄「{stored.header}」")
            elif not stored and len(candidates) == 1:
                col = candidates[0]
                details.append(f"{name} {column_index_to_letter(col)} 欄「{headers[col]}」")
            else:
                details.append(f"{name} 待確認")
        self.metabolic_mapping_summary.configure(text="　".join(details))
        self.metabolic_mapping_summary.grid(row=5, column=0, columnspan=3, sticky="ew", padx=18, pady=(0, 8))

    def _edit_metabolic_mapping(self) -> None:
        headers = {col: name for col, name in self.worksheet_headers.items() if name and name not in NON_SOURCE_HEADERS}
        labels = {f"{column_index_to_letter(col)} 欄 — {name}": col for col, name in headers.items()}
        automatic = "依表頭自動辨識"
        dialog = ctk.CTkToplevel(self)
        dialog.title("代謝症候群欄位對應")
        dialog.geometry("620x435")
        dialog.transient(self)
        dialog.grab_set()
        dialog.grid_columnconfigure(1, weight=1)
        ctk.CTkLabel(
            dialog, text="請確認欄位含義及單位。腰圍使用 cm、血壓使用 mmHg、血液檢查使用 mg/dL。",
            wraplength=570, justify="left",
        ).grid(row=0, column=0, columnspan=2, sticky="w", padx=14, pady=12)
        variables = {}
        for row, name in enumerate(METABOLIC_FIELDS, 1):
            allowed = {label: col for label, col in labels.items() if field_is_compatible(name, headers[col])}
            mapping = self.metabolic_mappings.get(name)
            choices = field_candidates(name, headers)
            suggested = f"（{column_index_to_letter(choices[0])} 欄 — {headers[choices[0]]}）" if len(choices) == 1 else "（待確認）"
            options = [automatic + suggested, *allowed]
            value = f"{mapping.column} 欄 — {mapping.header}" if mapping else options[0]
            if mapping and value not in allowed:
                value += "（與目前表頭不同）"
                options.append(value)
            variable = tk.StringVar(value=value)
            variables[name] = variable
            ctk.CTkLabel(dialog, text=name).grid(row=row, column=0, sticky="w", padx=14, pady=4)
            ctk.CTkComboBox(dialog, variable=variable, values=options, state="readonly").grid(row=row, column=1, sticky="ew", padx=14, pady=4)

        def apply():
            selected = {}
            for name, variable in variables.items():
                option = variable.get()
                col = labels.get(option)
                if col and field_is_compatible(name, headers[col]):
                    selected[name] = ColumnMapping(column_index_to_letter(col), headers[col])
                elif not option.startswith(automatic):
                    messagebox.showerror("欄位對應", f"請重新選擇「{name}」欄位。", parent=dialog)
                    return
                else:
                    candidates = field_candidates(name, headers)
                    if len(candidates) == 1:
                        col = candidates[0]
                        selected[name] = ColumnMapping(column_index_to_letter(col), headers[col])
            try:
                settings = replace(self._get_settings(), metabolic_columns=selected)
                GradingSettings.from_dict(settings.to_dict())
                save_rules(self.rules_path, self.rules, settings)
            except (ValueError, OSError) as exc:
                messagebox.showerror("無法儲存設定", str(exc), parent=dialog)
                return
            self._set_settings(settings)
            self.saved_settings = settings
            dialog.destroy()

        ctk.CTkButton(dialog, text="確認對應", command=apply).grid(row=8, column=1, sticky="e", padx=14, pady=12)

    def _settings_for_export(self) -> GradingSettings:
        settings = self._get_settings()
        if not settings.metabolic_enabled:
            return settings
        mappings = dict(settings.metabolic_columns)
        used = {mapping.column for mapping in mappings.values()}
        for name in METABOLIC_FIELDS:
            candidates = field_candidates(name, self.worksheet_headers)
            if name not in mappings and len(candidates) == 1:
                col = candidates[0]
                letter = column_index_to_letter(col)
                if letter not in used:
                    mappings[name] = ColumnMapping(letter, self.worksheet_headers[col])
                    used.add(letter)
        return replace(settings, metabolic_columns=mappings)

    def _auto_save(self) -> None:
        try:
            settings = self._get_settings()
            save_rules(self.rules_path, self.rules, settings)
            self.saved_settings = settings
        except (ValueError, OSError) as exc:
            self._append_log(f"[WARNING] 自動儲存規則失敗：{exc}")

    def save_rules_dialog(self) -> None:
        path = filedialog.asksaveasfilename(title="儲存規則", defaultextension=".json", filetypes=[("JSON", "*.json")], initialfile="custom_rules.json")
        if path:
            try:
                save_rules(path, self.rules, self._settings_for_export())
                self._append_log(f"[OK] 規則已儲存：{path}")
            except (ValueError, OSError) as exc:
                self.show_error_message(str(exc))

    def _apply_rule_import(self, rules, settings) -> None:
        previous_rules = self.rules
        previous_settings = (self.data_start_var.get(), self.metabolic_enabled_var.get(),
                             self.metabolic_level_var.get(), self.metabolic_mappings)
        try:
            self.rules = rules
            self._set_settings(settings)
            self._refresh_rules()
            save_rules(self.rules_path, rules, settings)
        except Exception:
            self.rules = previous_rules
            start, enabled, level, self.metabolic_mappings = previous_settings
            self.data_start_var.set(start)
            self.metabolic_enabled_var.set(enabled)
            self.metabolic_level_var.set(level)
            self._refresh_metabolic_controls()
            self._refresh_rules()
            raise
        self.saved_settings = settings

    def _describe_settings_import(self, settings):
        try:
            previous = self._get_settings().describe()
        except ValueError:
            previous = f"資料起始列目前無效（{self.data_start_var.get()}）。"
        return f"目前設定\n{previous}\n\n匯入後設定\n{settings.describe()}"

    def load_rules_dialog(self) -> None:
        path = filedialog.askopenfilename(title="載入規則", filetypes=[("JSON", "*.json")])
        if not path:
            return
        try:
            rules, ignored, settings, legacy = load_rule_document(path)
            message = f"將以 JSON 中的 {len(rules)} 條規則取代目前規則。"
            if legacy:
                message += "\n舊版規則檔將採用相容預設值。"
            if ignored:
                message += f"\n已忽略 {ignored} 條舊版停用規則。"
            message += "\n\n" + self._describe_settings_import(settings)
            if not self._ask_confirmation("載入 JSON 規則及設定", message, "確認取代", "取消"):
                return
            self._apply_rule_import(rules, settings)
        except Exception as exc:
            self.show_error_message(f"規則載入失敗：{exc}")
            return
        self._append_log(f"[OK] 已載入 {len(self.rules)} 條規則及設定。")

    def export_rules_excel_dialog(self) -> None:
        """匯出正式規則順序，而不是目前列表的篩選結果。"""
        template = not self.rules
        if template and not messagebox.askyesno("匯出 Excel 範本", "目前沒有規則，是否產生空白規則範本？"):
            return
        filename = "自訂分級規則範本.xlsx" if template else f"自訂分級規則_{datetime.now():%Y%m%d_%H%M%S}.xlsx"
        path = filedialog.asksaveasfilename(title="匯出規則 Excel", initialfile=filename, defaultextension=".xlsx", filetypes=[("Excel 活頁簿", "*.xlsx")])
        if not path: return
        try:
            selected = self.file_path_var.get()
            if selected and Path(selected).exists() and Path(path).exists() and Path(selected).samefile(path):
                raise RuleExcelError("規則 Excel 不可覆蓋所選的原始工作簿。")
            export_rules_to_excel(path, self.rules, settings=self._settings_for_export())
        except (RuleExcelError, ValueError, OSError) as exc:
            self.show_error_message(str(exc)); return
        self._append_log(f"[OK] 規則 Excel 已匯出：{path}")
        messagebox.showinfo("匯出完成", "空白規則範本已建立。" if template else f"已匯出 {len(self.rules)} 條規則。")

    def import_rules_excel_dialog(self) -> None:
        path = filedialog.askopenfilename(title="匯入規則 Excel", filetypes=[("Excel 活頁簿", "*.xlsx")])
        if not path: return
        try: result = parse_rules_excel(path)
        except (RuleExcelError, OSError) as exc: self.show_error_message(str(exc)); return
        # 表頭僅供人工核對；與目前資料檔不一致時仍可匯入。
        for row in result.rows:
            if row.rule and row.rule.header and self.worksheet_headers:
                actual = self.worksheet_headers.get(column_letter_to_index(row.rule.column), "")
                if actual != row.rule.header:
                    row.warnings.append("規則表頭與目前資料 Excel 的實際表頭不同")
        self.show_import_preview(result)

    def show_import_preview(self, result) -> None:
        window = ctk.CTkToplevel(self); window.title("規則匯入預覽"); window.geometry("1050x620"); window.minsize(850, 480); window.transient(self)
        window.grid_columnconfigure(0, weight=1); window.grid_rowconfigure(1, weight=1)
        normal = sum(row.severity == "normal" for row in result.rows); warnings = sum(row.severity == "warning" for row in result.rows); errors = sum(row.severity == "error" for row in result.rows)
        summary = f"共讀取 {len(result.rows)} 條規則　正常：{normal}　警告：{warnings}　錯誤：{errors}"
        if result.ignored_legacy_disabled: summary += f"\n已忽略 {result.ignored_legacy_disabled} 條舊版停用規則。"
        if result.global_warnings: summary += "\n" + "；".join(result.global_warnings)
        summary += "\n匯入後設定\n" + result.settings.describe()
        ctk.CTkLabel(window, text=summary, anchor="w", justify="left", font=ctk.CTkFont(weight="bold")).grid(row=0, column=0, sticky="ew", padx=14, pady=12)
        columns = ("row", "order", "column", "header", "gender", "operator", "condition", "level", "status", "detail")
        tree = ttk.Treeview(window, columns=columns, show="headings")
        headings = ("Excel列號", "順序", "欄位", "表頭", "性別", "判斷方式", "條件", "分級", "狀態", "問題說明")
        widths = (75, 55, 55, 100, 55, 85, 120, 70, 55, 280)
        for key, heading, width in zip(columns, headings, widths): tree.heading(key, text=heading); tree.column(key, width=width, anchor="w")
        tree.tag_configure("warning", background="#fff3cd"); tree.tag_configure("error", background="#f8d7da")
        for row in result.rows:
            rule = row.rule; detail = "；".join(row.errors + row.warnings)
            values = (f"第 {row.excel_row} 列", row.order or "", rule.column if rule else "", rule.header if rule else "", rule.gender if rule else "", OPERATOR_LABELS.get(rule.operator, rule.operator) if rule else "", format_rule_condition(rule) if rule and not row.errors else "", rule.level if rule else "", {"normal":"正常", "warning":"警告", "error":"錯誤"}[row.severity], detail)
            tree.insert("", "end", values=values, tags=(row.severity,))
        tree.grid(row=1, column=0, sticky="nsew", padx=14); scrollbar = ttk.Scrollbar(window, command=tree.yview); scrollbar.grid(row=1, column=1, sticky="ns", padx=(0, 14)); tree.configure(yscrollcommand=scrollbar.set)
        actions = ctk.CTkFrame(window, fg_color="transparent"); actions.grid(row=2, column=0, columnspan=2, pady=14)
        ctk.CTkButton(actions, text="關閉並修改 Excel" if result.has_errors else "取消", fg_color="gray50", command=window.destroy).pack(side="left", padx=6)
        if not result.has_errors:
            ctk.CTkButton(actions, text="取代目前全部規則", command=lambda: self._confirm_excel_import(window, result, "replace")).pack(side="left", padx=6)
            ctk.CTkButton(actions, text="合併到目前規則", command=lambda: self._confirm_excel_import(window, result, "merge")).pack(side="left", padx=6)
        window.grab_set()

    def _confirm_excel_import(self, preview, result, mode: str) -> None:
        if result.has_errors:
            return
        imported = result.rules
        if mode == "replace":
            next_rules = imported
            message = "這將以 Excel 中的規則取代目前所有自訂分級規則。"
            action = "確定取代"
        else:
            next_rules = [*self.rules, *imported]
            statuses = collect_rule_statuses(deepcopy(next_rules))
            warning_count = sum(status.severity == "warning" for status in statuses)
            message = f"合併後共有 {len(next_rules)} 條規則，重新檢查發現 {warning_count} 條警告規則。"
            action = "確定合併"
        message += "\n\n" + self._describe_settings_import(result.settings)
        if not self._ask_confirmation("匯入規則及設定", message, action, "取消", preview):
            return
        try:
            self._apply_rule_import(next_rules, result.settings)
        except Exception as exc:
            self.show_error_message(f"規則匯入失敗，已恢復匯入前的規則及設定：{exc}")
            return
        preview.destroy()
        warning_count = sum(bool(row.warnings) for row in result.rows)
        self._append_log(f"[OK] 成功匯入 {len(imported)} 條規則，目前共 {len(self.rules)} 條。")
        messagebox.showinfo("規則匯入完成", f"成功匯入：{len(imported)} 條\n警告：{warning_count} 條\n目前規則總數：{len(self.rules)} 條")

    def show_rules_overview(self) -> None:
        if self.rules_overview_window is not None and self.rules_overview_window.winfo_exists():
            self.rules_overview_window.deiconify(); self.rules_overview_window.lift(); self.rules_overview_window.focus_force(); return
        window = ctk.CTkToplevel(self); self.rules_overview_window = window
        window.title("自訂分級－規則總覽"); window.geometry("1050x650"); window.minsize(820, 480); window.transient(self)
        window.grid_columnconfigure(0, weight=1); window.grid_rowconfigure(2, weight=1)
        controls = ctk.CTkFrame(window); controls.grid(row=0, column=0, sticky="ew", padx=14, pady=(14, 5))
        self.overview_search_var = tk.StringVar(); self.overview_gender_var = tk.StringVar(value="全部")
        self.overview_level_var = tk.StringVar(value="全部"); self.overview_status_var = tk.StringVar(value="全部")
        ctk.CTkLabel(controls, text="搜尋").pack(side="left", padx=(8, 3))
        ctk.CTkEntry(controls, textvariable=self.overview_search_var, width=200).pack(side="left", padx=(0, 10))
        for label, variable, values in (("性別", self.overview_gender_var, ["全部", "共用", "男", "女"]), ("分級", self.overview_level_var, ["全部", *LEVEL_HEADERS]), ("狀態", self.overview_status_var, ["全部", "正常", "警告", "錯誤"])):
            ctk.CTkLabel(controls, text=label).pack(side="left", padx=(5, 2))
            ctk.CTkComboBox(controls, variable=variable, values=values, state="readonly", width=105, command=lambda _=None: self._refresh_rules_overview()).pack(side="left", padx=(0, 5))
        self.overview_search_var.trace_add("write", lambda *_: self._refresh_rules_overview())
        self.overview_summary = ctk.CTkLabel(window, text="", anchor="w"); self.overview_summary.grid(row=1, column=0, sticky="ew", padx=18, pady=(2, 5))
        table = ctk.CTkFrame(window); table.grid(row=2, column=0, sticky="nsew", padx=14, pady=(0, 8)); table.grid_columnconfigure(0, weight=1); table.grid_rowconfigure(0, weight=1)
        columns = ("order", "column", "header", "gender", "operator", "condition", "level", "status")
        self.overview_tree = ttk.Treeview(table, columns=columns, show="headings", selectmode="browse")
        for key, heading, width in zip(columns, ("順序", "欄位", "表頭", "性別", "判斷方式", "條件", "分級", "狀態"), (55, 60, 190, 70, 100, 170, 90, 170)):
            self.overview_tree.heading(key, text=heading); self.overview_tree.column(key, width=width, minwidth=45, anchor="w", stretch=key in {"header", "condition", "status"})
        self.overview_tree.tag_configure("warning", background="#fff3cd"); self.overview_tree.tag_configure("error", background="#f8d7da")
        yscroll = ttk.Scrollbar(table, orient="vertical", command=self.overview_tree.yview); xscroll = ttk.Scrollbar(table, orient="horizontal", command=self.overview_tree.xview)
        self.overview_tree.configure(yscrollcommand=yscroll.set, xscrollcommand=xscroll.set)
        self.overview_tree.grid(row=0, column=0, sticky="nsew"); yscroll.grid(row=0, column=1, sticky="ns"); xscroll.grid(row=1, column=0, sticky="ew")
        ctk.CTkButton(window, text="關閉", command=self.close_rules_overview).grid(row=3, column=0, pady=(0, 14))
        window.protocol("WM_DELETE_WINDOW", self.close_rules_overview)
        self._refresh_rules_overview(); window.lift(); window.focus_force()

    def _refresh_rules_overview(self) -> None:
        if self.rules_overview_window is None or not self.rules_overview_window.winfo_exists(): return
        available = {column_index_to_letter(index): header for index, header in self.worksheet_headers.items()} if self.worksheet_headers else None
        statuses = collect_rule_statuses(self.rules, available)
        headers = {rule.column: rule.header or self.worksheet_headers.get(column_letter_to_index(rule.column), "") for rule in self.rules}
        needle = self.overview_search_var.get().strip().casefold(); compact = needle.replace(" ", "")
        indexes = filter_rule_indexes(self.rules, statuses, headers, "", self.overview_gender_var.get(), self.overview_level_var.get(), self.overview_status_var.get())
        if needle:
            indexes = [index for index in indexes if needle in " ".join((self.rules[index].column, headers[self.rules[index].column], self.rules[index].gender, OPERATOR_LABELS[self.rules[index].operator], format_rule_condition(self.rules[index]), self.rules[index].level, statuses[index].text, *statuses[index].messages)).casefold() or compact in format_rule_condition(self.rules[index]).replace(" ", "").casefold()]
        self.overview_tree.delete(*self.overview_tree.get_children())
        for index in indexes:
            rule = self.rules[index]; status = statuses[index]
            self.overview_tree.insert("", "end", values=(index + 1, rule.column, headers[rule.column] or "—", rule.gender, OPERATOR_LABELS[rule.operator], format_rule_condition(rule), rule.level, status.text), tags=(status.severity,))
        warning_count = sum(status.severity == "warning" for status in statuses); error_count = sum(status.severity == "error" for status in statuses)
        self.overview_summary.configure(text=f"總規則 {len(self.rules)} 條｜目前顯示 {len(indexes)} 條｜警告 {warning_count}｜錯誤 {error_count}")

    def close_rules_overview(self) -> None:
        if self.rules_overview_window is not None:
            self.rules_overview_window.destroy(); self.rules_overview_window = None

    def show_help_window(self) -> None:
        if self.help_window is not None and self.help_window.winfo_exists(): self.help_window.lift(); return
        sections = CUSTOM_HELP_SECTIONS if self._current_mode() == "自訂分級" else HELP_SECTIONS
        self.help_window = ctk.CTkToplevel(self); self.help_window.title(f"{self._current_mode()}－使用說明"); self.help_window.geometry("720x620"); self.help_window.transient(self)
        self.help_window.protocol("WM_DELETE_WINDOW", self.close_help_window); self.help_window.columnconfigure(0, weight=1); self.help_window.rowconfigure(0, weight=1)
        text = ctk.CTkTextbox(self.help_window, wrap="word"); text.grid(row=0, column=0, sticky="nsew", padx=16, pady=(16, 8))
        for heading, body in sections: text.insert("end", f"【{heading}】\n{body}\n\n")
        text.configure(state="disabled"); ctk.CTkButton(self.help_window, text="關閉", command=self.close_help_window).grid(row=1, column=0, pady=(4, 14)); self.help_window.grab_set()

    def close_help_window(self) -> None:
        if self.help_window is not None:
            try: self.help_window.grab_release()
            except (tk.TclError, RuntimeError): pass
            self.help_window.destroy(); self.help_window = None

    def select_excel_file(self) -> None:
        path = filedialog.askopenfilename(title="選擇 Excel 檔案", filetypes=[("Excel files", "*.xlsx *.xlsm *.xls")])
        if not path: return
        self.file_path_var.set(path)
        self.output_path_var.set(default_output_path(path))
        self.worksheet_var.set("")
        self.sheet_combo.configure(values=[])
        self._worksheet_changed()
        self._append_log("[INFO] 正在載入工作表名稱...")
        threading.Thread(target=self.load_worksheet_names, args=(path,), daemon=True).start()

    def load_worksheet_names(self, path: str) -> None:
        try: self.message_queue.put(("sheets", (path, ExcelProcessor().load_worksheet_names(path))))
        except Exception as exc: self.message_queue.put(("error", str(exc)))

    def _worksheet_changed(self, _name: str | None = None) -> None:
        key = (self.file_path_var.get(), self.worksheet_var.get())
        self.worksheet_headers = {}
        self._refresh_rules()
        self._refresh_metabolic_controls()
        self.loading_headers_for = key
        if all(key):
            threading.Thread(target=self._load_headers_worker, args=key, daemon=True).start()

    def _load_headers_worker(self, path, name) -> None:
        try:
            headers = ExcelProcessor().load_worksheet_info(path, name)
            self.message_queue.put(("headers", ((path, name), headers)))
        except Exception as exc:
            self.message_queue.put(("header_error", ((path, name), str(exc))))

    def select_output_file(self) -> None:
        initial = self.output_path_var.get() or (default_output_path(self.file_path_var.get()) if self.file_path_var.get() else "整理完成.xlsx")
        path = filedialog.asksaveasfilename(title="選擇輸出檔案", initialfile=Path(initial).name, initialdir=str(Path(initial).parent), defaultextension=Path(initial).suffix or ".xlsx", filetypes=[("Excel files", "*.xlsx *.xlsm *.xls")])
        if path: self.output_path_var.set(path)

    def start_processing(self) -> None:
        mode = self._current_mode()
        if mode == "自訂分級":
            conflicts = find_rule_conflicts(self.rules)
            if conflicts and not self._ask_confirmation(
                "規則重疊確認",
                f"目前共有 {len(conflicts)} 組重疊或可能同時命中的規則。\n\n"
                "繼續分析時將依規則排列順序，使用第一個符合的規則。\n\n"
                "請確認是否繼續分析。",
                "繼續分析",
                "取消",
            ):
                return
        path = self.file_path_var.get()
        name = self.worksheet_var.get()
        range_text = self.range_var.get()
        output = self.output_path_var.get()
        try:
            settings = self._get_settings()
            validate_range(range_text, settings.data_start_row)
            ExcelProcessor()._validate_paths(path, output)
            if not name:
                raise ExcelProcessError("請選擇工作表。")
        except (ValueError, OSError, ExcelProcessError) as exc:
            self.show_error_message(str(exc))
            return
        self.start_button.configure(state="disabled")
        self.progress.set(0)
        self._append_log(f"[INFO] 開始{mode}...")
        args = (mode, path, name, range_text, output, deepcopy(self.rules), settings)
        threading.Thread(target=self._worker_process, args=args, daemon=True).start()

    def _request_from_worker(self, kind, *args):
        response = queue.Queue(maxsize=1)
        self.message_queue.put((kind, (args, response)))
        return response.get()

    def _select_column_dialog(self, title, detail, candidates):
        dialog = ctk.CTkToplevel(self)
        dialog.title(title)
        dialog.geometry("600x315")
        dialog.transient(self)
        dialog.grab_set()
        dialog.grid_columnconfigure(0, weight=1)
        dialog.grid_rowconfigure(0, weight=1)
        text = ctk.CTkTextbox(dialog, wrap="word", height=110)
        text.grid(row=0, column=0, sticky="nsew", padx=16, pady=12)
        text.insert("1.0", detail + "\n\n若列出的欄位皆不合適，請取消並修正工作表或欄位設定。")
        text.configure(state="disabled")
        options = {label: col for col, label in candidates.items()}
        selection = tk.StringVar(value=next(iter(options)) if len(options) == 1 else "請選擇欄位")
        ctk.CTkComboBox(dialog, variable=selection, values=list(options), state="readonly").grid(row=1, column=0, sticky="ew", padx=16)
        result = None

        def accept():
            nonlocal result
            result = options.get(selection.get())
            if result is not None:
                dialog.destroy()

        actions = ctk.CTkFrame(dialog, fg_color="transparent")
        actions.grid(row=2, column=0, pady=12)
        ctk.CTkButton(actions, text="確認欄位", command=accept).pack(side="left", padx=6)
        ctk.CTkButton(actions, text="取消", command=dialog.destroy).pack(side="left", padx=6)
        self.wait_window(dialog)
        return result

    def _worker_process(self, mode, file_path, worksheet_name, range_text, output_path, rules, settings):
        processor = ExcelProcessor(
            lambda value, maximum: self.message_queue.put(("progress", (value, maximum))),
            lambda message: self.message_queue.put(("log", message)),
        )
        options = {
            "choose": lambda *args: self._request_from_worker("choose_column", *args),
            "confirm": lambda *args: self._request_from_worker("confirm_output", *args),
        }
        try:
            if mode == "自訂分級":
                stats = processor.process_custom_data(file_path, worksheet_name, range_text, output_path, rules, settings, **options)
            else:
                stats = processor.process_excel_data(file_path, worksheet_name, range_text, output_path, settings, **options)
            self.message_queue.put(("done", (mode, stats)))
        except Exception as exc:
            self.message_queue.put(("process_error", str(exc)))

    def _poll_queue(self) -> None:
        while not self.message_queue.empty():
            kind, payload = self.message_queue.get()
            if kind == "sheets":
                path, sheets = payload
                if path != self.file_path_var.get():
                    continue
                self.sheet_combo.configure(values=sheets)
                if sheets:
                    self.worksheet_var.set(sheets[0])
                    self._worksheet_changed(sheets[0])
                self._append_log("[OK] 工作表名稱載入完成。")
            elif kind in {"headers", "header_error"}:
                key, value = payload
                if key != self.loading_headers_for or key != (self.file_path_var.get(), self.worksheet_var.get()):
                    continue
                if kind == "header_error":
                    self.show_error_message(value)
                else:
                    self.worksheet_headers = value
                    self._refresh_rules()
                    self._refresh_metabolic_controls()
                    self._append_log("[OK] 第一列表頭載入完成。")
            elif kind in {"choose_column", "confirm_output"}:
                args, response = payload
                answer = None
                try:
                    answer = self._select_column_dialog(*args) if kind == "choose_column" else messagebox.askyesno(*args, parent=self)
                finally:
                    response.put(answer)
            elif kind == "progress":
                value, maximum = payload; self.progress.set(value / maximum if maximum else 0)
            elif kind == "log": self._append_log("[INFO] " + payload)
            elif kind == "done":
                mode, stats = payload; self.start_button.configure(state="normal"); self.progress.set(1); message = stats.to_message(); self._append_log(f"[OK] {mode}完成！\n{message}"); messagebox.showinfo("完成", f"{mode}完成！\n\n{message}")
            elif kind == "process_error": self.start_button.configure(state="normal"); self.show_error_message(payload)
            elif kind == "error": self.show_error_message(payload)
        self.after(100, self._poll_queue)

    def _append_log(self, message: str) -> None:
        self.log_text.insert("end", message + "\n"); self.log_text.see("end")

    def show_error_message(self, message: str) -> None:
        self._append_log("[ERROR] " + message); messagebox.showerror("錯誤", message)

def main() -> None:
    """程式進入點。"""
    app = ExcelOrganizerApp()
    app.mainloop()


if __name__ == "__main__":
    main()
