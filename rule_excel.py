"""自訂規則 Excel 交換格式；不依賴 Tkinter 或 Excel COM。"""
from __future__ import annotations
from dataclasses import dataclass, field, replace
from pathlib import Path
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation
from config_manager import GradingSettings, validate_rule_links
from metabolic_engine import METABOLIC_FIELDS
from rule_models import (
    DECISION_LABELS, FALLBACKS, KEYWORD_OPERATORS, LABEL_TO_OPERATOR, OPERATOR_LABELS,
    CustomRule, Prerequisite, parse_keywords,
)
from rule_view import STATUS_COLORS, collect_rule_statuses

RULE_SHEET = "規則"
PREREQUISITE_HEADERS = ("前置欄位", "前置表頭", "前置判斷方式", "前置下限", "前置上限", "前置判斷值", "前置排除關鍵字")
HEADERS = ("順序", "欄位", "表頭", "性別", "判斷方式", "下限", "上限", "判斷值", "分級", "備註",
           "檢查結果", "排除關鍵字", "檢查項目識別", *PREREQUISITE_HEADERS)
SETTINGS_SHEET = "設定"
ITEM_SHEET = "檢查項目"
ITEM_HEADERS = ("檢查項目識別", "來源欄位", "來源表頭", "輸出名稱", "判定方式", "未命中處理")
SETTING_KEYS = {
    "資料起始列": "data_start_row", "是否啟用代謝症候群": "metabolic_enabled",
    "代謝症候群分級": "metabolic_level", "共用未命中處理方式": "default_fallback",
    "輸出待人工確認工作表": "review_sheet",
}
REQUIRED_HEADERS = HEADERS[:9]
class RuleExcelError(ValueError): pass

@dataclass
class ImportRow:
    excel_row: int
    order: int | None = None
    rule: CustomRule | None = None
    errors: list[str] = field(default_factory=list)
    warnings: list[str] = field(default_factory=list)
    notices: list[str] = field(default_factory=list)
    @property
    def severity(self):
        if self.errors:
            return "error"
        if self.warnings:
            return "warning"
        return "info" if self.notices else "normal"

@dataclass
class ImportResult:
    rows: list[ImportRow]
    global_warnings: list[str] = field(default_factory=list)
    ignored_legacy_disabled: int = 0
    settings: GradingSettings = field(default_factory=GradingSettings)
    @property
    def rules(self): return [r.rule for r in sorted(self.rows, key=lambda x: x.order or 0) if r.rule and not r.errors]
    @property
    def has_errors(self): return any(r.errors for r in self.rows)

def _text(value): return "" if value is None else str(value).strip()
def _legacy_enabled(value):
    if isinstance(value, bool): return value
    value = _text(value).casefold()
    if value in {"是", "true", "1"}: return True
    if value in {"否", "false", "0"}: return False
    raise ValueError("舊版啟用欄只允許是／否、TRUE／FALSE 或 1／0。")
def _number(value, label):
    try:
        if value is None or isinstance(value, bool) or not _text(value): raise ValueError
        return float(_text(value))
    except (TypeError, ValueError) as exc: raise ValueError(f"{label}必須是數字。") from exc

def validate_rule_excel_headers(values):
    mapping = {}
    for index, value in enumerate(values):
        header = _text(value)
        if header in mapping:
            raise RuleExcelError(f"規則工作表欄名重複：{header}")
        if header:
            mapping[header] = index
    missing = [h for h in REQUIRED_HEADERS if h not in mapping]
    if missing: raise RuleExcelError("Excel 規則檔格式不正確，缺少欄位：\n" + "\n".join(missing))
    return mapping

def parse_excel_rule(values, mapping, excel_row):
    get = lambda name: values[mapping[name]] if name in mapping and mapping[name] < len(values) else None
    row = ImportRow(excel_row)
    try:
        raw_order = get("順序"); row.order = int(raw_order)
        if isinstance(raw_order, bool) or row.order <= 0 or float(raw_order) != row.order: raise ValueError
    except (TypeError, ValueError, OverflowError): row.errors.append("順序必須為正整數。")
    column, gender, label, level = _text(get("欄位")).upper(), _text(get("性別")), _text(get("判斷方式")), _text(get("分級"))
    operator = LABEL_TO_OPERATOR.get(label, label); minimum = maximum = value = None
    if operator == "range":
        try: minimum = _number(get("下限"), "區間下限")
        except ValueError as exc: row.errors.append(str(exc))
        try: maximum = _number(get("上限"), "區間上限")
        except ValueError as exc: row.errors.append(str(exc))
        if minimum is not None and maximum is not None and minimum > maximum: row.errors.append("區間下限不可大於上限。")
        if _text(get("判斷值")): row.errors.append("區間規則的判斷值應為空白。")
    elif operator in {">", ">=", "<", "<="}:
        try: value = _number(get("判斷值"), "比較數值")
        except ValueError as exc: row.errors.append(str(exc))
        if _text(get("下限")) or _text(get("上限")): row.errors.append("數值比較規則的下限與上限應為空白。")
    elif operator == "exact":
        value = _text(get("判斷值"))
        if not value: row.errors.append("完全相符的內容不可空白。")
        if _text(get("下限")) or _text(get("上限")): row.errors.append("完全相符規則的下限與上限應為空白。")
    rule = CustomRule(column, gender, operator, level, value, minimum, maximum,
                      _text(get("表頭")), _text(get("備註")), item_id=_text(get("檢查項目識別")))
    try:
        rule.prerequisite = _parse_prerequisite([get(header) for header in PREREQUISITE_HEADERS])
    except ValueError as exc:
        row.errors.append(f"前置條件：{exc}")
    try:
        if operator in KEYWORD_OPERATORS:
            rule.keywords = parse_keywords(get("判斷值"))
            rule.exclude_keywords = parse_keywords(get("排除關鍵字"))
            if _text(get("下限")) or _text(get("上限")):
                row.errors.append("關鍵字規則的下限與上限應為空白。")
        elif _text(get("排除關鍵字")):
            row.errors.append("排除關鍵字僅適用於關鍵字規則。")
        rule.validate()
    except ValueError as exc:
        if str(exc) not in row.errors: row.errors.append(str(exc))
    if not rule.header: row.notices.append("依欄位字母定位，未保存表頭")
    row.rule = rule
    return row

def _parse_prerequisite(values):
    if not any(_text(value) for value in values):
        return None
    column, header, label, minimum, maximum, value, excluded = values
    label = _text(label)
    operator = LABEL_TO_OPERATOR.get(label, label)
    if operator == "range" and _text(value):
        raise ValueError("區間的判斷值應為空白。")
    if operator != "range" and (_text(minimum) or _text(maximum)):
        raise ValueError("非區間的下限與上限應為空白。")
    if operator not in KEYWORD_OPERATORS and _text(excluded):
        raise ValueError("排除關鍵字僅適用於關鍵字規則。")
    return Prerequisite.from_dict({
        "column": _text(column), "header": _text(header), "operator": operator,
        "minimum": minimum, "maximum": maximum,
        "value": None if operator in ("range", *KEYWORD_OPERATORS) else _text(value),
        "keywords": parse_keywords(value) if operator in KEYWORD_OPERATORS else [],
        "exclude_keywords": parse_keywords(excluded),
    })


def _read_items(wb):
    if ITEM_SHEET not in wb.sheetnames:
        return []
    rows = wb[ITEM_SHEET].iter_rows(values_only=True)
    columns = [_text(value) for value in next(rows, ())]
    if any(columns.count(header) != 1 for header in ITEM_HEADERS):
        raise RuleExcelError("檢查項目工作表缺少必要欄名，或欄名重複。")
    mapping = [columns.index(header) for header in ITEM_HEADERS]
    decisions = {label: value for value, label in DECISION_LABELS.items()}
    items = []
    for row in rows:
        if not any(_text(value) for value in row):
            continue
        item_id, column, header, name, decision, fallback = (_text(row[index]) for index in mapping)
        items.append({
            "item_id": item_id, "column": column, "header": header, "output_name": name,
            "decision": decisions.get(decision, decision or "first_match"),
            "fallback": None if fallback in {"", "沿用共用設定"} else fallback,
        })
    return items


def parse_rules_excel(path):
    try: wb = load_workbook(path, read_only=True, data_only=True)
    except PermissionError as exc: raise RuleExcelError("無法讀取規則 Excel，請確認檔案是否正在使用中。") from exc
    except Exception as exc: raise RuleExcelError(f"無法讀取規則 Excel，檔案可能已損毀：{exc}") from exc
    try:
        if RULE_SHEET not in wb.sheetnames: raise RuleExcelError("Excel 規則檔找不到「規則」工作表。")
        settings = _read_settings(wb)
        try:
            payload = (settings or GradingSettings()).to_dict()
            payload["exam_items"] = _read_items(wb)
            settings_with_items = GradingSettings.from_dict(payload)
        except ValueError as exc:
            raise RuleExcelError(f"檢查項目工作表格式錯誤：{exc}") from exc
        ws = wb[RULE_SHEET]
        mapping = validate_rule_excel_headers([c.value for c in next(ws.iter_rows(min_row=1, max_row=1))])
        rows = []; ignored = 0
        for number, cells in enumerate(ws.iter_rows(min_row=2, values_only=True), 2):
            values = list(cells)
            if all(not _text(v) for v in values): continue
            if "啟用" in mapping:
                try: legacy_enabled = _legacy_enabled(values[mapping["啟用"]] if mapping["啟用"] < len(values) else None)
                except ValueError as exc:
                    rows.append(ImportRow(number, errors=[str(exc)])); continue
                if not legacy_enabled:
                    ignored += 1; continue
            rows.append(parse_excel_rule(values, mapping, number))
    finally: wb.close()
    if not rows and settings is None and not ignored and not settings_with_items.exam_items:
        raise RuleExcelError("規則工作表中沒有可匯入的規則。")
    result = ImportResult(rows, ignored_legacy_disabled=ignored, settings=settings_with_items)
    if settings is None:
        result.global_warnings.append("舊版規則檔沒有設定工作表；將採用第 2 列、停用代謝症候群及預設第三級。")
    for row in rows:
        if row.rule and row.rule.item_id and row.rule.item_id not in result.settings.exam_items:
            row.errors.append(f"規則引用不存在的檢查項目：{row.rule.item_id}")
    _order_warnings(result)
    valid = [r for r in rows if r.rule and not r.errors]
    for row, status in zip(valid, collect_rule_statuses([r.rule for r in valid], exam_items=result.settings.exam_items)):
        for message in status.messages:
            target = row.notices if message in status.notices else row.errors if status.severity == "error" else row.warnings
            if message not in target:
                target.append(message)
    return result

def _read_settings(wb):
    if SETTINGS_SHEET not in wb.sheetnames:
        return None
    data = {}
    columns = {}
    seen = set()
    try:
        for key, value, header in wb[SETTINGS_SHEET].iter_rows(min_row=2, max_col=3, values_only=True):
            key = _text(key)
            if not key and not (_text(value) or _text(header)):
                continue
            if key not in SETTING_KEYS and key not in METABOLIC_FIELDS:
                raise ValueError(f"不支援的設定項目：{key}")
            if key in seen:
                raise ValueError(f"設定重複：{key}")
            seen.add(key)
            if key in SETTING_KEYS:
                data[SETTING_KEYS[key]] = _legacy_enabled(value) if key in {"是否啟用代謝症候群", "輸出待人工確認工作表"} else value
            elif _text(value) or _text(header):
                columns[key] = {"column": value, "header": header}
        data["metabolic_columns"] = columns
        return GradingSettings.from_dict(data)
    except ValueError as exc:
        raise RuleExcelError(f"設定工作表格式錯誤：{exc}") from exc


def _write_settings(wb, settings):
    ws = wb.create_sheet(SETTINGS_SHEET)
    ws.append(("項目", "設定值／欄位字母", "實際表頭"))
    ws.append(("資料起始列", settings.data_start_row))
    ws.append(("是否啟用代謝症候群", "是" if settings.metabolic_enabled else "否"))
    ws.append(("代謝症候群分級", settings.metabolic_level))
    for name in METABOLIC_FIELDS:
        mapping = settings.metabolic_columns.get(name)
        ws.append((name, mapping.column, mapping.header) if mapping else (name,))
        if mapping:
            ws.cell(ws.max_row, 3).data_type = "s"
    ws.append(("共用未命中處理方式", settings.default_fallback))
    ws.append(("輸出待人工確認工作表", "是" if settings.review_sheet else "否"))
    ws.freeze_panes = "A2"
    for column in "ABC":
        ws.column_dimensions[column].width = 30


def _order_warnings(result):
    valid = [r for r in result.rows if r.order is not None]
    counts = {o: sum(r.order == o for r in valid) for o in {r.order for r in valid}}
    for row in valid:
        if counts[row.order] > 1: row.warnings.append("順序重複，匯入後將重新編號")
    if counts and sorted(counts) != list(range(1, len(counts) + 1)):
        result.global_warnings.append("規則順序不連續，匯入後將重新編號。")
        for row in valid: row.warnings.append("規則順序不連續，匯入後將重新編號")

def _condition_values(condition):
    value = condition.value
    if condition.operator in KEYWORD_OPERATORS:
        value = "；".join(condition.keywords)
    elif condition.operator == "exact":
        value = str(value)
    elif condition.operator == "range":
        value = None
    return [
        OPERATOR_LABELS[condition.operator],
        condition.minimum if condition.operator == "range" else None,
        condition.maximum if condition.operator == "range" else None,
        value,
    ]


def format_rule_for_excel(rule, order, status, headers=None):
    prerequisite = rule.prerequisite
    extra = [] if prerequisite is None else [
        prerequisite.column, prerequisite.header, *_condition_values(prerequisite),
        "；".join(prerequisite.exclude_keywords),
    ]
    return [
        order, rule.column, rule.header or (headers or {}).get(rule.column, ""), rule.gender,
        *_condition_values(rule), rule.level, rule.note, status, "；".join(rule.exclude_keywords),
        rule.item_id, *extra,
    ]


def _append_text_row(ws, values):
    ws.append(values)
    for cell in ws[ws.max_row]:
        if isinstance(cell.value, str):
            cell.data_type = "s"


def export_rules_to_excel(path, rules, headers=None, settings=None):
    settings = GradingSettings.from_dict((settings or GradingSettings()).to_dict())
    validate_rule_links(rules, settings)
    statuses = collect_rule_statuses(rules, exam_items=settings.exam_items)
    wb = Workbook()
    ws = wb.active
    ws.title = RULE_SHEET
    ws.append(HEADERS)
    for i, (rule, status) in enumerate(zip(rules, statuses), 1):
        _append_text_row(ws, format_rule_for_excel(rule, i, status.export_text, headers))
        if status.severity in STATUS_COLORS:
            ws.cell(ws.max_row, 11).fill = PatternFill("solid", fgColor=STATUS_COLORS[status.severity][1:])
    _format_sheet(ws)
    _instructions(wb)
    _write_settings(wb, settings)
    _write_items(wb, settings)
    try:
        wb.save(path)
    except PermissionError as exc:
        raise RuleExcelError("無法儲存規則 Excel。請確認檔案是否正在 Excel 中開啟，或選擇其他輸出位置。") from exc


def _write_items(wb, settings):
    ws = wb.create_sheet(ITEM_SHEET)
    ws.append(ITEM_HEADERS)
    for item in settings.exam_items.values():
        _append_text_row(ws, [item.item_id, item.column, item.header, item.output_name,
                              DECISION_LABELS[item.decision], item.fallback])
    ws.freeze_panes = "A2"
    for column in "ABCDEF":
        ws.column_dimensions[column].width = 22
    for col, values in (("E", list(DECISION_LABELS.values())), ("F", ["沿用共用設定", *FALLBACKS])):
        validation = DataValidation(type="list", formula1='"' + ",".join(values) + '"', allow_blank=True)
        validation.showErrorMessage = True
        ws.add_data_validation(validation)
        validation.add(f"{col}2:{col}10000")


def create_rule_excel_template(path, settings=None):
    export_rules_to_excel(path, [], settings=settings)
def _format_sheet(ws):
    fill = PatternFill("solid", fgColor="D9EAF7")
    for c in ws[1]: c.font = Font(bold=True); c.fill = fill; c.alignment = Alignment(vertical="center")
    for row in ws.iter_rows(min_row=2):
        for c in row: c.alignment = Alignment(vertical="center")
    ws.freeze_panes = "A2"; ws.auto_filter.ref = f"A1:{get_column_letter(len(HEADERS))}{max(ws.max_row, 1)}"
    for i, width in enumerate((9, 9, 18, 10, 14, 12, 12, 18, 12, 24, 30, 26, 20, 12, 20, 20, 12, 12, 24, 24), 1): ws.column_dimensions[get_column_letter(i)].width = width
    for col, options in (("D", '"共用,男,女"'), ("E", '"區間,>,>=,<,<=,完全相符,包含任一關鍵字,包含全部關鍵字"'), ("I", '"第一級,第二級,第三級,第四級"'), ("P", '"區間,>,>=,<,<=,完全相符,包含任一關鍵字,包含全部關鍵字"')):
        dv = DataValidation(type="list", formula1=options, allow_blank=col == "P"); dv.error = "請從下拉清單選擇有效值。"; dv.showErrorMessage = True
        ws.add_data_validation(dv); dv.add(f"{col}2:{col}10000")
def _instructions(wb):
    ws = wb.create_sheet("填寫說明")
    lines = ["規則檔版本：4（LAM-excel V2.2）", "", "【順序】決定 first match wins 的判斷順序，數字越小越先判斷。", "【來源】欄位字母與表頭至少填一項。只填表頭會在執行時自動定位。", "【表頭】建議填第一列表頭名稱，方便人工確認。", "【性別】共用、男、女", "【判斷方式】區間、>、>=、<、<=、完全相符", "【區間】下限 18.5、上限 23.9 代表 18.5 <= value <= 23.9。", "【大於】> 10.6，10.6 不符合。", "【大於等於】>= 10.6，10.6 符合。", "【小於】< 25.8，25.8 不符合。", "【小於等於】<= 25.8，25.8 符合。", "【完全相符】例如 ++、代謝症候群，必須完全一致。", "【分級】第一級、第二級、第三級、第四級", "【舊版相容】舊檔若有啟用欄，是／TRUE／1 會匯入；否／FALSE／0 會忽略。", "【注意事項】", "• 存在的規則會直接生效；不再使用的規則請在程式中刪除。", "• 空白列不會匯入。", "• 數值規則必須使用數字。", "• 規則順序會影響 first match wins。", "• 男／女專用規則優先於共用規則。", "• 規則重疊時會顯示警告。", "• Excel 匯入前會先預覽，不會直接覆蓋規則。"]
    lines.extend([
        "【關鍵字】在判斷值及選填的排除關鍵字欄使用半形／全形分號或換行分隔。",
        "【設定】保存資料起始列、共用未命中處理、待人工確認工作表及代謝症候群選項。",
        "【檢查項目】將共用判定方式、主要來源、輸出名稱及未命中行為統一保存。規則可引用識別。",
        "【前置條件】預設留白。若需前置條件，填來源欄或前置表頭及運算子和相應條件。",
        "【待人工確認】選填的明細工作表可能含原始檢查值，請妥善保存輸出活頁簿。",
    ])
    for line in lines: ws.append([line])
    ws.column_dimensions["A"].width = 90; ws["A1"].font = Font(bold=True)
