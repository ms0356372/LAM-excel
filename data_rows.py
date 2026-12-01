"""分批取得 Excel COM 計算值，重用最後一個含資料的區塊。"""

from rule_engine import is_blank_value
from source_location import normalized_header

_METADATA = frozenset({
    "姓名", "受檢者姓名", "員工姓名", "個案姓名", "受檢人姓名", "工號", "員工工號",
    "員工編號", "員工代號", "員編", "員工號碼", "受檢者編號", "受檢編號", "編號",
    "性別", "身分證字號", "身份證字號", "出生日期", "出生年月日", "生日", "年齡",
    "部門", "單位", "職稱", "檢查日期", "健檢日期", "序號", "基本資料",
    "name", "employee id", "employee no", "gender", "sex", "dob",
})
BLOCK_ROWS = 256


def is_metadata(header):
    return normalized_header(header).lstrip("*").strip().casefold() in _METADATA


def has_values(values, columns):
    return any(not is_blank_value(values[col]) for col in columns)


class WorksheetValues:
    def __init__(self, worksheet, columns, start, end):
        self.worksheet = worksheet
        self.start = start
        self.end = end
        self.spans = []
        for col in sorted(set(columns)):
            if self.spans and col == self.spans[-1][1] + 1 and col - self.spans[-1][0] < 64:
                self.spans[-1] = (self.spans[-1][0], col)
            else:
                self.spans.append((col, col))

    def read_block(self, start):
        stop = min(start + BLOCK_ROWS - 1, self.end)
        rows = [{} for _ in range(start, stop + 1)]
        for first, last in self.spans:
            area = self.worksheet.Range(self.worksheet.Cells(start, first), self.worksheet.Cells(stop, last))
            values = area.Value
            # COM returns a scalar for a one-cell range and a 2-D tuple otherwise.
            if start == stop and first == last:
                values = ((values,),)
            for row, cells in zip(rows, values):
                row.update(zip(range(first, last + 1), cells))
        return rows

    def last_populated(self, presence_columns):
        if not presence_columns:
            return None
        final_block = self.start + ((self.end - self.start) // BLOCK_ROWS) * BLOCK_ROWS
        for first in range(final_block, self.start - 1, -BLOCK_ROWS):
            rows = self.read_block(first)
            for offset in range(len(rows) - 1, -1, -1):
                if has_values(rows[offset], presence_columns):
                    return first + offset, first, rows
        return None

    def populated_rows(self, discovery, presence_columns):
        last, cached_start, cached_rows = discovery
        for first in range(self.start, last + 1, BLOCK_ROWS):
            rows = cached_rows if first == cached_start else self.read_block(first)
            for row, values in enumerate(rows[:last - first + 1], first):
                if has_values(values, presence_columns):
                    yield row, values
