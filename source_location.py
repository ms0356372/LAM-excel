"""以 Excel 欄位字母及第一列表頭定位規則來源。"""

from dataclasses import dataclass
from unicodedata import normalize

from openpyxl.utils.cell import column_index_from_string, get_column_letter


def normalized_header(header: str) -> str:
    return normalize("NFKC", header).strip()


def header_candidates(header: str, headers: dict[int, str]) -> tuple[int, ...]:
    expected = normalized_header(header)
    if not expected:
        return ()
    exact = tuple(col for col, name in headers.items() if normalized_header(name) == expected)
    if exact:
        return exact
    plain = expected.lstrip("*").strip()
    return tuple(col for col, name in headers.items() if plain and normalized_header(name).lstrip("*").strip() == plain)


@dataclass(frozen=True)
class SourceLocation:
    state: str
    candidates: tuple[int, ...]
    detail: str

    @property
    def column(self) -> int | None:
        return self.candidates[0] if self.state == "matched" else None


def locate_source(column: str, header: str, headers: dict[int, str], allowed: dict[int, str]) -> SourceLocation:
    fixed = column_index_from_string(column) if column else None
    actual = headers.get(fixed, "")
    if not header:
        if fixed in allowed:
            return SourceLocation("matched", (fixed,), f"已對應 {column}（依字母，未保存表頭）")
        return SourceLocation("missing", (), f"規則欄位 {column} 不在分析範圍、缺少表頭或屬於保留欄位。")
    if fixed in allowed and normalized_header(actual) == normalized_header(header):
        return SourceLocation("matched", (fixed,), f"已對應 {column}")
    candidates = header_candidates(header, allowed)
    if column:
        other = [get_column_letter(col) for col in header_candidates(header, headers) if col not in allowed]
        detail = f"{column} 欄預期「{header}」，實際為「{actual or '空白／不存在'}」。"
        if fixed not in allowed and normalized_header(actual) == normalized_header(header):
            detail += " 欄位超出範圍或不能作為來源。"
        if other:
            detail += f"\n分析範圍外或不可用的同名欄位：{'、'.join(other)}。"
        return SourceLocation("mismatch", candidates, "欄位與表頭不一致。 " + detail)
    if len(candidates) == 1:
        return SourceLocation("matched", candidates, f"已對應 {get_column_letter(candidates[0])}（依表頭）")
    if candidates:
        columns = "、".join(get_column_letter(col) for col in candidates)
        return SourceLocation("ambiguous", candidates, f"表頭「{header}」有多個候選欄位：{columns}。")
    return SourceLocation("missing", (), f"找不到表頭「{header}」的可用來源欄位。")
