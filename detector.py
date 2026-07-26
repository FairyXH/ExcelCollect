"""Excel表头自动检测。"""
from __future__ import annotations

from dataclasses import dataclass
from typing import Any, Optional

FIELD_HINTS = {
    "姓名", "名称", "编号", "学号", "工号", "日期", "时间", "地址", "电话", "手机",
    "邮箱", "班级", "部门", "成绩", "金额", "数量", "状态", "备注", "说明", "类型",
    "编码", "id", "name", "date", "time", "status",
}


@dataclass(frozen=True)
class HeaderDetection:
    row: Optional[int]
    score: float
    reason: str


def _text(value: Any) -> str:
    return str(value).strip() if value is not None else ""


def _next_row_has_data(ws: Any, row: int, width: int) -> bool:
    if row >= ws.max_row:
        return False
    values = [ws.cell(row + 1, col).value for col in range(1, width + 1)]
    return sum(bool(_text(value)) for value in values) >= 2


def detect_header_row(ws: Any, scan_limit: int = 20) -> HeaderDetection:
    """扫描前20行，按表头特征评分并返回1-based行号。"""
    best: Optional[HeaderDetection] = None
    width = min(max(ws.max_column, 1), 50)
    for row in range(1, min(max(ws.max_row, 0), scan_limit) + 1):
        values = [ws.cell(row, col).value for col in range(1, width + 1)]
        non_empty = [_text(value) for value in values if _text(value)]
        if len(non_empty) < 2:
            continue
        text_ratio = sum(isinstance(value, str) for value in values if _text(value)) / len(non_empty)
        hints = sum(any(hint in value.lower() for hint in FIELD_HINTS) for value in non_empty)
        unique_ratio = len({value.lower() for value in non_empty}) / len(non_empty)
        next_data = _next_row_has_data(ws, row, width)
        score = len(non_empty) * 2 + text_ratio * 3 + hints * 4 + unique_ratio * 2
        score += 6 if next_data else 0
        candidate = HeaderDetection(row, score, f"非空{len(non_empty)}，文本比例{text_ratio:.0%}，字段特征{hints}")
        if best is None or candidate.score > best.score:
            best = candidate
    return best or HeaderDetection(None, 0, "前20行未找到可信表头")


def resolve_rows(ws: Any, auto_detect: bool, manual_header: int, manual_start: int) -> tuple[int, int, str]:
    detection = detect_header_row(ws) if auto_detect else HeaderDetection(None, 0, "手动指定")
    header = detection.row if auto_detect and detection.row else manual_header
    if not header or header < 1:
        raise ValueError("表头行必须是大于等于1的整数")
    start = manual_start if manual_start > 0 else header + 1
    if start <= header:
        raise ValueError("数据开始行必须大于表头行")
    return header, start, detection.reason
