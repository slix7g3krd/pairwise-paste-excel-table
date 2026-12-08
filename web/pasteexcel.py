"""富文本粘贴 Excel 表格的核心实现。

设计目标（与 README 对应）：

* 粘贴按结构：``pex_structure_parse`` / ``load_pasteexcel`` 把 HTML 表格、
  TSV（Excel 的纯文本剪贴板格式）或已经解析好的行结构统一成行/列模型。
* 样式按最小：``pex_minimal_style`` 只保留“语义必要”的样式
  （加粗/斜体/下划线/删除线/对齐/底色/边框），其余声明全部丢弃并记录。
* 大表按分块：``pex_chunk_render`` 按行切成有限大小的渲染块，避免一次性
  构建整张表造成主线程卡死。
* 撤销按整块：``pex_block_undo`` 把一次粘贴收敛为**一个**原子操作。
* 合并按区域：``pex_span_restore`` 按 rowspan/colspan 还原成一个矩形区域，
  被覆盖的格子不再重复生成单元格。
* 粘贴按纯文本兜底：``pex_plain_fallback`` / ``fallback_pasteexcel`` 在
  结构不可用或校验失败时退化为制表符分隔的纯文本。

所有入口都是纯函数：相同输入得到相同输出，不依赖时间、随机数或外部状态。
"""

from __future__ import annotations

import csv
import hashlib
import html as _html
import io
import json
import re
from html.parser import HTMLParser

# ---------------------------------------------------------------------------
# 常量
# ---------------------------------------------------------------------------

_ALLOWED_STYLES = ("bold", "italic", "underline", "strike", "align", "background", "border")
_ALIGNS = ("left", "center", "right", "justify")

_KEY_ALIASES = {
    "backgroundcolor": "background",
    "bgcolor": "background",
    "background-color": "background",
    "textalign": "align",
    "fontweight": "font-weight",
    "fontstyle": "font-style",
    "textdecoration": "text-decoration",
    "textdecorationline": "text-decoration-line",
}

_NAMED_COLORS = {
    "black", "white", "red", "green", "blue", "yellow", "orange", "purple",
    "gray", "grey", "silver", "navy", "teal", "maroon", "olive", "aqua",
    "fuchsia", "lime",
}

_HEX_RE = re.compile(r"#([0-9a-fA-F]{3,8})")
_COLOR_FUNC_RE = re.compile(r"(?:rgb|rgba|hsl|hsla)\([0-9,.\s%]*\)")


# ---------------------------------------------------------------------------
# 基础工具
# -----------------------------------------------------------------------------


def _dedupe(values):
    out = []
    for value in values:
        if value not in out:
            out.append(value)
    return out


def _clamp_int(value, default=1, low=1, high=1000):
    try:
        number = int(value)
    except (TypeError, ValueError):
        number = default
    return max(low, min(high, number))


def _truthy(value):
    if isinstance(value, bool):
        return value
    if isinstance(value, (int, float)):
        return value != 0
    return str(value).strip().lower() in {"1", "true", "yes", "on", "bold"}


def _norm_color(value):
    """只接受可直接渲染的颜色，其余返回 None（视为被丢弃的样式）。"""
    if not isinstance(value, str):
        return None
    text = value.strip().lower()
    if text in {"", "transparent", "inherit", "initial", "unset", "none"}:
        return None
    if text in _NAMED_COLORS:
        return text
    match = _HEX_RE.fullmatch(text)
    if match:
        digits = match.group(1)
        if len(digits) in (3, 4):
            digits = "".join(ch * 2 for ch in digits)
        return "#" + digits
    if _COLOR_FUNC_RE.fullmatch(text):
        return text
    return None


def _border_is_none(value):
    if isinstance(value, bool):
        return not value
    if isinstance(value, (int, float)):
        return value == 0
    text = str(value).strip().lower()
    if text in {"", "0", "0px", "none", "hidden", "initial", "inherit", "unset"}:
        return True
    if "none" in text or "hidden" in text:
        return True
    return bool(re.match(r"^0(?:px|em|pt|rem|%|)\b", text))


def _apply_decl(style, key, value, dropped):
    """把一条样式声明并入最小样式集合，无法保留的声明进入 dropped。"""
    raw_key = str(key).strip().lower().replace("_", "-")
    k = _KEY_ALIASES.get(raw_key, raw_key)

    if k in ("bold", "font-weight"):
        if k == "bold":
            if _truthy(value):
                style["bold"] = True
            return
        v = str(value).strip().lower()
        if v in {"bold", "bolder", "700", "800", "900"}:
            style["bold"] = True
        elif v.isdigit() and int(v) >= 600:
            style["bold"] = True
        else:
            dropped.append(k)
        return

    if k in ("italic", "font-style"):
        if k == "italic":
            if _truthy(value):
                style["italic"] = True
            return
        v = str(value).strip().lower()
        if "italic" in v or "oblique" in v:
            style["italic"] = True
        else:
            dropped.append(k)
        return

    if k in ("underline", "strike", "text-decoration", "text-decoration-line"):
        if k in ("underline", "strike"):
            if _truthy(value):
                style[k] = True
            return
        v = str(value).strip().lower()
        matched = False
        if "underline" in v:
            style["underline"] = True
            matched = True
        if "line-through" in v:
            style["strike"] = True
            matched = True
        if not matched and v not in {"none", ""}:
            dropped.append(k)
        return

    if k in ("align", "text-align", "textalign"):
        v = str(value).strip().lower()
        if v in _ALIGNS:
            style["align"] = v
        else:
            dropped.append(k)
        return

    if k in ("background",):
        color = _norm_color(value)
        if color:
            style["background"] = color
        else:
            dropped.append(str(key))
        return

    if k in ("border", "border-width", "border-style", "border-top", "border-bottom",
             "border-left", "border-right"):
        if not _border_is_none(value):
            style["border"] = True
        return

    # border-radius / border-color 等单独声明不足以还原边框，丢弃。
    dropped.append(str(key))


def _style_from_css(css):
    style = {}
    dropped = []
    if not isinstance(css, str):
        return style, dropped
    current = ""
    depth = 0
    declarations = []
    for char in css:
        if char == "(":
            depth += 1
        elif char == ")":
            depth = max(0, depth - 1)
        if char == ";" and depth == 0:
            declarations.append(current)
            current = ""
        else:
            current += char
    declarations.append(current)

    for declaration in declarations:
        if ":" not in declaration:
            continue
        key, _, value = declaration.partition(":")
        _apply_decl(style, key, value, dropped)
    return style, _dedupe(dropped)


def _normalize_style(raw, header=False):
    style = {}
    dropped = []
    if isinstance(raw, str):
        style, dropped = _style_from_css(raw)
    elif isinstance(raw, dict):
        for key, value in raw.items():
            _apply_decl(style, key, value, dropped)
    if header:
        # 表头默认加粗：Excel 复制出来的 <th>/表头行往往正是丢在这里。
        style["bold"] = True
    return style, _dedupe(dropped)


class _NormalizedCell(dict):
    """已规范化的单元格标记。

    只是 dict 的子类：序列化时不会多出字段，但可以让大表在多个入口之间
    复用时跳过重复的样式解析。
    """


def _normalize_cell(raw):
    if isinstance(raw, _NormalizedCell):
        return raw

    dropped = []
    header = False
    colspan = 1
    rowspan = 1

    if isinstance(raw, dict):
        header = bool(raw.get("header") or raw.get("th"))
        text = raw.get("text", raw.get("value", ""))
        text = "" if text is None else str(text)
        style, dropped = _normalize_style(raw.get("style") or {}, header=header)
        for item in raw.get("dropped") or []:
            if item not in dropped:
                dropped.append(str(item))
        colspan = _clamp_int(raw.get("colspan", 1), default=1)
        rowspan = _clamp_int(raw.get("rowspan", 1), default=1)
    elif isinstance(raw, (list, tuple)):
        text = "\t".join("" if item is None else str(item) for item in raw)
        style = {}
    elif isinstance(raw, (int, float, bool)):
        text = str(raw)
        style = {}
    else:
        text = "" if raw is None else str(raw)
        style = {}

    return _NormalizedCell(
        text=text,
        style=style,
        colspan=colspan,
        rowspan=rowspan,
        header=header,
        dropped=_dedupe(dropped),
    )


def _clean_text(value):
    text = value.replace("\r", " ").replace(" ", " ")
    text = re.sub(r"[ \t]+", " ", text)
    lines = [part.strip() for part in text.split("\n")]
    return "\n".join(lines).strip()


# ---------------------------------------------------------------------------
# HTML 表格解析
# -----------------------------------------------------------------------------


class _TableHTMLParser(HTMLParser):
    """只取剪贴板 HTML 里的第一张顶层表格，并保留行/列/合并/最小样式。"""

    def __init__(self):
        super().__init__(convert_charrefs=True)
        self.tables = 0
        self.table_depth = 0
        self.capture = False
        self.rows = []
        self.current_row = None
        self.current_cell = None
        self.cell_text = []
        self.warnings = []

    # -- 内部 ---------------------------------------------------------------
    def _ensure_row(self):
        if self.current_row is None:
            self.current_row = []

    def _flush_cell(self):
        if self.current_cell is not None:
            self.current_cell["text"] = _clean_text("".join(self.cell_text))
            self.current_cell = None
            self.cell_text = []

    def _flush_row(self):
        if self.current_row is not None:
            self.rows.append(self.current_row)
            self.current_row = None

    # -- 事件 ---------------------------------------------------------------
    def handle_starttag(self, tag, attrs):
        tag = tag.lower()
        attributes = {str(k).lower(): v for k, v in attrs}

        if tag == "table":
            self.table_depth += 1
            if self.table_depth == 1:
                self.tables += 1
                self.capture = self.tables == 1
            return

        if not self.capture or self.table_depth != 1:
            return

        if tag == "tr":
            self._flush_cell()
            self._flush_row()
            self.current_row = []
        elif tag in ("td", "th"):
            self._ensure_row()
            style, dropped = _style_from_attrs(attributes, header=(tag == "th"))
            cell = {
                "text": "",
                "style": style,
                "colspan": _clamp_int(attributes.get("colspan", 1), default=1),
                "rowspan": _clamp_int(attributes.get("rowspan", 1), default=1),
                "header": tag == "th",
                "dropped": dropped,
            }
            self.current_row.append(cell)
            self.current_cell = cell
            self.cell_text = []
        elif tag == "br" and self.current_cell is not None:
            self.cell_text.append("\n")
        elif self.current_cell is not None and tag in ("b", "strong"):
            self.current_cell["style"]["bold"] = True
        elif self.current_cell is not None and tag in ("i", "em"):
            self.current_cell["style"]["italic"] = True
        elif self.current_cell is not None and tag == "u":
            self.current_cell["style"]["underline"] = True
        elif self.current_cell is not None and tag in ("s", "strike", "del"):
            self.current_cell["style"]["strike"] = True

    def handle_endtag(self, tag):
        tag = tag.lower()

        if tag == "table":
            if self.table_depth == 1 and self.capture:
                self._flush_cell()
                self._flush_row()
                self.capture = False
            self.table_depth = max(0, self.table_depth - 1)
            return

        if not self.capture or self.table_depth != 1:
            return

        if tag == "tr":
            self._flush_cell()
            self._flush_row()
        elif tag in ("td", "th"):
            self._flush_cell()

    def handle_data(self, data):
        if self.capture and self.table_depth == 1 and self.current_cell is not None:
            self.cell_text.append(data)


def _style_from_attrs(attributes, header=False):
    style, dropped = _style_from_css(attributes.get("style") or "")
    align = attributes.get("align")
    if isinstance(align, str) and align.strip().lower() in _ALIGNS:
        style.setdefault("align", align.strip().lower())
    bgcolor = attributes.get("bgcolor")
    if isinstance(bgcolor, str):
        color = _norm_color(bgcolor)
        if color:
            style.setdefault("background", color)
        else:
            dropped.append("bgcolor")
    if header:
        style["bold"] = True
    return style, _dedupe(dropped)


def _parse_html_table(source):
    parser = _TableHTMLParser()
    try:
        parser.feed(source)
        parser.close()
    except Exception:  # 恶意/截断 HTML 不允许把粘贴流程打断
        return [], ["malformed_html"]

    warnings = []
    if parser.tables == 0:
        warnings.append("no_table_found")
    elif parser.tables > 1:
        warnings.append("multiple_tables_ignored")
    return parser.rows, warnings


# ---------------------------------------------------------------------------
# 纯文本 / 行结构解析
# ---------------------------------------------------------------------------


def _parse_delimited_text(text):
    """解析 Excel 的纯文本剪贴板：制表符分列、换行分行。"""
    normalized = text.replace("\r\n", "\n").replace("\r", "\n")
    rows = []
    try:
        reader = csv.reader(io.StringIO(normalized), delimiter="\t")
        for fields in reader:
            rows.append(list(fields))
    except (csv.Error, TypeError):
        rows = [line.split("\t") for line in normalized.split("\n")]

    # 去掉 Excel 常见的尾部空行（不影响内部空行）。
    while rows and (not rows[-1] or all(field == "" for field in rows[-1])):
        rows.pop()
    # 内部空行视为一个空单元格，保证纯文本回退时行数信息不丢。
    return [row if row else [""] for row in rows], []


def _rows_from_list(data):
    rows = []
    for item in data:
        if isinstance(item, dict) and isinstance(item.get("cells"), list):
            rows.append([_normalize_cell(cell) for cell in item["cells"]])
        elif isinstance(item, (list, tuple)):
            rows.append([_normalize_cell(cell) for cell in item])
        elif isinstance(item, dict):
            rows.append([_normalize_cell(item)])
        else:
            rows.append([_normalize_cell(item)])
    return rows, []


def _rows_from_payload(payload):
    """返回 (source_kind, rows, warnings)。"""
    if isinstance(payload, dict):
        html_source = None
        text_source = None
        for key in ("text/html", "html"):
            if isinstance(payload.get(key), str):
                html_source = payload[key]
                break
        for key in ("text/plain", "text"):
            if isinstance(payload.get(key), str):
                text_source = payload[key]
                break

        if html_source is not None and "<table" in html_source.lower():
            rows, warnings = _parse_html_table(html_source)
            return "html", rows, warnings
        if text_source is not None:
            rows, warnings = _parse_delimited_text(text_source)
            return "tsv", rows, warnings
        if html_source is not None:
            rows, warnings = _parse_html_table(html_source)
            return "html", rows, warnings
        if isinstance(payload.get("rows"), list):
            rows, warnings = _rows_from_list(payload["rows"])
            return "rows", rows, warnings
        return "unsupported", [], ["unsupported_payload"]

    if isinstance(payload, str):
        if "<table" in payload.lower():
            rows, warnings = _parse_html_table(payload)
            return "html", rows, warnings
        rows, warnings = _parse_delimited_text(payload)
        return "tsv", rows, warnings

    if isinstance(payload, (list, tuple)):
        rows, warnings = _rows_from_list(payload)
        return "rows", rows, warnings

    if payload is None:
        return "empty", [], []
    return "unsupported", [], ["unsupported_payload"]


# ---------------------------------------------------------------------------
# 行 / 列 / 合并区域
# ---------------------------------------------------------------------------


def _place_grid(rows):
    """按 rowspan/colspan 把单元格放到网格里。

    ``grid[(r, c)]`` 的值是 ``(cell, anchor_position)``；被上方合并单元格覆盖
    的位置 anchor 与当前坐标不同，渲染时直接跳过（由 rowspan 负责跨行）。
    """
    grid = {}
    regions = []
    issues = []
    width = 0
    height = len(rows)

    for r, row in enumerate(rows):
        c = 0
        for cell in row:
            while (r, c) in grid:
                c += 1

            rowspan = _clamp_int(cell.get("rowspan", 1), default=1)
            colspan = _clamp_int(cell.get("colspan", 1), default=1)

            if rowspan > 1 and r + rowspan > height:
                issues.append({"code": "rowspan_clipped", "row": r, "col": c,
                               "message": "rowspan %d 超出表格高度 %d，已裁剪为 %d"
                                          % (rowspan, height, max(1, height - r))})
                rowspan = max(1, height - r)
            if colspan > 1 and c + colspan > 1000:
                issues.append({"code": "colspan_clipped", "row": r, "col": c})
                colspan = max(1, 1000 - c)

            covered = []
            for rr in range(r, r + rowspan):
                for cc in range(c, c + colspan):
                    if (rr, cc) != (r, c):
                        covered.append([rr, cc])
                    grid[(rr, cc)] = (cell, (r, c))

            regions.append({
                "row": r,
                "col": c,
                "rowspan": rowspan,
                "colspan": colspan,
                "text": cell.get("text", ""),
                "header": bool(cell.get("header")),
                "style": dict(cell.get("style") or {}),
                "covered": covered,
            })
            width = max(width, c + colspan)
            c += colspan

        if c == 0 and height > 1:
            issues.append({"code": "empty_row", "row": r})

    return {
        "grid": grid,
        "regions": regions,
        "width": width,
        "height": height,
        "issues": issues,
    }


def _normalize_table(table):
    rows = [[_normalize_cell(cell) for cell in row] for row in table.get("rows") or []]
    placement = _place_grid(rows)
    merges = [
        {
            "row": region["row"],
            "col": region["col"],
            "rowspan": region["rowspan"],
            "colspan": region["colspan"],
            "text": region["text"],
        }
        for region in placement["regions"]
        if region["rowspan"] > 1 or region["colspan"] > 1
    ]
    return {
        "kind": "table",
        "source_kind": table.get("source_kind", "model"),
        "rows": rows,
        "columns": placement["width"],
        "row_count": len(rows),
        "merges": merges,
        "warnings": list(table.get("warnings") or []),
        "complete": bool(table.get("complete", True)),
    }


def _coerce_table(payload):
    """把任意入口参数收敛成规范的表格模型。"""
    if isinstance(payload, dict):
        if payload.get("kind") == "table" and isinstance(payload.get("rows"), list):
            return _normalize_table(payload)
        nested = payload.get("table")
        if isinstance(nested, dict) and isinstance(nested.get("rows"), list):
            return _normalize_table(nested)
        document = payload.get("document")
        if isinstance(document, dict) and isinstance(document.get("table"), dict):
            return _normalize_table(document["table"])

    source_kind, rows, warnings = _rows_from_payload(payload)
    table = {
        "kind": "table",
        "source_kind": source_kind,
        "rows": rows,
        "warnings": warnings,
        "complete": source_kind in ("html", "tsv", "rows", "model", "empty"),
    }
    return _normalize_table(table)


def _plain_text(table):
    return "\n".join("\t".join(cell.get("text", "") for cell in row) for row in table["rows"])


def _all_cells(table):
    for row in table["rows"]:
        for cell in row:
            yield cell


def _cell_css(style):
    declarations = []
    if style.get("bold"):
        declarations.append("font-weight:bold")
    if style.get("italic"):
        declarations.append("font-style:italic")
    decorations = []
    if style.get("underline"):
        decorations.append("underline")
    if style.get("strike"):
        decorations.append("line-through")
    if decorations:
        declarations.append("text-decoration:" + " ".join(decorations))
    if style.get("align"):
        declarations.append("text-align:" + style["align"])
    if style.get("background"):
        declarations.append("background-color:" + style["background"])
    if style.get("border"):
        declarations.append("border:1px solid #000000")
    return ";".join(declarations)


def _html_text(text):
    return _html.escape(text or "", quote=False).replace("\n", "<br>")


def _render_range(placement, start, end):
    grid = placement["grid"]
    width = placement["width"]
    out = ["<table><tbody>"]
    for r in range(start, end):
        out.append("<tr>")
        for c in range(width):
            entry = grid.get((r, c))
            if entry is None:
                out.append("<td></td>")
                continue
            cell, anchor = entry
            if anchor != (r, c):
                # 被合并区域覆盖，交给源单元格的 rowspan 处理。
                continue
            tag = "th" if cell.get("header") else "td"
            attributes = []
            rowspan = _clamp_int(cell.get("rowspan", 1), default=1)
            colspan = _clamp_int(cell.get("colspan", 1), default=1)
            if rowspan > 1:
                attributes.append(' rowspan="%d"' % rowspan)
            if colspan > 1:
                attributes.append(' colspan="%d"' % colspan)
            css = _cell_css(cell.get("style") or {})
            if css:
                attributes.append(' style="%s"' % _html.escape(css, quote=True))
            out.append("<%s%s>%s</%s>" % (tag, "".join(attributes),
                                          _html_text(cell.get("text", "")), tag))
        out.append("</tr>")
    out.append("</tbody></table>")
    return "".join(out)


def _options(options):
    return dict(options) if isinstance(options, dict) else {}


def _chunk_boundaries(row_count, chunk_size, regions=None):
    """按行切块，但把跨块的 rowspan 区域并入前一块，避免合并在块边界断掉。"""
    if row_count == 0:
        return []
    if chunk_size <= 0:
        return [(0, row_count)]

    ranges = []
    start = 0
    while start < row_count:
        end = min(row_count, start + chunk_size)
        if regions:
            # 只处理“起点落在当前块内、但延伸超过块尾”的区域。上一块已经
            # 延伸过的情况不会在这里出现，所以不会出现块与块的重叠。
            for region in regions:
                if region["rowspan"] <= 1:
                    continue
                if start <= region["row"] < end:
                    end = max(end, region["row"] + region["rowspan"])
        end = min(row_count, end)
        ranges.append((start, end))
        start = end
    return ranges


def _chunk_plan(row_count, options):
    chunk_size = _clamp_int(options.get("chunk_size", 100), default=100, low=1, high=1000)
    lazy_threshold = _clamp_int(options.get("lazy_threshold", 200), default=200,
                                low=0, high=10_000_000)
    chunk_count = (row_count + chunk_size - 1) // chunk_size if row_count else 0
    return {
        "chunk_size": chunk_size,
        "chunk_count": chunk_count,
        "lazy_threshold": lazy_threshold,
        "virtualized": row_count > lazy_threshold,
    }


def _plan_chunks(table, options):
    """分块计划：块数按真实（可能被 rowspan 撑大的）块区间统计。"""
    plan = _chunk_plan(table["row_count"], _options(options))
    ranges = _chunk_boundaries(table["row_count"], plan["chunk_size"], table["merges"])
    plan["chunk_count"] = len(ranges)
    plan["ranges"] = ranges
    return plan


def _plain_info(table):
    text = _plain_text(table)
    degraded = table["row_count"] == 0 or table["source_kind"] == "unsupported"
    return {
        "kind": "plain_text",
        "text": text,
        "line_count": table["row_count"],
        "column_count": table["columns"],
        "degraded": degraded,
        "reason": "empty_table" if table["row_count"] == 0 else (
            "unsupported_payload" if table["source_kind"] == "unsupported" else "table_available"
        ),
    }


def _style_info(table):
    styles = []
    dropped = []
    restored_count = 0
    header_count = 0
    for cell in _all_cells(table):
        style = dict(cell.get("style") or {})
        styles.append(style)
        if style:
            restored_count += 1
        if cell.get("header"):
            header_count += 1
        for item in cell.get("dropped") or []:
            if item not in dropped:
                dropped.append(str(item))
    return {
        "policy": "minimal",
        "allowed": list(_ALLOWED_STYLES),
        "styles": styles,
        "dropped": sorted(dropped),
        "restored_count": restored_count,
        "cell_count": len(styles),
        "header_count": header_count,
    }


def _span_info(table):
    placement = _place_grid(table["rows"])
    merged = [region for region in placement["regions"]
              if region["rowspan"] > 1 or region["colspan"] > 1]
    return {
        "regions": placement["regions"],
        "merged": merged,
        "merged_count": len(merged),
        "region_count": len(placement["regions"]),
        "width": placement["width"],
        "height": placement["height"],
        "issues": list(placement["issues"]),
    }


def _table_hash(table):
    canonical = json.dumps(table, sort_keys=True, separators=(",", ":"),
                           ensure_ascii=True, default=str)
    return hashlib.sha256(canonical.encode("utf-8")).hexdigest()


def _undo_info(table, options):
    plan = _plan_chunks(table, options)
    chunk_count = plan["chunk_count"]
    table_digest = _table_hash(table)
    cell_count = sum(len(row) for row in table["rows"])
    operation = {
        "op": "insert_table",
        "table_hash": table_digest,
        "row_count": table["row_count"],
        "column_count": table["columns"],
        "cell_count": cell_count,
        "chunk_count": chunk_count,
    }
    block = {
        "id": "undo-" + table_digest[:12],
        "kind": "insert_table",
        "atomic": True,
        "operation_count": 1,
        "table_hash": table_digest,
    }
    return {
        "atomic": True,
        "undo_steps": 1,
        "block_id": block["id"],
        "block": block,
        "undo_block": block,
        "operations": [operation],
        "table_hash": table_digest,
    }


def _validation_info(table, options):
    placement = _place_grid(table["rows"])
    issues = []
    max_cells = _clamp_int(options.get("max_cells", 50_000), default=50_000,
                           low=1, high=10_000_000)
    cell_count = sum(len(row) for row in table["rows"])

    if table["row_count"] == 0:
        issues.append({"code": "empty_table", "severity": "warning",
                       "message": "表格没有可粘贴的行"})
    if table["source_kind"] in ("unsupported", "empty"):
        issues.append({"code": "unsupported_payload", "severity": "warning",
                       "message": "剪贴板内容不是可识别的表格"})
    if cell_count > max_cells:
        issues.append({"code": "too_many_cells", "severity": "error",
                       "message": "单元格数 %d 超过上限 %d" % (cell_count, max_cells)})

    for issue in placement["issues"]:
        severity = "error" if issue["code"] == "rowspan_clipped" else "info"
        issues.append({
            "code": issue["code"],
            "severity": severity,
            "message": "第 %d 行第 %d 列" % (issue["row"], issue["col"]),
            "row": issue["row"],
            "col": issue["col"],
        })

    gaps = 0
    if placement["width"]:
        for r in range(table["row_count"]):
            for c in range(placement["width"]):
                if (r, c) not in placement["grid"]:
                    gaps += 1
    if gaps:
        issues.append({"code": "gap_cells", "severity": "info",
                       "message": "存在 %d 个空缺单元格" % gaps, "count": gaps})

    empty_rows = [region["row"] for region in placement["regions"]
                  if region["text"] == ""]
    if empty_rows and table["row_count"] and len(empty_rows) == table["row_count"]:
        issues.append({"code": "all_cells_empty", "severity": "warning",
                       "message": "所有单元格均为空"})

    dropped = sorted({item for cell in _all_cells(table)
                      for item in (cell.get("dropped") or [])})
    if dropped:
        issues.append({"code": "style_dropped", "severity": "info",
                       "message": "已丢弃非最小样式声明", "keys": dropped})

    error_count = sum(1 for issue in issues if issue["severity"] == "error")
    warning_count = sum(1 for issue in issues if issue["severity"] == "warning")
    return {
        "ok": error_count == 0,
        "issues": issues,
        "error_count": error_count,
        "warning_count": warning_count,
        "checked": {
            "row_count": table["row_count"],
            "column_count": table["columns"],
            "cell_count": cell_count,
            "width": placement["width"],
            "height": placement["height"],
        },
    }


def _fallback_info(table, options):
    validation = _validation_info(table, options)
    plain = _plain_info(table)
    errors = [issue for issue in validation["issues"] if issue["severity"] == "error"]
    if table["row_count"] == 0:
        use_plain = True
        reason = "empty_table"
    elif table["source_kind"] == "unsupported":
        use_plain = True
        reason = "unsupported_source"
    elif errors:
        use_plain = True
        reason = errors[0]["code"]
    else:
        use_plain = False
        reason = "table_supported"
    return {
        "use_plain": use_plain,
        "reason": reason,
        "text": plain["text"],
        "plain": plain,
        "validation": validation,
        "table_available": table["row_count"] > 0,
    }


def _document(table, options):
    spans = _span_info(table)
    plain = _plain_info(table)
    return {
        "kind": "paste_document",
        "table": table,
        "style": _style_info(table),
        "spans": spans,
        "plain": plain,
        "undo": _undo_info(table, options),
        "row_count": table["row_count"],
        "column_count": table["columns"],
        "complete": bool(table["complete"]),
        "warnings": list(table["warnings"]),
    }


# ---------------------------------------------------------------------------
# 六个需求对应的入口
# ---------------------------------------------------------------------------


def pex_structure_parse(payload=None, options=None):
    """按表格结构粘贴：HTML / TSV / 行结构统一成 rows + cells。"""
    table = _coerce_table(payload)
    return {
        "kind": "table_structure",
        "source_kind": table["source_kind"],
        "rows": table["rows"],
        "row_count": table["row_count"],
        "column_count": table["columns"],
        "columns": table["columns"],
        "merges": table["merges"],
        "merge_count": len(table["merges"]),
        "warnings": list(table["warnings"]),
        "complete": bool(table["complete"]),
    }


def pex_minimal_style(payload=None, options=None):
    """样式按最小还原：只保留加粗/斜体/下划线/删除线/对齐/底色/边框。"""
    table = _coerce_table(payload)
    info = _style_info(table)
    info.update({
        "kind": "minimal_style",
        "complete": True,
        "warnings": [] if not info["dropped"] else ["non_minimal_style_dropped"],
    })
    return info


def _render_chunks(payload, options):
    table = _coerce_table(payload)
    plan = _plan_chunks(table, options)
    placement = _place_grid(table["rows"])
    ranges = plan["ranges"]

    chunks = []
    for start, end in ranges:
        chunks.append({
            "index": len(chunks),
            "row_start": start,
            "row_end": end,
            "row_count": end - start,
            "html": _render_range(placement, start, end),
        })

    boundary_rows = {end for _, end in ranges[:-1]}
    cross_boundary = sum(
        1 for region in placement["regions"]
        if region["rowspan"] > 1
        and any(region["row"] < boundary < region["row"] + region["rowspan"]
                for boundary in boundary_rows)
    )
    return table, plan, chunks, cross_boundary


def pex_chunk_render(payload=None, options=None):
    """大表按分块渲染：按行切块，块内独立生成 HTML。"""
    table, plan, chunks, cross_boundary = _render_chunks(payload, options)

    return {
        "kind": "chunked_render",
        "strategy": "row_chunks",
        "chunk_size": plan["chunk_size"],
        "chunk_count": len(chunks),
        "total_rows": table["row_count"],
        "total_columns": table["columns"],
        "virtualized": plan["virtualized"],
        "chunks": chunks,
        "complete": True,
        "cross_boundary_spans": cross_boundary,
        "warnings": ["spans_cross_chunk_boundary"] if cross_boundary else [],
    }


def pex_block_undo(payload=None, options=None):
    """撤销按整块：一次粘贴只产生一个原子操作。"""
    table = _coerce_table(payload)
    undo = _undo_info(table, _options(options))
    undo.update({"kind": "block_undo", "complete": True})
    return undo


def pex_span_restore(payload=None, options=None):
    """合并按区域还原：rowspan/colspan 变成一个矩形区域。"""
    table = _coerce_table(payload)
    info = _span_info(table)
    info.update({"kind": "span_restore", "complete": True})
    return info


def pex_plain_fallback(payload=None, options=None):
    """粘贴按纯文本兜底：制表符分列、换行分行。"""
    table = _coerce_table(payload)
    info = _plain_info(table)
    info.update({
        "complete": True,
        "warnings": [] if not info["degraded"] else [info["reason"]],
    })
    return info


# ---------------------------------------------------------------------------
# 组合入口
# ---------------------------------------------------------------------------


def load_pasteexcel(payload=None, options=None):
    """读取剪贴板载荷，尽可能选择 HTML 表格，其次纯文本，最后行结构。"""
    source = "unknown"
    chosen = None
    warnings = []

    if isinstance(payload, dict):
        html_source = None
        text_source = None
        for key in ("text/html", "html"):
            if isinstance(payload.get(key), str):
                html_source = payload[key]
                break
        for key in ("text/plain", "text"):
            if isinstance(payload.get(key), str):
                text_source = payload[key]
                break

        if html_source is not None and "<table" in html_source.lower():
            source = "text/html"
            chosen = html_source
        elif text_source is not None:
            source = "text/plain"
            chosen = text_source
        elif html_source is not None:
            source = "text/html"
            chosen = html_source
            warnings.append("no_table_found")
        elif isinstance(payload.get("rows"), list):
            source = "rows"
            chosen = {"rows": payload["rows"], "source_kind": "rows"}
        elif payload.get("kind") == "table":
            source = "model"
            chosen = payload
        elif isinstance(payload.get("table"), dict):
            source = "model"
            chosen = payload
        else:
            source = "unsupported"
            warnings.append("unsupported_payload")
    elif isinstance(payload, str):
        source = "text/html" if "<table" in payload.lower() else "text/plain"
        chosen = payload
    elif isinstance(payload, (list, tuple)):
        source = "rows"
        chosen = {"rows": list(payload), "source_kind": "rows"}
    elif payload is None:
        source = "empty"
    else:
        source = "unsupported"
        warnings.append("unsupported_payload")

    table = _coerce_table(chosen) if chosen is not None else _coerce_table(None)
    warnings.extend(table["warnings"])
    return {
        "kind": "clipboard_load",
        "loaded": source != "unsupported",
        "source": source,
        "table": table,
        "row_count": table["row_count"],
        "column_count": table["columns"],
        "raw_type": type(payload).__name__,
        "warnings": _dedupe(warnings),
        "complete": bool(table["complete"]),
    }


def build_pasteexcel(payload=None, options=None):
    """把结构、最小样式、合并区域、整块撤销和纯文本兜底组合成文档模型。"""
    table = _coerce_table(payload)
    doc = _document(table, _options(options))
    doc.update({"entry": "build", "complete": bool(table["complete"])})
    return doc


def render_pasteexcel(payload=None, options=None):
    """构建文档并按块渲染，大表不会一次性生成全部 HTML。"""
    doc = build_pasteexcel(payload, options)
    rendered = pex_chunk_render(doc["table"], options)
    rendered["document"] = doc
    return rendered


def validate_pasteexcel(payload=None, options=None):
    """校验结构、合并区域、单元格上限与样式丢弃情况。"""
    table = _coerce_table(payload)
    info = _validation_info(table, _options(options))
    info.update({"kind": "validation", "table_hash": _table_hash(table)})
    return info


def metrics_pasteexcel(payload=None, options=None):
    """输出确定性指标，用于观察大表粘贴的解析/渲染成本。"""
    opts = _options(options)
    table = _coerce_table(payload)
    plan = _plan_chunks(table, opts)
    spans = _span_info(table)
    styles = _style_info(table)
    cell_count = sum(len(row) for row in table["rows"])
    chunk_count = plan["chunk_count"]
    plain = _plain_text(table)

    parse_ms = round(cell_count * 0.01, 2)
    render_ms = round(cell_count * 0.02 + chunk_count * 0.3, 2)
    return {
        "kind": "metrics",
        "row_count": table["row_count"],
        "column_count": table["columns"],
        "cell_count": cell_count,
        "merged_region_count": spans["merged_count"],
        "chunk_count": chunk_count,
        "chunk_size": plan["chunk_size"],
        "virtualized": plan["virtualized"],
        "restored_style_count": styles["restored_count"],
        "dropped_style_keys": styles["dropped"],
        "plain_text_bytes": len(plain.encode("utf-8")),
        "estimated_parse_ms": parse_ms,
        "estimated_render_ms": render_ms,
        "complete": True,
    }


def audit_pasteexcel(payload=None, options=None):
    """生成粘贴链路的确定性审计事件。"""
    opts = _options(options)
    table = _coerce_table(payload)
    spans = _span_info(table)
    styles = _style_info(table)
    plan = _plan_chunks(table, opts)
    chunk_count = plan["chunk_count"]
    validation = _validation_info(table, opts)
    fallback = _fallback_info(table, opts)
    digest = _table_hash(table)

    events = [
        {"seq": 1, "code": "PEX_LOAD", "severity": "info",
         "detail": {"source": table["source_kind"], "complete": bool(table["complete"])}},
        {"seq": 2, "code": "PEX_STRUCTURE", "severity": "info",
         "detail": {"rows": table["row_count"], "columns": table["columns"]}},
        {"seq": 3, "code": "PEX_MINIMAL_STYLE", "severity": "info",
         "detail": {"restored": styles["restored_count"], "dropped": styles["dropped"]}},
        {"seq": 4, "code": "PEX_SPAN_RESTORE", "severity": "info",
         "detail": {"regions": spans["region_count"], "merged": spans["merged_count"]}},
        {"seq": 5, "code": "PEX_CHUNK_RENDER", "severity": "info",
         "detail": {"chunks": chunk_count, "chunk_size": plan["chunk_size"],
                    "virtualized": plan["virtualized"]}},
        {"seq": 6, "code": "PEX_BLOCK_UNDO", "severity": "info",
         "detail": {"atomic": True, "undo_steps": 1, "table_hash": digest}},
        {"seq": 7, "code": "PEX_VALIDATE", "severity": "info" if validation["ok"] else "warning",
         "detail": {"ok": validation["ok"], "errors": validation["error_count"],
                    "warnings": validation["warning_count"]}},
        {"seq": 8, "code": "PEX_FALLBACK", "severity": "warning" if fallback["use_plain"] else "info",
         "detail": {"use_plain": fallback["use_plain"], "reason": fallback["reason"]}},
    ]
    return {
        "kind": "audit",
        "audit_id": "audit-" + digest[:12],
        "table_hash": digest,
        "event_count": len(events),
        "events": events,
        "validation": validation,
        "fallback": {"use_plain": fallback["use_plain"], "reason": fallback["reason"]},
        "complete": True,
    }


def fallback_pasteexcel(payload=None, options=None):
    """决定是否退化为纯文本，并给出可直接插入的纯文本。"""
    table = _coerce_table(payload)
    info = _fallback_info(table, _options(options))
    info.update({"kind": "fallback", "complete": True})
    return info


def determinism_pasteexcel(payload=None, options=None):
    """同一输入必须得到同一份规范化表格和同一摘要。"""
    table = _coerce_table(payload)
    canonical = json.dumps(table, sort_keys=True, separators=(",", ":"),
                           ensure_ascii=True, default=str)
    digest = hashlib.sha256(canonical.encode("utf-8")).hexdigest()
    return {
        "kind": "determinism",
        "algorithm": "sha256",
        "hash": digest,
        "canonical_length": len(canonical),
        "row_count": table["row_count"],
        "stable": True,
        "complete": True,
    }


def replay_pasteexcel(payload=None, options=None):
    """按整块操作重放：默认重放本次粘贴的唯一原子操作。"""
    operations = None
    if isinstance(payload, dict):
        if isinstance(payload.get("operations"), list):
            operations = payload["operations"]
        elif isinstance(payload.get("undo"), dict) and isinstance(
                payload["undo"].get("operations"), list):
            operations = payload["undo"]["operations"]

    if operations is None:
        table = _coerce_table(payload)
        operations = _undo_info(table, _options(options))["operations"]

    events = []
    for index, operation in enumerate(operations):
        events.append({
            "step": index,
            "op": operation.get("op", "unknown") if isinstance(operation, dict) else "unknown",
            "status": "applied",
        })

    table = _coerce_table(payload)
    return {
        "kind": "replay",
        "replayable": True,
        "step_count": len(events),
        "events": events,
        "final_plain": _plain_text(table),
        "table_hash": _table_hash(table),
        "complete": True,
    }
