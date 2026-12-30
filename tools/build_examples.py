"""Generate the bundled example workbooks under ``mkr/examples/files``.

Each workbook is a self-contained, realistic mini case: a coloured header, the
raw data, the input cells (yellow), the formula results (blue) and a short
"why it works" block (purple).  Nothing here runs at application time — the
generated .xlsx files are what ships.

Usage:
    python tools/build_examples.py            # rebuild every example
    python tools/build_examples.py SUM IF     # rebuild selected keys
"""
# ruff: noqa: E501 — the case texts are long, explaining Chinese sentences
from __future__ import annotations

import math
import sys
import unicodedata
from dataclasses import dataclass, field
from datetime import date
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

ROOT = Path(__file__).resolve().parents[1]
OUT_DIR = ROOT / "mkr" / "examples" / "files"

# ---------- palette (no green anywhere, by request) ----------
NAVY = "1F4E79"  # title band
BLUE = "2E75B6"  # table header band
BLUE_LIGHT = "DDEBF7"  # formula / result zone
ORANGE = "C55A11"  # captions and emphasis text
ORANGE_LIGHT = "FCE4D6"  # problem statement
YELLOW_LIGHT = "FFF2CC"  # input cells
PURPLE = "7030A0"  # "why" heading text
PURPLE_LIGHT = "E4DFEC"  # "why" block
GREY = "F2F2F2"  # reference banding
GREY_DARK = "BFBFBF"  # borders
GREY_TEXT = "595959"  # secondary text
WHITE = "FFFFFF"

FONT = "微软雅黑"
TITLE_FONT = Font(name=FONT, size=15, bold=True, color=WHITE)
SCENE_FONT = Font(name=FONT, size=9, color=GREY_TEXT)
SECTION_FONT = Font(name=FONT, size=11, bold=True, color=ORANGE)
HEADER_FONT = Font(name=FONT, size=10, bold=True, color=WHITE)
BODY_FONT = Font(name=FONT, size=10, color="171717")
BOLD_FONT = Font(name=FONT, size=10, bold=True, color="171717")
NOTE_FONT = Font(name=FONT, size=9, color=GREY_TEXT)
WHY_FONT = Font(name=FONT, size=10, color="171717")
WHY_HEAD_FONT = Font(name=FONT, size=11, bold=True, color=PURPLE)

THIN = Side(style="thin", color=GREY_DARK)
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)

# ---------- output highlighting (the thing the user must find at a glance) ----------
OUTPUT_FILL = BLUE_LIGHT  # same light-blue band, but dressed up below
OUTPUT_MED = Side(style="medium", color=BLUE)
OUTPUT_BORDER = Border(left=OUTPUT_MED, right=OUTPUT_MED, top=OUTPUT_MED, bottom=OUTPUT_MED)
OUTPUT_FONT = Font(name=FONT, size=10, bold=True, color=NAVY)
# A coloured bar under an output-column header, so the eye lands on the answer column.
ACCENT = Side(style="medium", color=ORANGE)
OUTPUT_HEAD_BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=ACCENT)
# Sheet tab colours: input = orange, output = blue, guide = purple (no green, by request).
TAB_INPUT = ORANGE
TAB_OUTPUT = BLUE
TAB_GUIDE = PURPLE

MONEY = "#,##0.00"
INT = "#,##0"
DEC2 = "0.00"
DATE = "yyyy-mm-dd"

LEGEND = [
    ("输入区（可改）", YELLOW_LIGHT, "171717"),
    ("公式结果", BLUE_LIGHT, "171717"),
    ("参考数据", GREY, "171717"),
    ("说明文字", PURPLE_LIGHT, "171717"),
]
LEGEND_OUTPUT = [
    ("输出结果（高亮）", BLUE_LIGHT, NAVY),
    ("参考数据", GREY, "171717"),
    ("说明文字", PURPLE_LIGHT, "171717"),
]


@dataclass
class TableSpec:
    """One table inside the example sheet."""

    caption: str
    headers: list[str]
    rows: list[list[object]]
    # column index → formula template, or a list with one template per row
    formulas: dict[int, object] = field(default_factory=dict)
    fmts: dict[int, str] = field(default_factory=dict)
    input_cols: set[int] = field(default_factory=set)
    result_cols: set[int] = field(default_factory=set)
    # column index → merge runs of identical values vertically (like Excel merges)
    merge_cols: set[int] = field(default_factory=set)


@dataclass
class ExampleSpec:
    key: str
    sheet: str
    title: str
    scene: str
    intro: str
    tables: list[TableSpec]
    why: list[str]
    widths: list[int]
    footer: str = "在 ClaraEasyExcel 打开这个功能，点「示例」可以再次预览或下载本文件。"


def _fill(color: str) -> PatternFill:
    return PatternFill("solid", fgColor=color)


# ---------- text fitting: every cell must show its text in full ----------
LINE_FACTOR = 1.55  # height of one wrapped line, as a multiple of the font size
ROW_PAD = 5.0  # breathing room above and below the text
MIN_ROW = 18.0


def _text_units(text: object) -> float:
    """Width of `text` in Excel character units (one CJK glyph counts as two)."""
    if text is None:
        return 0.0
    raw = text if isinstance(text, str) else str(text)
    total = 0.0
    for char in raw:
        total += 2.0 if unicodedata.east_asian_width(char) in ("W", "F") else 1.0
    return total


def _lines_needed(text: object, units: float) -> int:
    """How many wrapped lines `text` occupies inside `units` character widths."""
    usable = max(units, 4.0)
    lines = 0
    for segment in ("" if text is None else str(text)).split("\n"):
        lines += max(1, math.ceil(_text_units(segment) / usable))
    return max(1, lines)


def _col_units(ws, column: int) -> float:
    """Usable width of a single column, in character units."""
    width = ws.column_dimensions[get_column_letter(column)].width
    return max(float(width) if width else 8.43, 4.0)


def _span_units(ws, first_col: int, last_col: int) -> float:
    """Usable width of a merged row span, in character units."""
    return max(sum(_col_units(ws, col) for col in range(first_col, last_col + 1)) - 2.0, 4.0)


def _fit_row(
    ws,
    row: int,
    spans: list[tuple[object, float]],
    *,
    font_size: float = 10.0,
    minimum: float = MIN_ROW,
) -> None:
    """Grow `row` until every listed cell shows its wrapped text in full."""
    lines = max(_lines_needed(text, units) for text, units in spans)
    ws.row_dimensions[row].height = round(max(minimum, lines * font_size * LINE_FACTOR + ROW_PAD), 1)


def _merge_text(ws, row: int, text: str, ncols: int, *, font, fill=None, min_height=MIN_ROW, align=None) -> None:
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=ncols)
    cell = ws.cell(row=row, column=1, value=text)
    cell.font = font
    cell.alignment = align or Alignment(horizontal="left", vertical="center", wrap_text=True)
    if fill:
        for col in range(1, ncols + 1):
            ws.cell(row=row, column=col).fill = _fill(fill)
    _fit_row(ws, row, [(text, _span_units(ws, 1, ncols))], font_size=font.sz or 10, minimum=min_height)


def _legend_entries(ws, ncols: int, entries: list[tuple[str, str, str]] | None = None) -> list[tuple[str, str, str]]:
    """Legend cells; the long hint is trimmed when the column cannot hold it."""
    source = entries or LEGEND
    narrow = any(_col_units(ws, col) - 1.5 < 12 for col in range(1, ncols + 1))
    chosen = [(label.split("（")[0], fill, color) for label, fill, color in source] if narrow else source
    return chosen[:ncols]


def _build_table(
    ws,
    table: TableSpec,
    start_row: int,
    tokens: dict[str, int],
    output: bool = False,
) -> int:
    """Write one table starting at `start_row`; return the row after it."""
    last_col = max(len(table.headers), 1)
    caption_value = ("▸ " + table.caption) if output else table.caption
    caption = ws.cell(row=start_row, column=1, value=caption_value)
    caption.font = SECTION_FONT
    caption.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
    if last_col > 1:
        ws.merge_cells(start_row=start_row, start_column=1, end_row=start_row, end_column=last_col)
    _fit_row(
        ws,
        start_row,
        [(caption_value, _span_units(ws, 1, last_col))],
        font_size=SECTION_FONT.sz or 11,
        minimum=20,
    )

    header_row = start_row + 1
    for idx, text in enumerate(table.headers, start=1):
        cell = ws.cell(row=header_row, column=idx, value=text)
        cell.font = HEADER_FONT
        cell.fill = _fill(BLUE)
        cell.border = OUTPUT_HEAD_BORDER if (idx - 1) in table.result_cols else BORDER
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    _fit_row(
        ws,
        header_row,
        [(text, _col_units(ws, idx) - 1.5) for idx, text in enumerate(table.headers, start=1)],
        font_size=HEADER_FONT.sz or 10,
        minimum=26,
    )

    for offset, row_values in enumerate(table.rows):
        row = header_row + 1 + offset
        spans: list[tuple[object, float]] = []
        for col in range(last_col):
            value = row_values[col] if col < len(row_values) else None
            formula = table.formulas.get(col)
            if isinstance(formula, list):
                formula = formula[offset]
            if formula is not None:
                value = str(formula).format(r=row, **tokens)
            cell = ws.cell(row=row, column=col + 1, value=value)
            cell.alignment = Alignment(vertical="center", wrap_text=True)
            if col in table.fmts:
                cell.number_format = table.fmts[col]
            if col in table.input_cols:
                cell.font = BODY_FONT
                cell.border = BORDER
                cell.fill = _fill(YELLOW_LIGHT)
            elif col in table.result_cols:
                cell.font = OUTPUT_FONT
                cell.border = OUTPUT_BORDER
                cell.fill = _fill(OUTPUT_FILL)
            else:
                cell.font = BODY_FONT
                cell.border = BORDER
                cell.fill = _fill(GREY)
            # Formulas are sized on what Excel actually paints, not on the template.
            spans.append((value if formula is None else "", _col_units(ws, col + 1) - 1.5))
        _fit_row(ws, row, spans, font_size=BODY_FONT.sz or 10, minimum=MIN_ROW)

    last_row = header_row + len(table.rows)
    for col in sorted(table.merge_cols):
        _merge_runs(ws, col + 1, header_row + 1, last_row)
    return last_row + 2


def _merge_runs(ws, column: int, first_row: int, last_row: int) -> None:
    """Merge consecutive identical values in one column, top-aligned like Excel does."""
    run_start = first_row
    for row in range(first_row, last_row + 2):
        current = ws.cell(row=run_start, column=column).value
        nxt = ws.cell(row=row, column=column).value if row <= last_row else None
        if row <= last_row and nxt == current and current not in (None, ""):
            continue
        if row - run_start > 1:
            for merged_row in range(run_start, row):
                cell = ws.cell(row=merged_row, column=column)
                cell.alignment = Alignment(
                    horizontal="center", vertical="center", wrap_text=True
                )
            ws.merge_cells(
                start_row=run_start,
                start_column=column,
                end_row=row - 1,
                end_column=column,
            )
        run_start = row


def build(spec: ExampleSpec) -> Path:
    wb = Workbook()
    wb.calculation.fullCalcOnLoad = True
    ws = wb.active
    ws.title = spec.sheet
    ncols = max(len(t.headers) for t in spec.tables)
    # Column widths first: the row-height fitting below measures against them.
    for idx, width in enumerate(spec.widths[:ncols], start=1):
        ws.column_dimensions[get_column_letter(idx)].width = width

    _merge_text(ws, 1, spec.title, ncols, font=TITLE_FONT, fill=NAVY, min_height=30)
    _merge_text(
        ws,
        2,
        f"场景：{spec.scene}　|　对应功能：{spec.key}　|　改黄色格子的数字，蓝色结果会自动重算",
        ncols,
        font=SCENE_FONT,
        align=Alignment(horizontal="left", vertical="center", wrap_text=True),
    )
    _merge_text(ws, 3, spec.intro, ncols, font=BODY_FONT, fill=ORANGE_LIGHT, min_height=26)

    entries = _legend_entries(ws, ncols)
    for idx, (label, fill, color) in enumerate(entries, start=1):
        cell = ws.cell(row=4, column=idx, value=label)
        cell.font = Font(name=FONT, size=9, bold=True, color=color)
        cell.fill = _fill(fill)
        cell.border = BORDER
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    _fit_row(
        ws,
        4,
        [(label, _col_units(ws, idx) - 1.5) for idx, (label, _, _) in enumerate(entries, start=1)],
        font_size=9,
        minimum=18,
    )

    tokens: dict[str, int] = _table_tokens(spec)
    row = 6
    for table in spec.tables:
        row = _build_table(ws, table, row, tokens, output=bool(table.result_cols))

    why_row = row + 1
    _merge_text(ws, why_row, "为什么这样写 / Why it works", ncols, font=WHY_HEAD_FONT, fill=PURPLE_LIGHT, min_height=22)
    for offset, text in enumerate(spec.why):
        _merge_text(
            ws,
            why_row + 1 + offset,
            f"{offset + 1}. {text}",
            ncols,
            font=WHY_FONT,
            fill=PURPLE_LIGHT,
            min_height=20,
        )
    footer_row = why_row + len(spec.why) + 2
    _merge_text(ws, footer_row, spec.footer, ncols, font=NOTE_FONT, min_height=18)

    ws.freeze_panes = "A6"
    ws.sheet_view.showGridLines = False
    ws.sheet_properties.tabColor = TAB_OUTPUT

    OUT_DIR.mkdir(parents=True, exist_ok=True)
    path = OUT_DIR / f"{spec.key}.xlsx"
    wb.save(path)
    return path


def _table_tokens(spec: ExampleSpec) -> dict[str, int]:
    """Header row, first data row and last data row of every table.

    Formulas in later tables use {h0}/{d0}/{e0} so a table can be moved
    without retyping any reference.
    """
    tokens: dict[str, int] = {}
    row = 6
    for index, table in enumerate(spec.tables):
        header = row + 1
        tokens[f"h{index}"] = header
        tokens[f"d{index}"] = header + 1
        tokens[f"e{index}"] = header + len(table.rows)
        row = header + len(table.rows) + 2
    return tokens


# --------------------------------------------------------------------------
# formula examples
# --------------------------------------------------------------------------
SPECS: list[ExampleSpec] = []


def _add(spec: ExampleSpec) -> None:
    SPECS.append(spec)


_add(
    ExampleSpec(
        key="SUM",
        sheet="SUM 案例",
        title="SUM：把三个班的月考成绩加总",
        scene="学校",
        intro=(
            "成绩表按班级一行、科目一列记录。先用 SUM 算出每个班的三科总分，"
            "再用同一函数把各班总分汇总成年级总分——两处都是 SUM，写法却不一样。"
        ),
        tables=[
            TableSpec(
                caption="月考成绩（黄色格子可改，蓝色格子是公式）",
                headers=["班级", "语文", "数学", "英语", "三科合计"],
                rows=[
                    ["高一(1)班", 82, 91, 78],
                    ["高一(2)班", 79, 88, 84],
                    ["高一(3)班", 91, 93, 87],
                    ["高一(4)班", 68, 75, 72],
                    ["高一(5)班", 85, 82, 90],
                ],
                formulas={4: "=SUM(B{r}:D{r})"},
                input_cols={1, 2, 3},
                result_cols={4},
            ),
            TableSpec(
                caption="年级汇总（横向区域 → 纵向区域，都用 SUM）",
                headers=["科目", "年级总分", "年级平均分"],
                rows=[["语文"], ["数学"], ["英语"]],
                formulas={
                    1: ["=SUM(B{d0}:B{e0})", "=SUM(C{d0}:C{e0})", "=SUM(D{d0}:D{e0})"],
                    2: ["=AVERAGE(B{d0}:B{e0})", "=AVERAGE(C{d0}:C{e0})", "=AVERAGE(D{d0}:D{e0})"],
                },
                fmts={1: INT, 2: DEC2},
                result_cols={1, 2},
            ),
        ],
        why=[
            "SUM(B8:D8) 只认一个连续区域；区域里混进文本会被自动忽略，不会报错，所以成绩表夹“缺考”两个字也不会把公式整坏。",
            "横向求和后再纵向汇总最安全：先 E8 = SUM(B8:D8) 得到每班总分，再用 =SUM(E8:E12) 汇总，不要重复加一遍科目列。",
            "空白单元格按 0 处理，所以期中没考的班级不会影响总分——这一点与 AVERAGE 不同，平均值会把空行排除在分母外。",
            "如果区域跨到其他工作表，写成 =SUM('3月'!B2:D2)，工作表名带空格时一定要加单引号。",
        ],
        widths=[16, 10, 10, 10, 14, 14],
    )
)

_add(
    ExampleSpec(
        key="AVERAGE",
        sheet="AVERAGE 案例",
        title="AVERAGE：三条产线的平均节拍",
        scene="生产",
        intro=(
            "车间对每条产线各测 4 件产品的加工节拍（秒）。平均节拍超过 45 秒就要停机调机，"
            "用 AVERAGE 算均值，再用 IF 把结论写在同一行。"
        ),
        tables=[
            TableSpec(
                caption="产线节拍测量记录（秒）",
                headers=["产线", "第1件", "第2件", "第3件", "第4件", "平均节拍", "判定"],
                rows=[
                    ["A 线 · 冲压", 42, 44, 41, 43],
                    ["B 线 · 注塑", 51, 49, 53, 50],
                    ["C 线 · 装配", 38, 40, 39, 41],
                    ["D 线 · 包装", 47, 46, 48, 45],
                ],
                formulas={5: "=AVERAGE(B{r}:E{r})", 6: '=IF(F{r}<=45,"达标","需调机")'},
                fmts={5: DEC2},
                input_cols={1, 2, 3, 4},
                result_cols={5, 6},
            ),
            TableSpec(
                caption="全厂平均（对比：含文本的列会被自动跳过）",
                headers=["统计口径", "数值"],
                rows=[["全部产线平均节拍"], ["最快产线平均节拍"], ["最慢产线平均节拍"]],
                formulas={
                    1: [
                        "=AVERAGE(F{d0}:F{e0})",
                        "=MIN(F{d0}:F{e0})",
                        "=MAX(F{d0}:F{e0})",
                    ]
                },
                fmts={1: DEC2},
                result_cols={1},
            ),
        ],
        why=[
            "AVERAGE 的分母只算数值单元格：某天停机没测，把节拍留空（而不是写 0），平均值才不会被拉低。",
            "把停机写成 0 是最常见的误用——0 是一个合法的测量值，会直接把平均节拍算小，看起来“效率变高”，实际掩盖了停机。",
            "只要条件平均（比如只算 A 线）就换 AVERAGEIF：=AVERAGEIF(A:A,\"A 线 · 冲压\",F:F)。",
            "平均值容易被单个异常值带偏，产线节拍建议同时看 MAX/MIN；F 列已经是公式，再对 F 列取平均就是“平均的平均”，口径要想清楚。",
        ],
        widths=[18, 10, 10, 10, 10, 12, 12],
    )
)

_add(
    ExampleSpec(
        key="IF",
        sheet="IF 案例",
        title="IF：按期末成绩自动判定及格与补考",
        scene="学校",
        intro=(
            "班主任把 60 分作为及格线：≥60 判“及格”，否则“不及格”并标记需要补考。"
            "两条判定都只看 C 列，成绩一改，结论立刻跟着变。"
        ),
        tables=[
            TableSpec(
                caption="期末成绩登记（C 列是唯一输入，D、E 两列都是 IF）",
                headers=["学号", "姓名", "期末成绩", "判定", "是否需要补考"],
                rows=[
                    ["S2026001", "张明", 58],
                    ["S2026002", "李静", 76],
                    ["S2026003", "王强", 60],
                    ["S2026004", "赵敏", 89],
                    ["S2026005", "陈晨", 45],
                    ["S2026006", "周涛", 60],
                ],
                formulas={
                    3: '=IF(C{r}>=60,"及格","不及格")',
                    4: '=IF(C{r}<60,"是","否")',
                },
                input_cols={2},
                result_cols={3, 4},
            ),
            TableSpec(
                caption="核对：边界值 60 分必须判及格",
                headers=["分数", "判定"],
                rows=[[59], [60], [61]],
                formulas={1: '=IF(A{r}>=60,"及格","不及格")'},
                result_cols={1},
            ),
        ],
        why=[
            "IF 的三个参数依次是：条件、条件成立时返回什么、不成立时返回什么。条件本身就是一个完整表达式，如 C2>=60。",
            "要返回文字必须加英文双引号 \"及格\"；写成中文引号、或者要返回数字却加了引号（变成文本），都会让后续求和统计失效。",
            "边界要想清楚：>=60 表示 60 分也算及格，60 分以上才及格就写 >60。本表第 3、6 行专门用 60 分做验证。",
            "多层判定不要嵌套成 IF(IF(IF(...)))，三层以上换 IFS：=IFS(C8>=90,\"优秀\",C8>=60,\"及格\",TRUE,\"不及格\")，从上往下第一个成立的条件生效。",
        ],
        widths=[12, 10, 12, 12, 14],
    )
)

_add(
    ExampleSpec(
        key="VLOOKUP",
        sheet="VLOOKUP 案例",
        title="VLOOKUP：用商品编码查出名称和单价",
        scene="商业",
        intro=(
            "开单时只输入商品编码，商品名称和单价由 VLOOKUP 从上面的价目表带出。"
            "价目表有 6 个编码，开单区的编码必须能在第一列找到，否则返回 #N/A。"
        ),
        tables=[
            TableSpec(
                caption="商品价目表（查找区域，编码必须在第一列）",
                headers=["商品编码", "商品名称", "规格", "单价"],
                rows=[
                    ["P-1001", "A4 复印纸", "500 张/包", 21.5],
                    ["P-1003", "中性笔 0.5mm", "12 支/盒", 18.0],
                    ["P-1005", "文件盒", "加厚 A4", 12.8],
                    ["P-1009", "订书机", "标准型", 35.0],
                    ["P-1012", "白板笔", "黑/蓝/红", 9.9],
                    ["P-1015", "标签纸", "100 张/包", 6.5],
                ],
                fmts={3: MONEY},
                input_cols={0, 1, 2, 3},
            ),
            TableSpec(
                caption="开单区（只填 A 列编码和 D 列数量）",
                headers=["商品编码", "商品名称", "单价", "数量", "金额"],
                rows=[["P-1003", None, None, 4], ["P-1009", None, None, 2], ["P-1001", None, None, 12], ["P-1012", None, None, 6]],
                formulas={
                    1: "=VLOOKUP(A{r},$A${d0}:$D${e0},2,FALSE)",
                    2: "=VLOOKUP(A{r},$A${d0}:$D${e0},3,FALSE)",
                    4: "=C{r}*D{r}",
                },
                fmts={2: MONEY, 4: MONEY},
                input_cols={0, 3},
                result_cols={1, 2, 4},
            ),
        ],
        why=[
            "四个参数：找什么（A 列编码）、在哪找（$A$8:$D$13，用 $ 锁死，往下拖不会跑偏）、返回第几列（从查找区域第一列数起，名称是第 2 列、单价是第 3 列）、精确还是近似（FALSE / 0 表示精确匹配，日常必须写 FALSE）。",
            "VLOOKUP 只能往右查：查找值必须位于区域第一列。想拿编码左边的数据，用 XLOOKUP 或 INDEX+MATCH。",
            "找不到就返回 #N/A，这是正确行为，不要用 IFERROR 直接把错误吞成空白——先把编码对齐，再考虑容错（见 IFERROR 案例）。",
            "整列引用 $A:$D 也能用，但会拖慢大表格；限定到实际最后一行更快，也不会把表尾合计行当成商品。",
        ],
        widths=[16, 16, 14, 10, 12],
    )
)

_add(
    ExampleSpec(
        key="SUMIF",
        sheet="SUMIF 案例",
        title="SUMIF：按科目汇总本月报销金额",
        scene="会计",
        intro=(
            "流水账一行一笔，同一个科目会重复出现很多次。用 SUMIF 一次算出差旅费、办公费、业务招待费各多少钱，"
            "顺手用 COUNTIF 数出每个科目有多少笔。"
        ),
        tables=[
            TableSpec(
                caption="本月费用报销流水（B 列科目、D 列金额）",
                headers=["日期", "科目", "部门", "金额"],
                rows=[
                    ["2026-12-02", "差旅费", "销售部", 1860.0],
                    ["2026-12-03", "办公费", "行政部", 320.5],
                    ["2026-12-05", "差旅费", "技术部", 2480.0],
                    ["2026-12-08", "业务招待费", "销售部", 960.0],
                    ["2026-12-11", "办公费", "财务部", 128.0],
                    ["2026-12-15", "差旅费", "销售部", 730.0],
                    ["2026-12-18", "业务招待费", "总经理室", 1520.0],
                    ["2026-12-22", "办公费", "技术部", 458.9],
                    ["2026-12-25", "差旅费", "行政部", 1120.0],
                    ["2026-12-28", "培训费", "人事部", 3600.0],
                ],
                fmts={3: MONEY},
                input_cols={0, 1, 2, 3},
            ),
            TableSpec(
                caption="按科目汇总（A 列写科目名，B、C 列自动算）",
                headers=["科目", "报销合计", "笔数", "单笔平均"],
                rows=[["差旅费"], ["办公费"], ["业务招待费"], ["培训费"]],
                formulas={
                    1: "=SUMIF($B${d0}:$B${e0},A{r},$D${d0}:$D${e0})",
                    2: "=COUNTIF($B${d0}:$B${e0},A{r})",
                    3: "=IFERROR(B{r}/C{r},0)",
                },
                fmts={1: MONEY, 3: MONEY},
                result_cols={1, 2, 3},
            ),
        ],
        why=[
            "三个参数：条件区域（$B$8:$B$17 科目列）、条件（A21 这个科目名）、求和区域（$D$8:$D$17 金额列）。",
            "条件区域和求和区域必须高度一致，而且都要用 $ 锁死；只锁一半，往右拖时求和区域会整体偏移，数字看起来对、实际错。",
            "条件是数字比较时要加引号写字符串，如 \">1000\"；引用单元格则写成 \">\"&A20，不能写成 \">A20\"。",
            "SUMIF 只有一组条件；要同时限制“部门 = 销售部 且 金额 > 1000”，换 SUMIFS（本软件里也有这张卡）。",
        ],
        widths=[14, 16, 12, 12],
    )
)

_add(
    ExampleSpec(
        key="COUNTIF",
        sheet="COUNTIF 案例",
        title="COUNTIF：统计各班缺勤与优秀人次",
        scene="学校",
        intro=(
            "年级组把 12 名学生的出勤状态记在一列里。COUNTIF 一边数“缺勤”多少人，一边数每个班交上来多少条记录，"
            "条件是文字就写文字，是数字比较就加引号。"
        ),
        tables=[
            TableSpec(
                caption="出勤登记表（C 列状态：出勤 / 迟到 / 缺勤 / 请假）",
                headers=["班级", "姓名", "出勤状态"],
                rows=[
                    ["高一(1)班", "张明", "出勤"],
                    ["高一(1)班", "李静", "迟到"],
                    ["高一(1)班", "王强", "缺勤"],
                    ["高一(2)班", "赵敏", "出勤"],
                    ["高一(2)班", "陈晨", "请假"],
                    ["高一(2)班", "周涛", "缺勤"],
                    ["高一(3)班", "孙悦", "出勤"],
                    ["高一(3)班", "吴磊", "出勤"],
                    ["高一(3)班", "郑楠", "迟到"],
                    ["高一(1)班", "冯雪", "出勤"],
                ],
                input_cols={0, 1, 2},
            ),
            TableSpec(
                caption="按状态统计人次",
                headers=["状态", "人次"],
                rows=[["出勤"], ["迟到"], ["缺勤"], ["请假"]],
                formulas={1: "=COUNTIF($C${d0}:$C${e0},A{r})"},
                result_cols={1},
            ),
            TableSpec(
                caption="按班级统计记录数（同一个 COUNTIF，只换条件区域）",
                headers=["班级", "记录数"],
                rows=[["高一(1)班"], ["高一(2)班"], ["高一(3)班"]],
                formulas={1: "=COUNTIF($A${d0}:$A${e0},A{r})"},
                result_cols={1},
            ),
        ],
        why=[
            "COUNTIF 只有两个参数：在哪数、数什么。数文字直接写 A 列的“缺勤”，无需引号（因为引用了单元格）。",
            "数字条件必须写成字符串：\">90\"、\"<=100\"、\"<>\"&\"\"；直接写 >90 会被当成文本，统计结果为 0。",
            "支持通配符：\"*缺*\" 能同时数到“缺勤”和“缺席”，\"?明\" 匹配“张明”“李明”。",
            "COUNTIF 不区分大小写，也不能跨工作表整列引用之外的动态区域；多条件计数用 COUNTIFS 或 COUNTUNIQUE 卡片。",
        ],
        widths=[14, 16, 14],
    )
)

_add(
    ExampleSpec(
        key="LEFT",
        sheet="LEFT 案例",
        title="LEFT / MID / RIGHT：从订单号拆出年份和区域",
        scene="商业",
        intro=(
            "订单号 2026SH0087 由「年份(4) + 区域(2) + 流水(4)」拼成。用 LEFT 取年份、MID 取区域、RIGHT 取流水，"
            "拆开之后才能按区域汇总销售额。"
        ),
        tables=[
            TableSpec(
                caption="订单台账（A 列订单号是文本，前 4 位固定为年份）",
                headers=["订单号", "年份", "区域代码", "流水号", "下单金额"],
                rows=[
                    ["2026SH0087", "", "", "", 12800.0],
                    ["2026BJ0042", "", "", "", 8600.0],
                    ["2025GZ0113", "", "", "", 4300.0],
                    ["2026SH0104", "", "", "", 21500.0],
                    ["2026SZ0066", "", "", "", 7400.0],
                    ["2025BJ0091", "", "", "", 9800.0],
                ],
                formulas={
                    1: "=LEFT(A{r},4)",
                    2: "=MID(A{r},5,2)",
                    3: "=RIGHT(A{r},4)",
                },
                fmts={4: MONEY},
                input_cols={0, 4},
                result_cols={1, 2, 3},
            ),
            TableSpec(
                caption="拆开后按区域汇总（说明为什么要拆列）",
                headers=["区域代码", "订单数", "金额合计"],
                rows=[["SH"], ["BJ"], ["GZ"], ["SZ"]],
                formulas={
                    1: "=COUNTIF($C${d0}:$C${e0},A{r})",
                    2: "=SUMIF($C${d0}:$C${e0},A{r},$E${d0}:$E${e0})",
                },
                fmts={2: MONEY},
                result_cols={1, 2},
            ),
        ],
        why=[
            "LEFT(文本, 字符数) 从左边截，RIGHT 从右边截，MID(文本, 起始位置, 字符数) 从指定位置截——位置从 1 开始数。",
            "截出来的一定是文本：想参与加减或比较大小，外面再套 VALUE 或做 *1，否则会出现“看起来是数字却算不出来”的情况。",
            "如果订单号是“日期格式”而不是纯文本，先 TEXT(A8,\"yyyymmdd\") 转成固定宽度字符串，再截取才稳定。",
            "截取长度依赖编码规则：只要编码位数变化（比如年份从 4 位改成 2 位），公式就要跟着改。规则不固定时，用 FIND 定位分隔符更稳。",
        ],
        widths=[16, 10, 12, 12, 14],
    )
)

_add(
    ExampleSpec(
        key="IFERROR",
        sheet="IFERROR 案例",
        title="IFERROR：查不到供应商时不留 #N/A",
        scene="会计",
        intro=(
            "付款清单要带上供应商的付款条件，但新供应商还没建档。VLOOKUP 找不到会显示 #N/A，"
            "用 IFERROR 换成“未建档”，表格就能直接打印给业务。"
        ),
        tables=[
            TableSpec(
                caption="供应商档案（只有 4 家已建档）",
                headers=["编码", "供应商", "付款条件"],
                rows=[
                    ["S-01", "晨光文具", "月结 30 天"],
                    ["S-02", "华南纸业", "月结 60 天"],
                    ["S-03", "恒信物流", "预付 30%"],
                    ["S-04", "金桥电子", "月结 45 天"],
                ],
                input_cols={0, 1, 2},
            ),
            TableSpec(
                caption="付款清单（S-09 未建档，IFERROR 兜住）",
                headers=["编码", "供应商", "付款条件", "付款金额"],
                rows=[
                    ["S-01", None, None, 5280.0],
                    ["S-02", None, None, 12640.0],
                    ["S-09", None, None, 860.0],
                    ["S-04", None, None, 4300.0],
                    ["S-12", None, None, 2150.0],
                ],
                formulas={
                    1: '=IFERROR(VLOOKUP(A{r},$A${d0}:$C${e0},2,FALSE),"未建档")',
                    2: '=IFERROR(VLOOKUP(A{r},$A${d0}:$C${e0},3,FALSE),"未建档")',
                },
                fmts={3: MONEY},
                input_cols={0, 3},
                result_cols={1, 2},
            ),
        ],
        why=[
            "IFERROR(要保护的公式, 出错时显示什么) 只做一件事：把任何错误值换成替代值。这里替代值是文字“未建档”。",
            "替代值写成 \"\" 会让单元格看起来是空的，但 IFERROR 返回的空字符串仍算“有内容”，用 COUNTBLANK 统计不到它，后续 COUNTA 会算进去。",
            "IFERROR 会把所有错误一起吃下去，包括你写错列号引发的 #REF!、拼错函数名的 #NAME?。所以先让公式“报错报对”，再决定要不要容错。",
            "只想处理“找不到”这一种情况，用 IFNA（Excel 2013+）：格式错误依然会暴露出来，排查更快。",
        ],
        widths=[12, 16, 16, 14],
    )
)


_add(
    ExampleSpec(
        key="COUNT",
        sheet="COUNT 案例",
        title="COUNT：数出真正参加考试的人数",
        scene="学校",
        intro=(
            "选课名单里有人缺考，名单上写着“缺考”两个字。COUNT 只数数字，"
            "所以缺考的人不会被算进分母，和 COUNTA 的结果一对比就能看出差别。"
        ),
        tables=[
            TableSpec(
                caption="选修课成绩登记（缺考一格写的是文字）",
                headers=["学号", "姓名", "成绩"],
                rows=[
                    ["S2026001", "张明", 82],
                    ["S2026002", "李静", "缺考"],
                    ["S2026003", "王强", 67],
                    ["S2026004", "赵敏", 91],
                    ["S2026005", "陈晨", ""],
                    ["S2026006", "周涛", 74],
                ],
                input_cols={2},
            ),
            TableSpec(
                caption="两种计数口径对比",
                headers=["统计口径", "结果", "说明"],
                rows=[
                    ["参加考试人数（COUNT）", None, "只数数字"],
                    ["名单总人数（COUNTA）", None, "数所有非空"],
                    ["缺考人数（COUNTIF）", None, "数“缺考”文字"],
                ],
                formulas={
                    1: [
                        "=COUNT($C${d0}:$C${e0})",
                        "=COUNTA($B${d0}:$B${e0})",
                        '=COUNTIF($C${d0}:$C${e0},"缺考")',
                    ]
                },
                result_cols={1},
            ),
        ],
        why=[
            "COUNT 只统计数字，文字（含“缺考”）和空白都不算，所以它得到的正好是“真正有成绩的人数”。",
            "COUNTA 数所有非空单元格，包括文字和错误值；两者相差 2，说明有 1 人缺考、1 人成绩还没录。",
            "空白单元格和写“0”完全不同：成绩 0 分会被 COUNT 计入，空白不会。录入时不要用 0 代替空缺。",
            "条件计数（数“缺考”几个）要用 COUNTIF；COUNT 只接受一个区域或数值列表。",
        ],
        widths=[26, 12, 12],
    )
)

_add(
    ExampleSpec(
        key="COUNTA",
        sheet="COUNTA 案例",
        title="COUNTA：报名表里到底填了多少人",
        scene="学校",
        intro=(
            "社团报名表从系统导出，后面几行是空行。COUNTA 统计非空单元格，"
            "正好用来判断“这张表填到第几行”，也是很多公式里定位数据末尾的常用手段。"
        ),
        tables=[
            TableSpec(
                caption="社团报名表（E 列是备注，大多为空）",
                headers=["序号", "姓名", "班级", "报名项目", "备注"],
                rows=[
                    [1, "张明", "高一(1)班", "篮球", "队长"],
                    [2, "李静", "高一(2)班", "合唱", ""],
                    [3, "王强", "高一(1)班", "篮球", ""],
                    [4, "", "", "", ""],
                    [5, "", "", "", ""],
                ],
                input_cols={1, 2, 3, 4},
            ),
            TableSpec(
                caption="报名情况统计",
                headers=["统计项", "结果"],
                rows=[["实际报名人数"], ["已写备注人数"], ["统计列（姓名）最后一个非空行号"]],
                formulas={
                    1: [
                        "=COUNTA($B${d0}:$B${e0})",
                        "=COUNTA($E${d0}:$E${e0})",
                        "=COUNTA($B${d0}:$B${e0})+{d0}-1",
                    ]
                },
                result_cols={1},
            ),
        ],
        why=[
            "COUNTA 数的是“非空”，空格子不算，但写了一个空格的格子算——所以从网页复制来的数据要先 TRIM 再统计。",
            "COUNTA(区域) 可以直接当行号用：数据从第 8 行开始、共 3 条，最后一条就在 8+3-1=10 行。",
            "COUNTA 会把公式返回的空字符串 \"\" 也算成非空，这与肉眼看到的“空白”不一致，排查时要留意。",
            "只数数字用 COUNT，只数满足条件的用 COUNTIF；COUNTA 是最粗的“有没有填”。",
        ],
        widths=[30, 12],
    )
)

_add(
    ExampleSpec(
        key="MAX",
        sheet="MAX 案例",
        title="MAX：找出本月最高的设备温度",
        scene="生产",
        intro=(
            "四台设备每天记录一次温度，安全上限是 80℃。MAX 找全月峰值，"
            "再用 IF 判断哪台设备需要复查，比人眼扫一遍可靠。"
        ),
        tables=[
            TableSpec(
                caption="设备温度记录（℃，5 天）",
                headers=["设备", "周一", "周二", "周三", "周四", "周五", "本月峰值", "判定"],
                rows=[
                    ["1 号注塑机", 72, 75, 78, 74, 76],
                    ["2 号注塑机", 81, 79, 83, 80, 78],
                    ["3 号挤出机", 65, 68, 70, 66, 69],
                    ["4 号空压机", 88, 90, 86, 89, 87],
                ],
                formulas={
                    6: "=MAX(B{r}:F{r})",
                    7: '=IF(G{r}>80,"超限，需复查","正常")',
                },
                input_cols={1, 2, 3, 4, 5},
                result_cols={6, 7},
            ),
            TableSpec(
                caption="全厂汇总",
                headers=["指标", "数值", "对应设备"],
                rows=[["全厂最高温度"]],
                formulas={
                    1: ["=MAX(G{d0}:G{e0})"],
                    2: ["=INDEX($A${d0}:$A${e0},MATCH(B{r},$G${d0}:$G${e0},0))"],
                },
                fmts={1: DEC2},
                result_cols={1, 2},
            ),
        ],
        why=[
            "MAX 忽略文本和空白，直接给出最大值；如果整列都是文本，MAX 返回 0，而不是报错——这是最容易误判的地方。",
            "峰值要和阈值一起看：MAX 只回答“最高多少”，判断超限还要配 IF 或条件格式。",
            "想找出峰值属于哪台设备，用 INDEX+MATCH 反查（见下方“对应设备”列），不要靠肉眼比对。",
            "MAX 与 MAXIFS 不同：要按车间/班次取最大值时用 MAXIFS（Excel 2019+）。",
        ],
        widths=[16, 8, 8, 8, 8, 8, 12, 16],
    )
)

_add(
    ExampleSpec(
        key="MIN",
        sheet="MIN 案例",
        title="MIN：安全库存还差多少才该补货",
        scene="生产",
        intro=(
            "仓库每个物料都有安全库存。MIN 找出最紧张的那个物料，"
            "再和当前库存比较，就知道谁最先需要下单。"
        ),
        tables=[
            TableSpec(
                caption="物料库存（黄色是手工填写的当前库存）",
                headers=["物料", "当前库存", "安全库存", "缺口", "状态"],
                rows=[
                    ["M-1001 轴承", 320, 200],
                    ["M-1002 密封圈", 85, 150],
                    ["M-1003 润滑油", 12, 40],
                    ["M-1004 皮带", 460, 300],
                ],
                formulas={
                    3: "=C{r}-B{r}",
                    4: '=IF(D{r}<0,"低于安全库存","充足")',
                },
                input_cols={1, 2},
                result_cols={3, 4},
            ),
            TableSpec(
                caption="汇总",
                headers=["指标", "数值"],
                rows=[["最紧张物料的缺口"], ["全仓最小库存量"], ["缺口合计"]],
                formulas={1: ["=MIN(D{d0}:D{e0})", "=MIN(B{d0}:B{e0})", "=SUM(D{d0}:D{e0})"]},
                result_cols={1},
            ),
        ],
        why=[
            "MIN 与 MAX 一样忽略文本；如果所有单元格都是文本，MIN 返回 0，容易被误读为“库存为零”。",
            "缺口 = 安全库存 − 当前库存，负数表示已经低于安全线，本表用 IF 直接给出文字结论。",
            "“最紧张”用 MIN(D 列) 得到的是最大缺口，不是最小库存——口径不同结论不同，写公式前先想清楚要比什么。",
            "要按仓库或类别取最小值，用 MINIFS（Excel 2019+）。",
        ],
        widths=[18, 12, 12, 10, 16],
    )
)


_add(
    ExampleSpec(
        key="XLOOKUP",
        sheet="XLOOKUP 案例",
        title="XLOOKUP：既能向右查，也能向左查",
        scene="商业",
        intro=(
            "销售要按「商品名称」反查编码——编码在名称左边，VLOOKUP 做不到。"
            "XLOOKUP 只要给查找列和返回列，方向随便。"
        ),
        tables=[
            TableSpec(
                caption="商品档案（编码在左、名称在中、单价在右）",
                headers=["商品编码", "商品名称", "规格", "单价", "库存"],
                rows=[
                    ["P-2001", "文件夹", "A4 双强力", 8.5, 320],
                    ["P-2002", "按动中性笔", "0.5mm 黑", 3.2, 860],
                    ["P-2003", "计算器", "12 位", 45.0, 96],
                    ["P-2004", "订书钉", "24/6 通用", 1.8, 1500],
                    ["P-2005", "便签纸", "76×76mm", 2.6, 640],
                ],
                fmts={3: MONEY},
                input_cols={0, 1, 2, 3, 4},
            ),
            TableSpec(
                caption="按名称反查（查找列在右，返回列在左）",
                headers=["商品名称", "商品编码", "单价", "库存"],
                rows=[["计算器"], ["便签纸"], ["订书钉"], ["打印纸"]],
                formulas={
                    1: '=XLOOKUP(A{r},$B${d0}:$B${e0},$A${d0}:$A${e0},"未找到")',
                    2: '=XLOOKUP(A{r},$B${d0}:$B${e0},$D${d0}:$D${e0},"未找到")',
                    3: '=XLOOKUP(A{r},$B${d0}:$B${e0},$E${d0}:$E${e0},"未找到")',
                },
                fmts={2: MONEY},
                input_cols={0},
                result_cols={1, 2, 3},
            ),
        ],
        why=[
            "XLOOKUP(找什么, 在哪一列找, 返回哪一列, 找不到显示什么) —— 只有 4 个参数，没有“第几列”这种脆弱写法，中间插一列也不影响结果。",
            "查找列和返回列各自独立，所以能向左查、也能一次返回多列（把返回列写成 C:E 就横向溢出）。",
            "第 4 参数是找不到时的默认值，比外面再包一层 IFERROR 更直接；本表把“打印纸”显示为“未找到”。",
            "XLOOKUP 需要 Excel 2021 / Microsoft 365；老版本用 INDEX+MATCH 代替（见 INDEX_MATCH 案例）。",
        ],
        widths=[16, 14, 12, 10, 8],
    )
)

_add(
    ExampleSpec(
        key="MULTILOOKUP",
        sheet="MULTILOOKUP 案例",
        title="MULTILOOKUP：两个条件一起定位标准工时",
        scene="生产",
        intro=(
            "工艺表按「产线 + 工序」记录标准工时，单一条件会查到多条。"
            "用连接符把两个条件拼成一个键，再配合 XLOOKUP / INDEX+MATCH，就能唯一定位。"
        ),
        tables=[
            TableSpec(
                caption="工艺标准工时表",
                headers=["产线", "工序", "标准工时(分)", "工时单价"],
                rows=[
                    ["A 线", "冲压", 1.8, 2.4],
                    ["A 线", "焊接", 2.6, 2.8],
                    ["B 线", "冲压", 1.5, 2.2],
                    ["B 线", "装配", 4.2, 3.0],
                    ["C 线", "装配", 3.8, 3.0],
                    ["C 线", "包装", 1.2, 1.9],
                ],
                fmts={2: DEC2, 3: DEC2},
                input_cols={0, 1, 2, 3},
            ),
            TableSpec(
                caption="报工单：填产线和工序，自动带出工时与单价",
                headers=["产线", "工序", "标准工时(XLOOKUP)", "标准工时(INDEX+MATCH)", "工时单价"],
                rows=[["B 线", "装配"], ["C 线", "包装"], ["A 线", "焊接"], ["B 线", "包装"]],
                formulas={
                    2: '=XLOOKUP($A{r}&$B{r},$A${d0}:$A${e0}&$B${d0}:$B${e0},$C${d0}:$C${e0},"无此工序")',
                    3: '=INDEX($C${d0}:$C${e0},MATCH($A{r}&$B{r},$A${d0}:$A${e0}&$B${d0}:$B${e0},0))',
                    4: '=XLOOKUP($A{r}&$B{r},$A${d0}:$A${e0}&$B${d0}:$B${e0},$D${d0}:$D${e0},"无此工序")',
                },
                fmts={2: DEC2, 3: DEC2, 4: DEC2},
                input_cols={0, 1},
                result_cols={2, 3, 4},
            ),
        ],
        why=[
            "多条件查找的本质是“造一个唯一键”：A&B 把两列拼起来，查找列和返回列都用同样的拼法，匹配才成立。",
            "键的拼法要一致：两边都用 &\"-\"& 或都不用；一边加横杠一边不加，就永远匹配不上。",
            "INDEX+MATCH 版本在老版本 Excel 里也能用；它是数组公式，输入完成后按 Ctrl+Shift+Enter（365 直接回车即可）。",
            "B 线 + 包装在工艺表里不存在，所以显示“无此工序”——这正是我们要的显式提示，比静默返回 0 安全。",
        ],
        widths=[10, 10, 20, 22, 14],
    )
)

_add(
    ExampleSpec(
        key="INDEX_MATCH",
        sheet="INDEX_MATCH 案例",
        title="INDEX+MATCH：查找列在右边也能查",
        scene="会计",
        intro=(
            "凭证表按「金额、日期、凭证号」排列，凭证号在最右边。"
            "想用凭证号查金额，VLOOKUP 没戏，INDEX+MATCH 一行解决。"
        ),
        tables=[
            TableSpec(
                caption="凭证明细（凭证号在 C 列，金额在 A 列）",
                headers=["金额", "日期", "凭证号", "摘要"],
                rows=[
                    [12800.0, "2026-12-01", "记-001", "支付 11 月货款"],
                    [3600.0, "2026-12-03", "记-002", "差旅费报销"],
                    [580.0, "2026-12-05", "记-003", "办公用品"],
                    [24500.0, "2026-12-08", "记-004", "收到货款"],
                    [1200.0, "2026-12-11", "记-005", "水电费"],
                ],
                fmts={0: MONEY},
                input_cols={0, 1, 2, 3},
            ),
            TableSpec(
                caption="按凭证号反查（金额在左、凭证号在右）",
                headers=["凭证号", "金额", "摘要"],
                rows=[["记-003"], ["记-005"], ["记-999"]],
                formulas={
                    1: '=IFERROR(INDEX($A${d0}:$A${e0},MATCH(A{r},$C${d0}:$C${e0},0)),"无此凭证")',
                    2: '=IFERROR(INDEX($D${d0}:$D${e0},MATCH(A{r},$C${d0}:$C${e0},0)),"无此凭证")',
                },
                fmts={1: MONEY},
                input_cols={0},
                result_cols={1, 2},
            ),
        ],
        why=[
            "INDEX(要返回的整列, 第几行) 负责取数，MATCH(找什么, 在哪列找, 0) 负责给出行号；0 表示精确匹配。",
            "两个参数各管一边：返回列和查找列互不相干，所以查找列在右、返回列在左都无所谓，这是它比 VLOOKUP 稳的根本原因。",
            "MATCH 的第三个参数写 0；写成 1 会按“小于等于”近似匹配，对乱序的凭证号会返回错行，而且不报错。",
            "外面套 IFERROR 是为了让“记-999”这种查不到的凭证显示文字；如果想让错误暴露出来，去掉 IFERROR 即可。",
        ],
        widths=[14, 14, 12, 18],
    )
)

_add(
    ExampleSpec(
        key="COUNTUNIQUE",
        sheet="COUNTUNIQUE 案例",
        title="COUNTUNIQUE：每个区域有几个不同的客户",
        scene="会计",
        intro=(
            "销售明细一行一笔，同一个客户会重复出现。要数“每个区域有几个不重复客户”，"
            "新版用 UNIQUE+FILTER，老版本用 SUMPRODUCT 组合。"
        ),
        tables=[
            TableSpec(
                caption="销售明细（C 列客户名有重复）",
                headers=["区域", "订单号", "客户", "金额"],
                rows=[
                    ["华东", "SO-001", "晨光文具", 12800.0],
                    ["华东", "SO-002", "晨光文具", 6400.0],
                    ["华东", "SO-003", "华南纸业", 3200.0],
                    ["华北", "SO-004", "金桥电子", 8600.0],
                    ["华北", "SO-005", "金桥电子", 4300.0],
                    ["华北", "SO-006", "恒信物流", 2100.0],
                    ["华南", "SO-007", "广源贸易", 9800.0],
                    ["华南", "SO-008", "广源贸易", 1200.0],
                    ["华南", "SO-009", "晨光文具", 5400.0],
                    ["华东", "SO-010", "华南纸业", 2800.0],
                ],
                fmts={3: MONEY},
                input_cols={0, 1, 2, 3},
            ),
            TableSpec(
                caption="按区域统计（订单数 vs 不重复客户数）",
                headers=["区域", "订单数", "不重复客户数"],
                rows=[["华东"], ["华北"], ["华南"]],
                formulas={
                    1: "=COUNTIF($A${d0}:$A${e0},A{r})",
                    2: "=COUNTA(UNIQUE(FILTER($C${d0}:$C${e0},$A${d0}:$A${e0}=A{r})))",
                },
                result_cols={1, 2},
            ),
        ],
        why=[
            "UNIQUE 去重、FILTER 先筛区域，两个函数套起来正好回答“这个区域有几个不同客户”。",
            "老版本 Excel 用 =SUMPRODUCT(($A$8:$A$17=A21)/COUNTIFS($A$8:$A$17,$A$8:$A$17,$C$8:$C$17,$C$8:$C$17))，思路是把重复项按出现次数摊薄成 1。",
            "UNIQUE 返回的是一片区域，外面必须再套 COUNTA 或 ROWS 才算得出个数；只看 UNIQUE 的结果会溢出到多行。",
            "客户名必须完全一致（不能有首尾空格），否则“晨光文具 ”会被当成另一个客户——先 TRIM 再去重。",
        ],
        widths=[10, 12, 14, 12],
    )
)

_add(
    ExampleSpec(
        key="SUMIFS",
        sheet="SUMIFS 案例",
        title="SUMIFS：部门 + 月份两个条件一起汇总",
        scene="会计",
        intro=(
            "费用流水同时记录部门和月份。财务要“销售部 12 月花了多少”，"
            "这是两个条件，SUMIF 不够用，SUMIFS 才是对的。"
        ),
        tables=[
            TableSpec(
                caption="费用流水（B 列部门、C 列月份、D 列金额）",
                headers=["日期", "部门", "月份", "金额"],
                rows=[
                    ["2026-11-28", "销售部", "11月", 1860.0],
                    ["2026-12-02", "销售部", "12月", 2480.0],
                    ["2026-12-06", "行政部", "12月", 320.5],
                    ["2026-12-09", "销售部", "12月", 960.0],
                    ["2026-12-13", "技术部", "12月", 4580.0],
                    ["2026-12-18", "销售部", "12月", 730.0],
                    ["2026-12-22", "行政部", "12月", 1200.0],
                    ["2026-12-26", "技术部", "12月", 860.0],
                ],
                fmts={3: MONEY},
                input_cols={0, 1, 2, 3},
            ),
            TableSpec(
                caption="按部门 × 月份汇总",
                headers=["部门", "月份", "合计", "笔数"],
                rows=[
                    ["销售部", "12月"],
                    ["行政部", "12月"],
                    ["技术部", "12月"],
                    ["销售部", "11月"],
                ],
                formulas={
                    2: "=SUMIFS($D${d0}:$D${e0},$B${d0}:$B${e0},A{r},$C${d0}:$C${e0},B{r})",
                    3: "=COUNTIFS($B${d0}:$B${e0},A{r},$C${d0}:$C${e0},B{r})",
                },
                fmts={2: MONEY},
                result_cols={2, 3},
            ),
        ],
        why=[
            "SUMIFS 的第一个参数是求和区域，后面成对出现“条件区域, 条件”，顺序和 SUMIF 正好相反，这是最容易写错的地方。",
            "所有区域都必须是同样的高度，并且用 $ 锁死；漏锁一个，往下拖就会错位。",
            "条件是日期区间时写成 \">=\"&DATE(2026,12,1) 与 \"<\"&DATE(2027,1,1)，不要写死成文本日期。",
            "要多条件计数就把 SUMIFS 换成 COUNTIFS，参数结构完全一样。",
        ],
        widths=[10, 8, 12, 8],
    )
)

_add(
    ExampleSpec(
        key="COUNTIFS",
        sheet="COUNTIFS 案例",
        title="COUNTIFS：按地区和状态统计订单数",
        scene="商业",
        intro=(
            "订单表记录地区和状态。运营要看“华东已发货几单、华北待发货几单”，"
            "COUNTIFS 一次给两个条件，不用再手工筛选。"
        ),
        tables=[
            TableSpec(
                caption="订单台账",
                headers=["地区", "状态", "订单号", "金额"],
                rows=[
                    ["华东", "已发货", "SO-1001", 8600.0],
                    ["华东", "待发货", "SO-1002", 4300.0],
                    ["华北", "已发货", "SO-1003", 12000.0],
                    ["华北", "已取消", "SO-1004", 2100.0],
                    ["华南", "已发货", "SO-1005", 6400.0],
                    ["华东", "已发货", "SO-1006", 3100.0],
                    ["华北", "待发货", "SO-1007", 5800.0],
                    ["华南", "待发货", "SO-1008", 2450.0],
                ],
                fmts={3: MONEY},
                input_cols={0, 1, 2, 3},
            ),
            TableSpec(
                caption="按地区 × 状态计数",
                headers=["地区", "状态", "订单数", "金额合计"],
                rows=[
                    ["华东", "已发货"],
                    ["华东", "待发货"],
                    ["华北", "已发货"],
                    ["华北", "待发货"],
                ],
                formulas={
                    2: "=COUNTIFS($A${d0}:$A${e0},A{r},$B${d0}:$B${e0},B{r})",
                    3: "=SUMIFS($D${d0}:$D${e0},$A${d0}:$A${e0},A{r},$B${d0}:$B${e0},B{r})",
                },
                fmts={3: MONEY},
                result_cols={2, 3},
            ),
        ],
        why=[
            "COUNTIFS 的参数是“区域1, 条件1, 区域2, 条件2…”，每多一个条件就多一对，最多 127 对。",
            "条件之间是“并且”：只有两个条件同时成立才计入。要“或者”，把两次 COUNTIFS 相加，或改用 SUMPRODUCT。",
            "文本条件区分不了全角半角，但会忽略大小写；数字比较仍要加引号，如 \">1000\"。",
            "所有区域高度必须一致，否则结果会错或直接报 #VALUE!。",
        ],
        widths=[10, 10, 10, 12],
    )
)

_add(
    ExampleSpec(
        key="AVERAGEIF",
        sheet="AVERAGEIF 案例",
        title="AVERAGEIF：只算某个班的平均分",
        scene="学校",
        intro=(
            "年级成绩混在一张表里，教务处要每个班单独的平均分。"
            "AVERAGEIF 按班级筛选后再求平均，比手工挑行快得多。"
        ),
        tables=[
            TableSpec(
                caption="年级成绩（A 列班级）",
                headers=["班级", "姓名", "成绩"],
                rows=[
                    ["高一(1)班", "张明", 82],
                    ["高一(1)班", "李静", 91],
                    ["高一(1)班", "王强", 58],
                    ["高一(2)班", "赵敏", 76],
                    ["高一(2)班", "陈晨", 64],
                    ["高一(2)班", "周涛", 88],
                    ["高一(3)班", "孙悦", 95],
                    ["高一(3)班", "吴磊", 72],
                    ["高一(3)班", "郑楠", 60],
                ],
                input_cols={0, 1, 2},
            ),
            TableSpec(
                caption="按班级平均（第三个参数可省略，省略时对条件区域自身求平均）",
                headers=["班级", "班级平均分", "及格人数"],
                rows=[["高一(1)班"], ["高一(2)班"], ["高一(3)班"]],
                formulas={
                    1: "=AVERAGEIF($A${d0}:$A${e0},A{r},$C${d0}:$C${e0})",
                    2: '=COUNTIFS($A${d0}:$A${e0},A{r},$C${d0}:$C${e0},">=60")',
                },
                fmts={1: DEC2},
                result_cols={1, 2},
            ),
        ],
        why=[
            "AVERAGEIF(条件区域, 条件, 平均区域) 只把满足条件的单元格放进分子和分母，所以不会把别的班算进来。",
            "第三个参数在“条件区域就是要平均的列”时可以省略；一旦省略错，就会拿班级文字去求平均，得到 #DIV/0!。",
            "没有任何单元格满足条件时返回 #DIV/0!，外面套 IFERROR 显示“无数据”更友好。",
            "要多个条件，用 AVERAGEIFS；它的参数顺序是“平均区域在前，条件成对在后”。",
        ],
        widths=[12, 14, 12],
    )
)

_add(
    ExampleSpec(
        key="SUBTOTAL",
        sheet="SUBTOTAL 案例",
        title="SUBTOTAL：筛选之后只汇总看得见的行",
        scene="生产",
        intro=(
            "车间台账按班组记录产量。用 SUM 汇总会把隐藏/筛选掉的行也算进去；"
            "SUBTOTAL(109,…) 只统计可见行，筛选哪个班组就只算哪个班组。"
        ),
        tables=[
            TableSpec(
                caption="班组产量台账（第 3 行被隐藏，模拟筛选）",
                headers=["班组", "班次", "产量(件)", "单价", "金额"],
                rows=[
                    ["一班", "白班", 860, 12.5],
                    ["一班", "夜班", 720, 13.0],
                    ["二班", "白班", 940, 12.5],
                    ["二班", "夜班", 610, 13.0],
                    ["三班", "白班", 780, 12.0],
                ],
                formulas={4: "=C{r}*D{r}"},
                fmts={3: MONEY, 4: MONEY},
                input_cols={0, 1, 2, 3},
                result_cols={4},
            ),
            TableSpec(
                caption="两种汇总方式对比",
                headers=["汇总方式", "金额合计", "说明"],
                rows=[
                    ["SUM（全部行）", None, "隐藏行也算"],
                    ["SUBTOTAL 9（可见行求和）", None, "随筛选变化"],
                    ["SUBTOTAL 109（可见行求和）", None, "手动隐藏也排除"],
                ],
                formulas={
                    1: [
                        "=SUM($E${d0}:$E${e0})",
                        "=SUBTOTAL(9,$E${d0}:$E${e0})",
                        "=SUBTOTAL(109,$E${d0}:$E${e0})",
                    ]
                },
                fmts={1: MONEY},
                result_cols={1},
            ),
        ],
        why=[
            "SUBTOTAL 的第一个参数是功能号：9=SUM、1=AVERAGE、2=COUNT、4=MAX、5=MIN；前面加 100（109）表示“连手动隐藏的行也排除”。",
            "功能号 9 只排除筛选掉的行，手动右键隐藏的行仍会被算进去；109 两种都排除，这是车间报表最常用的写法。",
            "SUBTOTAL 会自动忽略区域内嵌套的其他 SUBTOTAL 结果，所以分类小计 + 总计不会重复相加。",
            "把区域做成“表格”（Ctrl+T）后筛选，SUBTOTAL 会跟着筛选结果实时变化，这是做看板最省事的组合。",
        ],
        widths=[16, 22, 18, 8, 12],
    )
)


_add(
    ExampleSpec(
        key="CONCAT",
        sheet="CONCAT 案例",
        title="CONCAT / &：把班级、姓名、学号拼成标签",
        scene="学校",
        intro=(
            "考试要贴桌贴，标签格式是「班级-姓名-学号」。"
            "既可以用 & 直接连接，也可以用 CONCAT 把一段区域一次性拼起来。"
        ),
        tables=[
            TableSpec(
                caption="学生名单（D、E 两列是两种拼法）",
                headers=["班级", "姓名", "学号", "标签（用 & 拼）", "标签（用 CONCAT 拼）"],
                rows=[
                    ["高一(1)班", "张明", "S2026001"],
                    ["高一(2)班", "李静", "S2026002"],
                    ["高一(3)班", "王强", "S2026003"],
                    ["高一(1)班", "赵敏", "S2026004"],
                ],
                formulas={
                    3: '=A{r}&"-"&B{r}&"-"&C{r}',
                    4: '=CONCAT(A{r},CHAR(10),B{r},CHAR(10),C{r})',
                },
                input_cols={0, 1, 2},
                result_cols={3, 4},
            ),
            TableSpec(
                caption="整列拼接（一行得到全部姓名，用逗号分隔）",
                headers=["全部姓名"],
                rows=[["合并结果"]],
                formulas={0: '=TEXTJOIN("、",TRUE,$B${d0}:$B${e0})'},
                result_cols={0},
            ),
        ],
        why=[
            "& 是最稳的拼法，任何版本都支持；中间要加分隔符，就写成 A2&\"-\"&B2，分隔符本身也是一个字符串。",
            "CONCAT 可以接受整片区域（CONCAT(A2:C2)），但它不会自动加分隔符；要分隔符请用 TEXTJOIN。",
            "CHAR(10) 是换行符，配合“自动换行”能在同一个格子里分行显示；拼接结果永远是文本，要参与计算得先 VALUE。",
            "拼接区域里有空白时，& 和 CONCAT 都会直接跳过，不会补占位，结果可能少一段——需要占位就用 TEXTJOIN 的 ignore_empty 参数。",
        ],
        widths=[12, 10, 12, 26, 26],
    )
)

_add(
    ExampleSpec(
        key="TEXT",
        sheet="TEXT 案例",
        title="TEXT：把日期和金额变成一句话",
        scene="会计",
        intro=(
            "付款通知要写“2026年12月20日 应付 12,800.50 元”。"
            "数字和日期不能直接和文字相加，先用 TEXT 转成指定格式的文本。"
        ),
        tables=[
            TableSpec(
                caption="付款计划（B 列是真正的日期，C 列是数值）",
                headers=["供应商", "到期日", "应付金额", "通知文字"],
                rows=[
                    ["晨光文具", date(2026, 12, 20), 12800.5],
                    ["华南纸业", date(2026, 12, 31), 6400.0],
                    ["金桥电子", date(2027, 1, 15), 4300.25],
                ],
                formulas={
                    3: '="请于"&TEXT(B{r},"yyyy年m月d日")&"前支付 "&TEXT(C{r},"#,##0.00")&" 元"',
                },
                fmts={1: DATE, 2: MONEY},
                input_cols={0, 1, 2},
                result_cols={3},
            ),
            TableSpec(
                caption="常用格式对照",
                headers=["原始值", "格式代码", "TEXT 结果"],
                rows=[
                    [0.256, "0.0%"],
                    [12800.5, "#,##0.00"],
                    [date(2026, 12, 20), "yyyy-mm-dd"],
                ],
                formulas={2: "=TEXT(A{r},B{r})"},
                fmts={0: DEC2},
                result_cols={2},
            ),
        ],
        why=[
            "TEXT(值, 格式代码) 的格式代码必须放在英文双引号里：\"yyyy年m月d日\"、\"#,##0.00\"、\"0.0%\"。",
            "TEXT 的结果是文本，不能再用它求和；需要同时显示和计算时，保留原始数值列，另加一列放文字。",
            "日期在 Excel 里本质是数字，直接 & 日期会得到 46376 这样的序列号，所以拼文字前必须 TEXT。",
            "格式代码区分大小写：mm 是月份、MM 还是月份，但 hh:mm 与 [h]:mm 的差别在“超过 24 小时是否继续累加”。",
        ],
        widths=[14, 16, 14, 46],
    )
)

_add(
    ExampleSpec(
        key="ROUND",
        sheet="ROUND 案例",
        title="ROUND：金额四舍五入到分",
        scene="会计",
        intro=(
            "单价乘数量常出现 1234.565 这种三位小数，账上只能留两位。"
            "ROUND 按“四舍五入”处理，第二参数决定保留几位，0 表示取整。"
        ),
        tables=[
            TableSpec(
                caption="开票金额（原始值 → 到分 → 到角）",
                headers=["商品", "数量", "单价", "原始金额", "到分(2位)", "到角(1位)", "取整(0位)"],
                rows=[
                    ["复印纸", 7, 21.55],
                    ["中性笔", 13, 3.28],
                    ["文件盒", 5, 12.85],
                ],
                formulas={
                    3: "=B{r}*C{r}",
                    4: "=ROUND(D{r},2)",
                    5: "=ROUND(D{r},1)",
                    6: "=ROUND(D{r},0)",
                },
                fmts={2: MONEY, 3: MONEY, 4: MONEY, 5: MONEY, 6: MONEY},
                input_cols={1, 2},
                result_cols={3, 4, 5, 6},
            ),
            TableSpec(
                caption="只改“显示格式”不等于改数值",
                headers=["方式", "值", "说明"],
                rows=[["原始值"], ["ROUND 到 2 位"], ["求和（原始）"], ["求和（ROUND 后）"]],
                formulas={
                    1: [
                        "=D{d0}",
                        "=ROUND(D{d0},2)",
                        "=SUM(D{d0}:D{e0})",
                        "=SUM(E{d0}:E{e0})",
                    ]
                },
                fmts={1: MONEY},
                result_cols={1},
            ),
        ],
        why=[
            "ROUND 真的改变数值，而“设置单元格显示两位小数”只改变外观；对账时两者差异会积累成分位误差。",
            "ROUND 的规则是四舍五入；财务上说的“四舍六入五成双”（银行家舍入）要用 ROUND 配合其他处理，Excel 没有内置。",
            "第二参数可以是负数：ROUND(1234,-2) 得到 1200，用于按百元取整报价。",
            "先算总额再舍入，还是先舍入再汇总，结果会不同；发票按行舍入、报表按总额舍入，必须在制度里写清楚。",
        ],
        widths=[10, 8, 10, 12, 10, 10, 10],
    )
)

_add(
    ExampleSpec(
        key="ROUNDUP",
        sheet="ROUNDUP 案例",
        title="ROUNDUP：装箱数只能往上取",
        scene="生产",
        intro=(
            "每箱装 12 件，装不满一箱也要占一个箱子。"
            "ROUNDUP 无论小数是多少都向上进位，正好算出“需要几个箱子”。"
        ),
        tables=[
            TableSpec(
                caption="发货装箱（每箱 12 件）",
                headers=["订单号", "数量(件)", "需要箱数", "最后一箱余量"],
                rows=[
                    ["SO-2001", 24],
                    ["SO-2002", 25],
                    ["SO-2003", 1],
                    ["SO-2004", 120],
                    ["SO-2005", 119],
                ],
                formulas={
                    2: "=ROUNDUP(B{r}/12,0)",
                    3: "=IF(MOD(B{r},12)=0,12,MOD(B{r},12))",
                },
                input_cols={1},
                result_cols={2, 3},
            ),
            TableSpec(
                caption="成本影响（箱费 8 元/箱）",
                headers=["总件数", "箱数", "箱费合计"],
                rows=[["合计"]],
                formulas={
                    0: ["=SUM(B{d0}:B{e0})"],
                    1: ["=ROUNDUP(A{d1}/12,0)"],
                    2: ["=B{d1}*8"],
                },
                result_cols={0, 1, 2},
            ),
        ],
        why=[
            "ROUNDUP(数值, 0) 向上取整到整数；只写 ROUNDUP(B2/12) 也可以，第二参数省略时默认为 0。",
            "向上取整一定不会少算箱数，但会多算钱；和客户结算时要说明“按整箱计费”。",
            "整除判断用 MOD(数量,12)=0；余量为 0 时最后一箱是满箱（12 件），不是 0 件。",
            "ROUNDUP 对负数向绝对值更大的方向进位：ROUNDUP(-1.2,0) = -2，算折扣时要留意。",
        ],
        widths=[12, 12, 12, 14],
    )
)

_add(
    ExampleSpec(
        key="ROUNDDOWN",
        sheet="ROUNDDOWN 案例",
        title="ROUNDDOWN：能装几整箱、剩几件",
        scene="生产",
        intro=(
            "仓库报“整箱出库”，散件留在拣货区。"
            "ROUNDDOWN 只取能装满的箱数，余数用 MOD 单独算出来。"
        ),
        tables=[
            TableSpec(
                caption="出库分配（每箱 12 件）",
                headers=["物料", "库存(件)", "整箱数", "散件数", "整箱可发数量"],
                rows=[
                    ["M-1001 轴承", 250],
                    ["M-1002 密封圈", 96],
                    ["M-1003 润滑油", 11],
                    ["M-1004 皮带", 500],
                ],
                formulas={
                    2: "=ROUNDDOWN(B{r}/12,0)",
                    3: "=MOD(B{r},12)",
                    4: "=C{r}*12",
                },
                input_cols={1},
                result_cols={2, 3, 4},
            ),
            TableSpec(
                caption="成本影响（箱费 8 元/箱）",
                headers=["总件数", "箱数", "箱费合计"],
                rows=[["合计"]],
                formulas={
                    0: ["=SUM(B{d0}:B{e0})"],
                    1: ["=ROUNDUP(A{d1}/12,0)"],
                    2: ["=B{d1}*8"],
                },
                result_cols={0, 1, 2},
            ),
        ],
        why=[
            "ROUNDDOWN 一律向零截断：正数相当于 INT，负数则朝 0 方向（-1.9 → -1），与 INT(-1.9) = -2 不同。",
            "整箱数 × 每箱数量必须等于“可发数量”，与库存的差额就是散件，用 MOD 核对最方便。",
            "库存不足一箱时整箱数为 0，这是正确结果；不要用 ROUND 代替，ROUND 会把 11 件算成 1 箱。",
            "取整还有 QUOTIENT 函数：QUOTIENT(250,12) 直接得到 20，语义比 ROUNDDOWN(B/12,0) 更清楚。",
        ],
        widths=[16, 12, 10, 10, 14],
    )
)

_add(
    ExampleSpec(
        key="TRIM",
        sheet="TRIM 案例",
        title="TRIM：清掉多余空格，VLOOKUP 才查得到",
        scene="商业",
        intro=(
            "从系统导出的客户名前后带空格，看起来一样，VLOOKUP 却返回 #N/A。"
            "TRIM 去掉首尾空格并把中间连续空格压成一个，查找立刻恢复正常。"
        ),
        tables=[
            TableSpec(
                caption="客户档案（B 列是干净的客户名）",
                headers=["客户名称", "信用额度", "区域"],
                rows=[
                    ["晨光文具", 50000, "华东"],
                    ["华南纸业", 80000, "华南"],
                    ["金桥电子", 30000, "华北"],
                    ["恒信物流", 20000, "华中"],
                ],
                fmts={1: INT},
                input_cols={0, 1, 2},
            ),
            TableSpec(
                caption="系统导出数据（A 列前后带空格）",
                headers=["导出客户名", "TRIM 后", "直接查（失败）", "TRIM 后查（成功）"],
                rows=[["  晨光文具  "], ["华南纸业 "], ["  金桥电子"], ["恒信物流"]],
                formulas={
                    1: "=TRIM(A{r})",
                    2: '=IFERROR(VLOOKUP(A{r},$A${d0}:$C${e0},3,FALSE),"#未匹配")',
                    3: '=IFERROR(VLOOKUP(TRIM(A{r}),$A${d0}:$C${e0},3,FALSE),"#未匹配")',
                },
                input_cols={0},
                result_cols={1, 2, 3},
            ),
        ],
        why=[
            "TRIM 只处理普通空格（ASCII 32），会把首尾空格去掉、中间连续空格压成一个。",
            "从网页复制来的“不换行空格”（CHAR(160)）TRIM 处理不了，要用 SUBSTITUTE(A2,CHAR(160),\" \") 先替换再 TRIM。",
            "查找失败常见三因：空格、全半角、数字存成文本。先用 LEN 对比长度，能立刻发现隐藏空格。",
            "清洗数据最好单独一列放 TRIM 结果，原始列保留可追溯；直接把原列覆盖掉，出了问题查不回来。",
        ],
        widths=[18, 18, 18, 18],
    )
)

_add(
    ExampleSpec(
        key="LEN",
        sheet="LEN 案例",
        title="LEN：校验手机号是不是 11 位",
        scene="学校",
        intro=(
            "家长联系方式由班主任手工录入，偶尔多一位或少一位。"
            "LEN 数字符个数，配合 IF 就能把异常行标出来。"
        ),
        tables=[
            TableSpec(
                caption="家长联系方式核对",
                headers=["学生", "联系电话", "字符数", "位数校验"],
                rows=[
                    ["张明", "13800138000"],
                    ["李静", "1380013800"],
                    ["王强", "138001380001"],
                    ["赵敏", "138 0013 8000"],
                    ["陈晨", "13800138001"],
                ],
                formulas={
                    2: "=LEN(B{r})",
                    3: '=IF(LEN(B{r})=11,"11 位，正确","位数异常")',
                },
                input_cols={1},
                result_cols={2, 3},
            ),
        ],
        why=[
            "LEN 数的是字符数，一个汉字算 1 个字符；LENB 才是字节数（旧版中文环境里汉字算 2）。",
            "空格也算字符：手机号里夹了空格，LEN 会大于 11——先用 SUBSTITUTE 去空格再判断。",
            "数字前面有 0 的编号（如 0755 区号）必须以文本保存，否则开头的 0 会消失，LEN 自然也算不对。",
            "LEN 常和 LEFT/RIGHT/MID 配合做定长解析；也常用来判断某格是否为空字符串（LEN(A2)=0）。",
        ],
        widths=[10, 18, 8, 14],
    )
)

_add(
    ExampleSpec(
        key="IFS",
        sheet="IFS 案例",
        title="IFS：一次判完 A/B/C/D 四档",
        scene="学校",
        intro=(
            "期末评级分四档：90 以上 A、75 以上 B、60 以上 C、其余 D。"
            "用 IFS 按顺序列条件，比四层 IF 嵌套好读得多。"
        ),
        tables=[
            TableSpec(
                caption="期末评级（从上往下第一个成立的条件生效）",
                headers=["姓名", "总分", "评级", "评语"],
                rows=[
                    ["张明", 92],
                    ["李静", 78],
                    ["王强", 61],
                    ["赵敏", 45],
                    ["陈晨", 90],
                ],
                formulas={
                    2: '=IFS(B{r}>=90,"A",B{r}>=75,"B",B{r}>=60,"C",TRUE,"D")',
                    3: '=IFS(B{r}>=90,"优秀",B{r}>=75,"良好",B{r}>=60,"及格",TRUE,"需补考")',
                },
                input_cols={1},
                result_cols={2, 3},
            ),
        ],
        why=[
            "IFS 是“条件, 结果, 条件, 结果…”成对出现，最多 127 对；顺序就是优先级，所以大的阈值必须写在前面。",
            "最后一定要有兜底：写 TRUE,\"D\" 或 1,\"D\"，否则所有条件都不成立时返回 #N/A。",
            "阈值顺序写反（先 60 再 90）会让所有人都是 C，而且公式不报错——这是 IFS 最常见的坑。",
            "IFS 只在 Excel 2019 / 365 可用；要兼容旧版仍用嵌套 IF，或用 LOOKUP 查档位表（更易维护）。",
        ],
        widths=[10, 10, 8, 12],
    )
)

_add(
    ExampleSpec(
        key="AND",
        sheet="AND 案例",
        title="AND：三个指标全部达标才算合格",
        scene="生产",
        intro=(
            "出厂检验要求温度 ≤80℃、压力 ≤1.5MPa、保压 ≥30 秒，三项同时满足才合格。"
            "AND 把三个条件串起来，返回一个 TRUE/FALSE。"
        ),
        tables=[
            TableSpec(
                caption="出厂检验记录",
                headers=["批次", "温度(℃)", "压力(MPa)", "保压(秒)", "是否合格", "不合格项数"],
                rows=[
                    ["B-1201", 78, 1.42, 32],
                    ["B-1202", 82, 1.40, 35],
                    ["B-1203", 75, 1.58, 31],
                    ["B-1204", 79, 1.45, 28],
                    ["B-1205", 76, 1.38, 40],
                ],
                formulas={
                    4: '=IF(AND(B{r}<=80,C{r}<=1.5,D{r}>=30),"合格","不合格")',
                    5: "=(B{r}>80)+(C{r}>1.5)+(D{r}<30)",
                },
                input_cols={1, 2, 3},
                result_cols={4, 5},
            ),
        ],
        why=[
            "AND(条件1, 条件2, …) 全部为真才返回 TRUE；单独看它没意义，通常放在 IF 的第一参数里。",
            "TRUE/FALSE 参与算术会变成 1/0，所以 =(温度>80)+(压力>1.5)+(保压<30) 正好算出“几项不合格”。",
            "AND 里不要写区域（如 AND(A2:A10>0)），它只接受单个逻辑值；要判断区域请用 SUMPRODUCT 或 COUNTIF。",
            "三个条件里只要有一个参数是文本，AND 会当错误处理或忽略——先把单元格格式统一成数值。",
        ],
        widths=[12, 10, 12, 10, 12, 14],
    )
)

_add(
    ExampleSpec(
        key="OR",
        sheet="OR 案例",
        title="OR：任一指标超限就报警",
        scene="生产",
        intro=(
            "同样是出厂检验，这次是“只要有一项越界就要复核”。"
            "OR 满足任意一个条件就返回 TRUE，适合做报警与提醒。"
        ),
        tables=[
            TableSpec(
                caption="设备巡检（任一超限 → 需复核）",
                headers=["设备", "温度(℃)", "振动(mm/s)", "油压(MPa)", "是否需要复核"],
                rows=[
                    ["1 号注塑机", 72, 3.2, 12.5],
                    ["2 号注塑机", 85, 2.8, 12.0],
                    ["3 号挤出机", 70, 7.5, 12.2],
                    ["4 号空压机", 68, 3.0, 9.5],
                    ["5 号冷水机", 66, 2.5, 12.1],
                ],
                formulas={4: '=IF(OR(B{r}>80,C{r}>6,D{r}<10),"需复核","正常")'},
                input_cols={1, 2, 3},
                result_cols={4},
            ),
        ],
        why=[
            "OR(条件1, 条件2, …) 任意一个为 TRUE 就返回 TRUE；想“全部满足”用 AND。",
            "要按“或者”汇总数量，用 COUNTIF 相加或 SUMPRODUCT(--((A>80)+(B>6)>0))，不要指望 COUNTIFS 支持 OR。",
            "OR 会忽略文本参数，把空单元格当 FALSE；判断“是否填了”要用 ISBLANK 或 LEN=0。",
            "多个 OR 套 IF 会很啰嗦，阈值多时先把限值写进一张参数表，再用 COUNTIFS 或 SUMPRODUCT 比对，维护更省事。",
        ],
        widths=[14, 10, 12, 12, 14],
    )
)

_add(
    ExampleSpec(
        key="SUMPRODUCT",
        sheet="SUMPRODUCT 案例",
        title="SUMPRODUCT：金额合计与加权折扣一次算完",
        scene="商业",
        intro=(
            "报价单要算“各行金额之和”，还要算“按金额加权的平均折扣”。"
            "SUMPRODUCT 把两列对应相乘再相加，一个函数解决两件事。"
        ),
        tables=[
            TableSpec(
                caption="报价明细（金额 = 单价 × 数量）",
                headers=["商品", "单价", "数量", "折扣", "金额"],
                rows=[
                    ["复印纸", 21.5, 40],
                    ["中性笔", 3.2, 300],
                    ["文件盒", 12.8, 60],
                    ["订书机", 35.0, 12],
                    ["白板笔", 9.9, 80],
                ],
                formulas={4: "=B{r}*C{r}"},
                fmts={1: MONEY, 3: "0%", 4: MONEY},
                input_cols={1, 2, 3},
                result_cols={4},
            ),
            TableSpec(
                caption="汇总（三种写法对照）",
                headers=["指标", "结果"],
                rows=[["金额合计（SUMPRODUCT）"], ["带折扣金额（SUMPRODUCT 三列）"], ["加权平均折扣"]],
                formulas={
                    1: [
                        "=SUMPRODUCT(B{d0}:B{e0},C{d0}:C{e0})",
                        "=SUMPRODUCT(B{d0}:B{e0},C{d0}:C{e0},D{d0}:D{e0})",
                        "=SUMPRODUCT(B{d0}:B{e0},C{d0}:C{e0},D{d0}:D{e0})/SUMPRODUCT(B{d0}:B{e0},C{d0}:C{e0})",
                    ]
                },
                fmts={1: MONEY},
                result_cols={1},
            ),
        ],
        why=[
            "SUMPRODUCT(区域1, 区域2) 先把对应位置相乘、再把结果相加；区域高度必须一致，否则返回 #VALUE!。",
            "它是“数组运算”，不需要 Ctrl+Shift+Enter 就能处理多条件：SUMPRODUCT((A2:A10=\"华东\")*(D2:D10>1000)*E2:E10)。",
            "加权平均折扣的分母是金额合计、分子是折扣金额合计，直接对折扣列求 AVERAGE 得到的是“简单平均”，口径完全不同。",
            "区域里如果有文本或错误值会整列报错；先清干净数据，或改用 SUMIFS 分步处理。",
        ],
        widths=[12, 10, 10, 8, 12],
    )
)

_add(
    ExampleSpec(
        key="VALUE",
        sheet="VALUE 案例",
        title="VALUE：把文本金额变回数字",
        scene="会计",
        intro=(
            "银行流水导出的金额是带千分位的文本，SUM 结果是 0。"
            "VALUE 把文本转成真数字，求和、比较、排序才恢复正常。"
        ),
        tables=[
            TableSpec(
                caption="导入的流水（A 列是文本，左对齐）",
                headers=["原始金额", "转换后", "是否数值", "参与求和"],
                rows=[["1,280.50"], ["2,400.00"], ["860.75"], ["12,000.00"]],
                formulas={
                    1: "=VALUE(A{r})",
                    2: '=IF(ISNUMBER(B{r}),"数值","仍是文本")',
                    3: "=B{r}",
                },
                fmts={1: MONEY},
                input_cols={0},
                result_cols={1, 2, 3},
            ),
            TableSpec(
                caption="汇总",
                headers=["方式", "结果"],
                rows=[["文本直接用 SUM"], ["VALUE 后 SUM"]],
                formulas={1: ["=SUM(A{d0}:A{e0})", "=SUM(B{d0}:B{e0})"]},
                fmts={1: MONEY},
                result_cols={1},
            ),
        ],
        why=[
            "文本型数字通常是左对齐，真数字右对齐；也可以用 ISNUMBER 或 ISTEXT 直接判断。",
            "VALUE 认千分位逗号和货币符号；如果文本里还有“元”“¥”字样，先用 SUBSTITUTE 去掉再 VALUE。",
            "更快的做法是选中整列 → 数据 → 分列 → 直接完成；VALUE 适合需要保留原始列留痕的场景。",
            "转换后若出现 #VALUE!，说明文本里有看不见的字符（空格、全角逗号），先 CLEAN/TRIM/SUBSTITUTE 清洗。",
        ],
        widths=[14, 14, 10, 12],
    )
)


_add(
    ExampleSpec(
        key="DATE",
        sheet="DATE 案例",
        title="DATE：算账期月末与次月 1 日",
        scene="会计",
        intro=(
            "账期按自然月结算：本月月末要出对账单，次月 1 日开始新账期。"
            "DATE(年, 月+1, 0) 直接给出月末，不用记每个月有几天。"
        ),
        tables=[
            TableSpec(
                caption="账期计算（B 列是业务发生日）",
                headers=["单据号", "业务日期", "本月月初", "本月月末", "次月 1 日", "账期天数"],
                rows=[
                    ["AR-001", date(2026, 1, 15)],
                    ["AR-002", date(2026, 2, 3)],
                    ["AR-003", date(2024, 2, 10)],
                    ["AR-004", date(2026, 12, 28)],
                ],
                formulas={
                    2: "=DATE(YEAR(B{r}),MONTH(B{r}),1)",
                    3: "=DATE(YEAR(B{r}),MONTH(B{r})+1,0)",
                    4: "=DATE(YEAR(B{r}),MONTH(B{r})+1,1)",
                    5: "=D{r}-C{r}+1",
                },
                fmts={1: DATE, 2: DATE, 3: DATE, 4: DATE},
                input_cols={1},
                result_cols={2, 3, 4, 5},
            ),
        ],
        why=[
            "DATE(年, 月, 日) 会自动进位：DATE(2026,13,1) = 2027-01-01；日写 0 表示“上个月的最后一天”。",
            "所以月末 = DATE(YEAR(日期), MONTH(日期)+1, 0)，闰年 2 月也能得到 29 日（本表 AR-003）。",
            "12 月的次月是 13 月，DATE 会自动滚到次年 1 月，不需要额外写 IF 判断年份。",
            "账期天数用“月末 − 月初 + 1”，因为两端都算一天；只相减会少一天。",
        ],
        widths=[10, 14, 14, 14, 14, 10],
    )
)

_add(
    ExampleSpec(
        key="NOW_TODAY",
        sheet="NOW_TODAY 案例",
        title="TODAY / NOW：报价单日期与账龄",
        scene="商业",
        intro=(
            "报价单要写当天日期、有效期 30 天；应收账款要算“已经欠了多少天”。"
            "TODAY() 取当天日期，NOW() 连时分一起取。"
        ),
        tables=[
            TableSpec(
                caption="报价单抬头（打开文件即刷新）",
                headers=["项目", "内容"],
                rows=[["报价日期"], ["有效期至"], ["报价单编号"]],
                formulas={
                    1: ['=TODAY()', '=TODAY()+30', '="QT-"&TEXT(TODAY(),"yyyymmdd")'],
                },
                fmts={1: DATE},
                result_cols={1},
            ),
            TableSpec(
                caption="应收账款账龄（C 列是发票日期）",
                headers=["客户", "发票号", "发票日期", "账龄(天)", "逾期提醒"],
                rows=[
                    ["晨光文具", "INV-1001", date(2026, 10, 15)],
                    ["华南纸业", "INV-1002", date(2026, 11, 20)],
                    ["金桥电子", "INV-1003", date(2026, 12, 10)],
                    ["恒信物流", "INV-1004", date(2026, 12, 15)],
                ],
                formulas={
                    3: "=TODAY()-C{r}",
                    4: '=IF(D{r}>30,"已逾期 "&D{r}-30&" 天","未到期")',
                },
                fmts={2: DATE},
                input_cols={0, 1, 2},
                result_cols={3, 4},
            ),
        ],
        why=[
            "TODAY() 和 NOW() 都没有参数，但括号不能省；结果是“易失函数”，每次重算都会变。",
            "TODAY() 只有日期，NOW() 带时间。两者相减得到天数差，直接写 =TODAY()-发票日期 即可。",
            "报价日期用 TODAY() 会导致历史报价单一打开就变成今天；要留档就手工输入固定日期，或用 Ctrl+; 插入当前日期。",
            "逾期天数要按合同口径（自然日还是工作日），工作日用 NETWORKDAYS(发票日, TODAY())，并扣除节假日。",
        ],
        widths=[12, 14, 14, 12, 20],
    )
)

_add(
    ExampleSpec(
        key="FIND",
        sheet="FIND 案例",
        title="FIND：从邮箱里拆出账号和域名",
        scene="商业",
        intro=(
            "客户邮箱格式是「账号@域名」。@ 的位置不固定，所以先用 FIND 找到它，"
            "再用 LEFT / MID 把账号和域名分开，方便按域名统计客户来源。"
        ),
        tables=[
            TableSpec(
                caption="客户邮箱（@ 前是账号，@ 后是域名）",
                headers=["邮箱", "@ 位置", "账号", "域名", "是否企业邮箱"],
                rows=[
                    ["zhang.ming@huadong.com"],
                    ["li.jing@163.com"],
                    ["wangqiang@huadong.com"],
                    ["zhaomin@qq.com"],
                ],
                formulas={
                    1: '=FIND("@",A{r})',
                    2: "=LEFT(A{r},FIND(\"@\",A{r})-1)",
                    3: "=MID(A{r},FIND(\"@\",A{r})+1,99)",
                    4: '=IF(ISNUMBER(FIND("huadong",A{r})),"是","否")',
                },
                input_cols={0},
                result_cols={1, 2, 3, 4},
            ),
        ],
        why=[
            "FIND(要找的文本, 在哪找) 返回位置，从 1 开始数；找不到会报 #VALUE!，所以常和 IFERROR 一起用。",
            "@ 位置减 1 正好是账号长度：LEFT(邮箱, 位置-1) 得到账号；位置加 1 之后用 MID 取域名。",
            "FIND 区分大小写、不支持通配符；只要位置、不区分大小写用 SEARCH。",
            "域名统计前先统一小写（LOWER），否则 Huadong.com 和 huadong.com 会被算成两个来源。",
        ],
        widths=[24, 10, 16, 18, 12],
    )
)

_add(
    ExampleSpec(
        key="YEAR",
        sheet="YEAR 案例",
        title="YEAR：从日期里取出年份做年度对比",
        scene="会计",
        intro=(
            "流水表里日期是完整年月日，要按年对比收入。"
            "YEAR 把年份单独取出来，再用 SUMIF 汇总，两年数据一目了然。"
        ),
        tables=[
            TableSpec(
                caption="收入流水（C 列金额、B 列日期）",
                headers=["单据号", "日期", "金额", "年份"],
                rows=[
                    ["AR-001", date(2025, 11, 8), 12800.0],
                    ["AR-002", date(2025, 12, 20), 8600.0],
                    ["AR-003", date(2026, 1, 12), 15200.0],
                    ["AR-004", date(2026, 6, 30), 9800.0],
                    ["AR-005", date(2026, 12, 5), 21500.0],
                ],
                formulas={3: "=YEAR(B{r})"},
                fmts={1: DATE, 2: MONEY},
                input_cols={0, 1, 2},
                result_cols={3},
            ),
            TableSpec(
                caption="按年汇总（A 列写年份数字）",
                headers=["年份", "收入合计", "笔数"],
                rows=[[2025], [2026]],
                formulas={
                    1: "=SUMPRODUCT((YEAR($B${d0}:$B${e0})=A{r})*$C${d0}:$C${e0})",
                    2: "=SUMPRODUCT(--(YEAR($B${d0}:$B${e0})=A{r}))",
                },
                fmts={1: MONEY},
                result_cols={1, 2},
            ),
        ],
        why=[
            "YEAR(日期) 返回 1900–9999 的整数；它要求参数是真正的日期或日期序列号，文本日期会报 #VALUE!。",
            "按年汇总更快的写法是 =SUMPRODUCT((YEAR(日期区域)=年份)*金额区域)，不必先加辅助列。",
            "YEAR 常和 MONTH、DAY 组合出“年月”键：TEXT(日期,\"yyyy-mm\") 或 YEAR(日期)*100+MONTH(日期)。",
            "数据量大时整年条件会较慢，可先加辅助列再 SUMIFS，或者用数据透视表按年分组。",
        ],
        widths=[12, 14, 12, 8],
    )
)

_add(
    ExampleSpec(
        key="MONTH",
        sheet="MONTH 案例",
        title="MONTH：按月份和季度拆开费用",
        scene="会计",
        intro=(
            "管理费用要按月、按季度看趋势。MONTH 取出月份，配合 ROUNDUP(月份/3,0) 得到季度，"
            "再用 SUMIF 汇总每季。"
        ),
        tables=[
            TableSpec(
                caption="费用明细",
                headers=["日期", "费用项目", "金额", "月份", "季度"],
                rows=[
                    [date(2026, 1, 15), "办公费", 1280.0],
                    [date(2026, 2, 20), "差旅费", 4600.0],
                    [date(2026, 3, 8), "培训费", 3200.0],
                    [date(2026, 5, 12), "办公费", 860.0],
                    [date(2026, 7, 3), "差旅费", 5400.0],
                    [date(2026, 11, 25), "招待费", 2100.0],
                ],
                formulas={
                    3: "=MONTH(A{r})",
                    4: '="第 "&ROUNDUP(MONTH(A{r})/3,0)&" 季度"',
                },
                fmts={0: DATE, 2: MONEY},
                input_cols={0, 1, 2},
                result_cols={3, 4},
            ),
            TableSpec(
                caption="按季度汇总",
                headers=["季度", "金额合计"],
                rows=[["第 1 季度"], ["第 2 季度"], ["第 3 季度"], ["第 4 季度"]],
                formulas={
                    1: "=SUMPRODUCT((ROUNDUP(MONTH($A${d0}:$A${e0})/3,0)=ROW()-{d1}+1)*$C${d0}:$C${e0})",
                },
                fmts={1: MONEY},
                result_cols={1},
            ),
        ],
        why=[
            "MONTH 返回 1–12 的整数；12 月不会变成 0，也不会跨年，跨年比较要同时看 YEAR。",
            "季度 = ROUNDUP(月份/3, 0)：1–3 月为 1，4–6 月为 2，依此类推。",
            "按季度汇总的公式用 ROW() 递增判断季度，比写四个 SUMIF 更好维护；也可以直接按月分组做透视表。",
            "MONTH 对文本日期会返回 #VALUE!；导入数据后先用 DATEVALUE 转成真日期。",
        ],
        widths=[14, 14, 12, 8, 12],
    )
)

_add(
    ExampleSpec(
        key="DAY",
        sheet="DAY 案例",
        title="DAY：取出日号并判断是不是月末",
        scene="会计",
        intro=(
            "有些费用只在月末计提，需要逐行判断“这张单据是不是当月最后一天”。"
            "DAY 取出日号，和 EOMONTH 算出的月末日号一比就知道。"
        ),
        tables=[
            TableSpec(
                caption="单据日期检查",
                headers=["单据号", "日期", "日号", "是否月末", "月末日号"],
                rows=[
                    ["GL-001", date(2026, 1, 31)],
                    ["GL-002", date(2026, 2, 28)],
                    ["GL-003", date(2024, 2, 29)],
                    ["GL-004", date(2026, 12, 30)],
                ],
                formulas={
                    2: "=DAY(B{r})",
                    3: '=IF(DAY(B{r})=DAY(EOMONTH(B{r},0)),"月末","非月末")',
                    4: "=DAY(EOMONTH(B{r},0))",
                },
                fmts={1: DATE},
                input_cols={1},
                result_cols={2, 3, 4},
            ),
        ],
        why=[
            "DAY(日期) 返回 1–31；判断月末不要写死 31 或 30，要用 EOMONTH(日期,0) 动态取当月最后一天。",
            "闰年 2 月有 29 天（GL-003），写死 28 会把 2 月 29 日误判成非月末。",
            "EOMONTH(日期, 0) 是本月末，第二参数写 1 是下月末、-1 是上月末，常用于算账期区间。",
            "DAY 也可以用来做“每月固定日计提”：=DAY(日期)>=25 表示进入月末结算窗口。",
        ],
        widths=[12, 14, 8, 10, 10],
    )
)

_add(
    ExampleSpec(
        key="UPPER",
        sheet="UPPER 案例",
        title="UPPER：编码统一大写才能匹配",
        scene="商业",
        intro=(
            "客户下单时把编码写成小写 sku-1001，而价目表里是大写 SKU-1001。"
            "VLOOKUP 不认大小写差异以外的写法，先把编码 UPPER 成统一格式再查。"
        ),
        tables=[
            TableSpec(
                caption="价目表（编码统一大写）",
                headers=["商品编码", "商品名称", "单价"],
                rows=[
                    ["SKU-1001", "A4 复印纸", 21.5],
                    ["SKU-1002", "中性笔", 18.0],
                    ["SKU-1003", "文件盒", 12.8],
                ],
                fmts={2: MONEY},
                input_cols={0, 1, 2},
            ),
            TableSpec(
                caption="客户订单（A 列大小写混乱）",
                headers=["客户填写编码", "统一大写", "商品名称", "单价"],
                rows=[["sku-1002"], ["Sku-1001"], ["SKU-1003"]],
                formulas={
                    1: "=UPPER(A{r})",
                    2: '=IFERROR(VLOOKUP(UPPER(A{r}),$A${d0}:$C${e0},2,FALSE),"无此编码")',
                    3: '=IFERROR(VLOOKUP(UPPER(A{r}),$A${d0}:$C${e0},3,FALSE),"无此编码")',
                },
                fmts={3: MONEY},
                input_cols={0},
                result_cols={1, 2, 3},
            ),
        ],
        why=[
            "VLOOKUP 和 COUNTIF 对英文本来不区分大小写，但编码一旦参与拼接、去重或与外部系统比对，就必须统一成同一种写法。",
            "UPPER 只转英文字母，中文和数字不受影响；结果仍是文本，长度不变。",
            "大小写转换不能修复全角/半角和多余空格，编码混乱时还需要 TRIM 与 SUBSTITUTE 一起上。",
            "如果编码来自系统导入，最好在导入环节就统一大写并加数据验证，别等到查询失败再补公式。",
        ],
        widths=[16, 14, 14, 10],
    )
)

_add(
    ExampleSpec(
        key="LOWER",
        sheet="LOWER 案例",
        title="LOWER：邮箱统一小写再去重",
        scene="商业",
        intro=(
            "同一个客户填了 Zhang@Huadong.com，另一个人填 zhang@huadong.com。"
            "邮箱本质上不区分大小写，先用 LOWER 统一，再统计不重复客户。"
        ),
        tables=[
            TableSpec(
                caption="报名邮箱（大小写混用）",
                headers=["姓名", "邮箱", "统一小写", "是否重复"],
                rows=[
                    ["张明", "Zhang@Huadong.com"],
                    ["李静", "zhang@huadong.com"],
                    ["王强", "WANG@huadong.com"],
                    ["赵敏", "wang@huadong.com"],
                ],
                formulas={
                    2: "=LOWER(B{r})",
                    3: '=IF(COUNTIF($C${d0}:$C${e0},C{r})>1,"重复","唯一")',
                },
                input_cols={0, 1},
                result_cols={2, 3},
            ),
            TableSpec(
                caption="去重统计",
                headers=["指标", "结果"],
                rows=[["报名条数"], ["不重复邮箱数"]],
                formulas={1: ["=COUNTA($B${d0}:$B${e0})", "=COUNTA(UNIQUE($C${d0}:$C${e0}))"]},
                result_cols={1},
            ),
        ],
        why=[
            "LOWER 只影响英文字母，中文、数字、符号原样保留；UPPER 是转大写，PROPER 是首字母大写。",
            "邮箱按 RFC 规范本地部分其实区分大小写，实际业务里几乎都按不区分处理——统一小写最省事。",
            "去重前必须先把清洗结果落到一列（本表 C 列），直接在原列上用 UNIQUE 不会自动忽略大小写。",
            "COUNTIF 统计“重复”时不区分大小写，所以统一前后结果一样；真正需要 LOWER 的是 UNIQUE 和外部系统比对。",
        ],
        widths=[10, 22, 22, 10],
    )
)

_add(
    ExampleSpec(
        key="PROPER",
        sheet="PROPER 案例",
        title="PROPER：英文姓名和抬头规范化",
        scene="商业",
        intro=(
            "外贸单据要求英文姓名首字母大写、其余小写。"
            "客户填的“ZHANG MING”“zhang ming”用 PROPER 一次性规范成“Zhang Ming”。"
        ),
        tables=[
            TableSpec(
                caption="客户英文名（C 列是规范结果）",
                headers=["中文名", "客户填写", "规范写法", "称呼"],
                rows=[
                    ["张明", "ZHANG MING"],
                    ["李静", "li jing"],
                    ["王强", "wang  qiang"],
                    ["麦当劳公司", "MCDONALD'S"],
                ],
                formulas={
                    2: "=PROPER(B{r})",
                    3: '="Dear "&PROPER(B{r})&","',
                },
                input_cols={0, 1},
                result_cols={2, 3},
            ),
        ],
        why=[
            "PROPER 把每个单词的首字母大写、其余转小写；单词以空格、连字符等分隔，所以 O'NEIL 会变成 O'Neil。",
            "PROPER 不认识缩写：IBM 会被改成 Ibm，McDonald 会变成 Mcdonald，这类情况要手工修正或建对照表。",
            "多余空格不会被去掉：\"wang  qiang\" 规范化后仍是双空格，需要再套 TRIM。",
            "中文不受影响，但中英混排时中文后面的英文字母仍会被当成新单词首字母大写，输出前要抽检。",
        ],
        widths=[12, 18, 18, 22],
    )
)

_add(
    ExampleSpec(
        key="CLEAN",
        sheet="CLEAN 案例",
        title="CLEAN：清掉导入数据里的不可见字符",
        scene="商业",
        intro=(
            "系统导出的文本末尾带制表符、换行符，肉眼看不见，却会让 VLOOKUP 和去重全部失准。"
            "CLEAN 去掉 ASCII 0–31 的控制字符，长度立刻对得上。"
        ),
        tables=[
            TableSpec(
                caption="导入的物料描述（B 列含制表符/换行符）",
                headers=["原始文本", "字符数", "CLEAN 后", "清理后字符数", "长度差"],
                rows=[
                    ["轴承\t6204"],
                    ["密封圈\n30×50"],
                    ["润滑油\t\t5L"],
                    ["皮带 A-1200"],
                ],
                formulas={
                    1: "=LEN(A{r})",
                    2: "=CLEAN(A{r})",
                    3: "=LEN(C{r})",
                    4: "=B{r}-D{r}",
                },
                input_cols={0},
                result_cols={1, 2, 3, 4},
            ),
        ],
        why=[
            "CLEAN 删除 ASCII 0–31 的控制字符（制表符、换行、回车等），但不删除普通空格——空格要用 TRIM 处理。",
            "从网页复制的文本还常带“不换行空格”（CHAR(160)），CLEAN 管不了，要 SUBSTITUTE(A2,CHAR(160),\"\")。",
            "长度差 = 原长度 − 清理后长度，正好说明“看不见的字符有几个”，是排查匹配失败最快的方法。",
            "清洗顺序建议：CLEAN（控制字符）→ TRIM（空格）→ SUBSTITUTE（特殊符号）→ 再查找/去重。",
        ],
        widths=[22, 8, 22, 12, 8],
    )
)

_add(
    ExampleSpec(
        key="NOT",
        sheet="NOT 案例",
        title="NOT：把“已完成”反过来筛",
        scene="生产",
        intro=(
            "工单状态只有“已完成/未完成”两种。与其写两个条件，"
            "不如用 NOT(状态=\"已完成\") 直接取反，公式更短也更不容易写错。"
        ),
        tables=[
            TableSpec(
                caption="工单状态（D 列取反，E 列给结论）",
                headers=["工单号", "产品", "状态", "是否未完成", "是否需跟进"],
                rows=[
                    ["WO-1001", "轴承座", "已完成"],
                    ["WO-1002", "端盖", "未完成"],
                    ["WO-1003", "法兰", "未完成"],
                    ["WO-1004", "齿轮", "已完成"],
                ],
                formulas={
                    3: '=NOT(C{r}="已完成")',
                    4: '=IF(NOT(C{r}="已完成"),"需跟进","结案")',
                },
                input_cols={0, 1, 2},
                result_cols={3, 4},
            ),
            TableSpec(
                caption="统计（布尔值参与算术会自动变成 1/0）",
                headers=["指标", "数量"],
                rows=[["未完成工单数"], ["已完成工单数"]],
                formulas={
                    1: [
                        "=SUMPRODUCT(--($C${d0}:$C${e0}<>\"已完成\"))",
                        "=SUMPRODUCT(--($C${d0}:$C${e0}=\"已完成\"))",
                    ]
                },
                result_cols={1},
            ),
        ],
        why=[
            "NOT 只有一个参数，返回相反的逻辑值：NOT(TRUE)=FALSE。它不是为了炫技，而是让“不等于”语义更清楚。",
            "绝大多数场景可以直接写 C2<>\"已完成\"，只有在组合 AND/OR 时才必须用 NOT 包裹整个条件。",
            "TRUE/FALSE 参与加减乘会变成 1/0；前面加 -- 或 *1 是把逻辑数组转成数字数组的常用写法。",
            "对整片区域做取反统计时直接用 <> 比较（--(区域<>\"已完成\")），既等价又比 NOT 快，也避免数组求值的版本差异。",
        ],
        widths=[12, 10, 10, 12, 12],
    )
)


# --------------------------------------------------------------------------
# VBA (macro) examples
# --------------------------------------------------------------------------
@dataclass
class VbaSpec:
    """A macro case: source sheet, static result preview and the exact inputs."""

    key: str
    title: str
    scene: str
    intro: str
    tables: list[TableSpec]
    result_intro: str
    result_tables: list[TableSpec]
    params: list[tuple[str, str, str]]
    why: list[str]
    widths: list[int] = field(default_factory=list)
    result_widths: list[int] = field(default_factory=list)
    # Extra source sheets for macros that read more than one worksheet.
    extra_sheets: list[tuple[str, list[TableSpec]]] = field(default_factory=list)
    # True when the macro rewrites the cells it reads (masking, scrambling):
    # the usual "it never touches this sheet" note would be a lie.
    in_place: bool = False


VBA_SPECS: list[VbaSpec] = []


def _add_vba(spec: VbaSpec) -> None:
    VBA_SPECS.append(spec)


def _write_header(
    ws,
    *,
    title: str,
    sub: str,
    intro: str,
    ncols: int,
    legend: bool,
    legend_entries: list[tuple[str, str, str]] | None = None,
) -> None:
    _merge_text(ws, 1, title, ncols, font=TITLE_FONT, fill=NAVY, min_height=30)
    _merge_text(
        ws,
        2,
        sub,
        ncols,
        font=SCENE_FONT,
        align=Alignment(horizontal="left", vertical="center", wrap_text=True),
    )
    _merge_text(ws, 3, intro, ncols, font=BODY_FONT, fill=ORANGE_LIGHT, min_height=26)
    if legend:
        entries = _legend_entries(ws, ncols, legend_entries)
        for idx, (label, fill, color) in enumerate(entries, start=1):
            cell = ws.cell(row=4, column=idx, value=label)
            cell.font = Font(name=FONT, size=9, bold=True, color=color)
            cell.fill = _fill(fill)
            cell.border = BORDER
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        _fit_row(
            ws,
            4,
            [(label, _col_units(ws, idx) - 1.5) for idx, (label, _, _) in enumerate(entries, start=1)],
            font_size=9,
            minimum=18,
        )


def _write_tables(ws, tables: list[TableSpec], start: int, as_result: bool = False) -> int:
    if as_result:
        for table in tables:
            if not table.result_cols:
                table.result_cols = set(range(len(table.headers)))
    tokens: dict[str, int] = {}
    row = start
    for index, table in enumerate(tables):
        header = _next_header_row(tables, start, index)
        tokens[f"h{index}"] = header
        tokens[f"d{index}"] = header + 1
        tokens[f"e{index}"] = header + len(table.rows)
        row = _build_table(ws, table, row, tokens, output=as_result or bool(table.result_cols))
    return row


def _next_header_row(tables: list[TableSpec], start: int, index: int) -> int:
    row = start
    for table in tables[:index]:
        row += 2 + 1 + len(table.rows)
    return row + 1


def _write_notes(ws, row: int, ncols: int, heading: str, notes: list[str], color: str) -> int:
    font_head = WHY_HEAD_FONT if color == PURPLE_LIGHT else Font(name=FONT, size=11, bold=True, color=ORANGE)
    _merge_text(ws, row, heading, ncols, font=font_head, fill=color, min_height=22)
    for offset, text in enumerate(notes):
        _merge_text(ws, row + 1 + offset, text, ncols, font=WHY_FONT, fill=color, min_height=20)
    return row + len(notes) + 2


def build_vba(spec: VbaSpec) -> Path:
    wb = Workbook()
    wb.calculation.fullCalcOnLoad = True

    ws = wb.active
    ws.title = "案例数据"
    ncols = max(len(t.headers) for t in spec.tables)
    for idx, width in enumerate(spec.widths[:ncols], start=1):
        ws.column_dimensions[get_column_letter(idx)].width = width
    _write_header(
        ws,
        title=spec.title,
        sub=f"场景：{spec.scene}　|　对应宏：{spec.key}　|　这是运行前的原始数据（黄色格子）",
        intro=spec.intro,
        ncols=ncols,
        legend=True,
    )
    row = _write_tables(ws, spec.tables, 6)
    _write_notes(
        ws,
        row,
        ncols,
        "运行前请注意",
        [
            (
                "宏会直接改动本表的格子，把原始值替换掉——先留一份副本，跑错了可以点『撤销运行』还原。"
                if spec.in_place
                else "宏只读取数据、不改动本表（去重、拆分、合并都会写到新表或新文件），所以可以放心先跑一遍看结果。"
            ),
            f"打开「{spec.key}」的参数页，按『怎么用』工作表里的取值逐项填好，再执行即可。",
        ],
        ORANGE_LIGHT,
    )
    ws.freeze_panes = "A6"
    ws.sheet_view.showGridLines = False
    ws.sheet_properties.tabColor = TAB_INPUT

    for extra_name, extra_tables in spec.extra_sheets:
        extra = wb.create_sheet(extra_name)
        xcols = max(len(t.headers) for t in extra_tables)
        for idx, width in enumerate(spec.widths[:xcols], start=1):
            extra.column_dimensions[get_column_letter(idx)].width = width
        _write_header(
            extra,
            title=f"{spec.title}　—　{extra_name}",
            sub=f"场景：{spec.scene}　|　对应宏：{spec.key}　|　第二个数据工作表（黄色格子）",
            intro="同一个工作簿里的另一张表：宏会把它一起扫，命中的行也一并抄出来。",
            ncols=xcols,
            legend=True,
        )
        _write_tables(extra, extra_tables, 6)
        extra.freeze_panes = "A6"
        extra.sheet_view.showGridLines = False
        extra.sheet_properties.tabColor = TAB_INPUT

    preview = wb.create_sheet("结果预览")
    pcols = max(len(t.headers) for t in spec.result_tables)
    for idx, width in enumerate((spec.result_widths[:pcols] or spec.widths[:pcols]), start=1):
        preview.column_dimensions[get_column_letter(idx)].width = width
    _write_header(
        preview,
        title=f"{spec.title}　—　结果预览",
        sub=f"对应的宏：{spec.key}　|　这里是运行后的样子（静态快照，方便对照）",
        intro=spec.result_intro,
        ncols=pcols,
        legend=True,
        legend_entries=LEGEND_OUTPUT,
    )
    prow = _write_tables(preview, spec.result_tables, 6, as_result=True)
    _write_notes(
        preview,
        prow,
        pcols,
        "这一页是快照",
        ["真实运行时，结果是宏根据你的数据现场生成的；本页只是把预期结果先摆出来，方便你核对。"],
        PURPLE_LIGHT,
    )
    preview.freeze_panes = "A6"
    preview.sheet_view.showGridLines = False
    preview.sheet_properties.tabColor = TAB_OUTPUT

    howto = wb.create_sheet("怎么用")
    how_to_widths = {"A": 24, "B": 30, "C": 56}
    for col, width in how_to_widths.items():
        howto.column_dimensions[col].width = width
    _write_header(
        howto,
        title="怎么用这份案例",
        sub=f"宏：{spec.key}　|　照下面的参数填，就能得到「结果预览」里的结果",
        intro="黄色一步是必填项；填完点「生成代码」，按提示运行即可。",
        ncols=3,
        legend=True,
    )
    header_row = 6
    how_to_labels = ["参数", "这一栏填什么", "说明"]
    for idx, text in enumerate(how_to_labels, start=1):
        cell = howto.cell(row=header_row, column=idx, value=text)
        cell.font = HEADER_FONT
        cell.fill = _fill(BLUE)
        cell.border = BORDER
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    _fit_row(
        howto,
        header_row,
        [(text, _col_units(howto, idx) - 1.5) for idx, text in enumerate(how_to_labels, start=1)],
        font_size=HEADER_FONT.sz or 10,
        minimum=26,
    )
    for offset, (label, value, note) in enumerate(spec.params):
        row = header_row + 1 + offset
        spans: list[tuple[object, float]] = []
        for col, text in enumerate((label, value, note), start=1):
            cell = howto.cell(row=row, column=col, value=text)
            cell.font = BOLD_FONT if col == 2 else BODY_FONT
            cell.border = BORDER
            cell.fill = _fill(YELLOW_LIGHT if col == 2 else GREY)
            cell.alignment = Alignment(vertical="center", wrap_text=True)
            spans.append((text, _col_units(howto, col) - 1.5))
        _fit_row(howto, row, spans, font_size=BODY_FONT.sz or 10, minimum=MIN_ROW)
    notes_row = header_row + len(spec.params) + 2
    _write_notes(howto, notes_row, 3, "为什么这样设置", spec.why, PURPLE_LIGHT)
    howto.sheet_view.showGridLines = False
    howto.sheet_properties.tabColor = TAB_GUIDE

    OUT_DIR.mkdir(parents=True, exist_ok=True)
    path = OUT_DIR / f"{spec.key}.xlsx"
    wb.save(path)
    return path



_add_vba(
    VbaSpec(
        key="MERGESHEETS",
        title="合并工作表：把三个月的月考分表并成一张",
        scene="学校",
        intro=(
            "教务每月导出一张月考分表，工作表名依次是「9月」「10月」「11月」，列结构完全相同。"
            "手工复制粘贴容易漏人，MERGESHEETS 一次并成「汇总数据」。"
        ),
        tables=[
            TableSpec(
                caption="9月工作表（每张表结构一致）",
                headers=["学号", "姓名", "班级", "月考总分"],
                rows=[
                    ["S001", "张明", "高一(1)班", 268],
                    ["S002", "李静", "高一(1)班", 285],
                    ["S003", "王强", "高一(2)班", 251],
                ],
                input_cols={0, 1, 2, 3},
            ),
            TableSpec(
                caption="10月工作表",
                headers=["学号", "姓名", "班级", "月考总分"],
                rows=[
                    ["S001", "张明", "高一(1)班", 274],
                    ["S002", "李静", "高一(1)班", 291],
                    ["S004", "赵敏", "高一(2)班", 263],
                ],
                input_cols={0, 1, 2, 3},
            ),
            TableSpec(
                caption="11月工作表",
                headers=["学号", "姓名", "班级", "月考总分"],
                rows=[
                    ["S001", "张明", "高一(1)班", 280],
                    ["S003", "王强", "高一(2)班", 259],
                ],
                input_cols={0, 1, 2, 3},
            ),
        ],
        result_intro="汇总后每个人的每次月考各占一行，行尾多出一列记录来源月份，方便按月对比。",
        result_tables=[
            TableSpec(
                caption="汇总数据（新建工作表）",
                headers=["学号", "姓名", "班级", "月考总分", "来源工作表"],
                rows=[
                    ["S001", "张明", "高一(1)班", 268, "9月"],
                    ["S002", "李静", "高一(1)班", 285, "9月"],
                    ["S003", "王强", "高一(2)班", 251, "9月"],
                    ["S001", "张明", "高一(1)班", 274, "10月"],
                    ["S002", "李静", "高一(1)班", 291, "10月"],
                    ["S004", "赵敏", "高一(2)班", 263, "10月"],
                    ["S001", "张明", "高一(1)班", 280, "11月"],
                    ["S003", "王强", "高一(2)班", 259, "11月"],
                ],
            )
        ],
        params=[
            ("汇总表名称", "汇总数据", "不能和已有工作表重名，重名时宏会提示。"),
            ("表头处理", "保留首行", "每张表都带表头，只在汇总表里保留一份。"),
            ("只合并指定前缀", "（留空）", "填“11月”就只合并 11 月开头的表，适合分批处理。"),
        ],
        why=[
            "合并前必须保证列顺序一致：宏按位置拼接，不认列标题，第二张表把“班级”放到第 2 列就会错位。",
            "保留首行只保留一次，否则汇总表每 30 行就插一行表头，后续透视表会把它当数据。",
            "隐藏的工作表默认不参与合并，这是保护性的设计；确实要合并就先取消隐藏。",
            "合并结果写在新表里，原表完全不动，跑错了删掉汇总表重来即可。",
        ],
        widths=[10, 10, 12, 12, 12],
        result_widths=[10, 10, 12, 12, 14],
    )
)

_add_vba(
    VbaSpec(
        key="SPLITBYCOLUMN",
        title="按区域拆分：一张订单表拆成三张",
        scene="商业",
        intro=(
            "销售总表把华东、华北、华南混在一起，三个区域经理各要自己那份。"
            "按「区域」列拆分，一次生成三张工作表。"
        ),
        tables=[
            TableSpec(
                caption="订单总表（按 C 列区域拆分）",
                headers=["订单号", "客户", "区域", "金额"],
                rows=[
                    ["SO-1001", "晨光文具", "华东", 12800.0],
                    ["SO-1002", "华南纸业", "华南", 8600.0],
                    ["SO-1003", "金桥电子", "华北", 21500.0],
                    ["SO-1004", "广源贸易", "华南", 4300.0],
                    ["SO-1005", "恒信物流", "华北", 7400.0],
                    ["SO-1006", "东方办公", "华东", 9800.0],
                    ["SO-1007", "南方文具", "华南", 3200.0],
                    ["SO-1008", "北方商贸", "华北", 15600.0],
                ],
                fmts={3: MONEY},
                input_cols={0, 1, 2, 3},
            )
        ],
        result_intro="每个区域变成一张独立工作表，表头自动带上，工作簿结构一眼看清。",
        result_tables=[
            TableSpec(
                caption="拆分后的工作表「华东」（3 行）",
                headers=["订单号", "客户", "区域", "金额"],
                rows=[
                    ["SO-1001", "晨光文具", "华东", 12800.0],
                    ["SO-1006", "东方办公", "华东", 9800.0],
                ],
                fmts={3: MONEY},
            ),
            TableSpec(
                caption="工作表「华北」（2 行）",
                headers=["订单号", "客户", "区域", "金额"],
                rows=[
                    ["SO-1003", "金桥电子", "华北", 21500.0],
                    ["SO-1005", "恒信物流", "华北", 7400.0],
                    ["SO-1008", "北方商贸", "华北", 15600.0],
                ],
                fmts={3: MONEY},
            ),
            TableSpec(
                caption="工作表「华南」（3 行）",
                headers=["订单号", "客户", "区域", "金额"],
                rows=[
                    ["SO-1002", "华南纸业", "华南", 8600.0],
                    ["SO-1004", "广源贸易", "华南", 4300.0],
                    ["SO-1007", "南方文具", "华南", 3200.0],
                ],
                fmts={3: MONEY},
            ),
        ],
        params=[
            ("源工作表名称", "订单总表", "要拆分的那张表，必须已经存在于当前工作簿。"),
            ("拆分依据列", "C", "填列字母；区域、部门、销售员这类离散字段最合适。"),
            ("表头处理", "保留首行", "每张新表都复制一份表头，直接发给区域经理就能用。"),
        ],
        why=[
            "拆分依据列必须是“分类”而不是“金额/日期”这类连续值，否则会生成上百张表。",
            "工作表名会自动清理 Excel 不允许的字符（\\ / ? * [ ]），并自动去重，不会因为两个区域都叫“华东”而覆盖。",
            "源表数据不删不减，拆分只是复制；拆分后修改原表，新表不会跟着变，需要重新跑一次。",
            "空值也会被当成一个分组（生成一张“空白”表），拆之前先把区域列的空格补全。",
        ],
        widths=[12, 14, 10, 12],
        result_widths=[12, 14, 10, 12],
    )
)

_add_vba(
    VbaSpec(
        key="RENAMESHEETS",
        title="批量重命名：把 10 张班表改成「成绩-01…」",
        scene="学校",
        intro=(
            "月考后每个班一张工作表，名字杂七杂八（“高一1班”“一(1)”“1班”）。"
            "统一改成「成绩-01」到「成绩-10」，排序和归档都省事。"
        ),
        tables=[
            TableSpec(
                caption="当前工作簿里的工作表（按标签顺序）",
                headers=["原工作表名", "顺序"],
                rows=[
                    ["高一1班", 1],
                    ["高一2班", 2],
                    ["高一3班", 3],
                    ["高二1班", 4],
                    ["高二2班", 5],
                ],
                input_cols={0},
            )
        ],
        result_intro="重命名只改标签，不动内容，公式和引用会自动跟着更新。",
        result_tables=[
            TableSpec(
                caption="重命名后",
                headers=["新工作表名", "原工作表名"],
                rows=[
                    ["成绩-01", "高一1班"],
                    ["成绩-02", "高一2班"],
                    ["成绩-03", "高一3班"],
                    ["成绩-04", "高二1班"],
                    ["成绩-05", "高二2班"],
                ],
            )
        ],
        params=[
            ("名称前缀", "成绩", "前缀可以是中文、英文或数字组合，长度受 31 字符限制。"),
            ("前缀与序号之间的分隔符", "-", "填“-”得到“成绩-01”；留空则得到“成绩01”。"),
            ("起始序号", "1", "从 1 开始；想保留原有编号就填 11 之类。"),
        ],
        why=[
            "序号位数按工作表数量自动补零：5 张表用两位（01–05），12 张表也是两位，超过 99 张才升到三位。",
            "重命名不会改变工作表的先后顺序；需要按名字排序请用 SHEETMANAGER。",
            "隐藏的工作表默认跳过，避免把后台配置表也改掉。",
            "公式里引用了旧表名（如 '高一1班'!B2）会自动更新为新名字，不用手工改。",
        ],
        widths=[18, 8],
        result_widths=[14, 18],
    )
)

_add_vba(
    VbaSpec(
        key="DELETEBLANKROWS",
        title="删除空白行：把报工表里的空行清干净",
        scene="生产",
        intro=(
            "车间报工表由多人填写，中间常夹着整行空白，或者只写了备注没写产量的空行。"
            "这些行会让筛选、求和和透视表都变慢甚至算错。"
        ),
        tables=[
            TableSpec(
                caption="报工表（第 3、6、8 行是空白行）",
                headers=["工单号", "工序", "数量", "报工人"],
                rows=[
                    ["WO-1001", "冲压", 320, "李强"],
                    [None, None, None, None],
                    ["WO-1002", "焊接", 180, "王芳"],
                    ["WO-1003", "装配", 240, "张伟"],
                    [None, None, None, None],
                    ["WO-1004", "包装", 300, "刘洋"],
                    [None, "备注：待补", None, None],
                ],
                input_cols={0, 1, 2, 3},
            )
        ],
        result_intro="空白行被整行删除，行号连续，求和与透视表不会再被空行打断。",
        result_tables=[
            TableSpec(
                caption="删除后（5 行数据，行号连续）",
                headers=["工单号", "工序", "数量", "报工人"],
                rows=[
                    ["WO-1001", "冲压", 320, "李强"],
                    ["WO-1002", "焊接", 180, "王芳"],
                    ["WO-1003", "装配", 240, "张伟"],
                    ["WO-1004", "包装", 300, "刘洋"],
                ],
            )
        ],
        params=[
            ("工作表名称", "报工表", "只处理这一张表，其他工作表不受影响。"),
            ("判空关键列", "A", "填 A 表示“工单号为空就删”；留空表示整行都空才删。"),
        ],
        why=[
            "整行空白和“只填了备注”是两种空行：默认整行为空才删，所以第 8 行（有备注）会被保留。",
            "填了关键列（如 A 列）后，判空只看这一列，适合“主键缺失的行就是废行”的场景。",
            "删除是物理删除，不能撤销；跑之前先另存一份，或在副本上先试。",
            "空白行里的单元格如果含公式返回的 \"\"，Excel 认为它不是空，删除前先用“定位条件 → 空值”确认。",
        ],
        widths=[12, 10, 10, 10],
        result_widths=[12, 10, 10, 10],
    )
)

_add_vba(
    VbaSpec(
        key="REPLACEINRANGE",
        title="区域内批量替换：只改明细表里的旧料号",
        scene="商业",
        intro=(
            "供应商把料号从 SKU-1001 改成了 P-1001，但只有「明细」表需要换，"
            "「历史归档」那张表要保留原样。全表替换会误伤，限定区域才安全。"
        ),
        tables=[
            TableSpec(
                caption="料号对照（只作参考，不参与替换）",
                headers=["旧料号", "新料号"],
                rows=[["SKU-1001", "P-1001"], ["SKU-1002", "P-1002"], ["SKU-1003", "P-1003"]],
                input_cols={0, 1},
            ),
            TableSpec(
                caption="明细表（B 列需要替换）",
                headers=["订单号", "料号", "数量"],
                rows=[
                    ["SO-2001", "SKU-1001", 40],
                    ["SO-2002", "SKU-1002", 25],
                    ["SO-2003", "SKU-1003", 12],
                    ["SO-2004", "SKU-1001", 60],
                ],
                input_cols={0, 1, 2},
            ),
        ],
        result_intro="只有「明细」表的 B 列被替换，其他工作表和历史归档完全不变。",
        result_tables=[
            TableSpec(
                caption="明细表（替换后）",
                headers=["订单号", "料号", "数量"],
                rows=[
                    ["SO-2001", "P-1001", 40],
                    ["SO-2002", "P-1002", 25],
                    ["SO-2003", "P-1003", 12],
                    ["SO-2004", "P-1001", 60],
                ],
            )
        ],
        params=[
            ("工作表名称", "明细", "替换只在当前工作簿的这张表里发生。"),
            ("限定区域", "B2:B1000", "不填则整表；限定到列能避免改到标题和备注。"),
            ("查找内容", "SKU-1001", "区分大小写时，sku-1001 不会被替换。"),
            ("替换为", "P-1001", "留空表示删除查到的内容。"),
            ("区分大小写", "否", "料号通常统一大写，选“否”更宽容；要精确匹配就选“是”。"),
            ("匹配方式", "整格相同", "“整格相同”避免把 SKU-10011 里的 SKU-1001 也换掉。"),
        ],
        why=[
            "“包含”模式会做子串替换：SKU-1001 命中后，SKU-10010 也会被改成 P-10010，料号场景务必选“整格相同”。",
            "替换前先备份：Excel 的撤销在宏执行后不可靠，改错了只能靠备份。",
            "区域限定到具体列（B2:B1000）比整表安全，标题行和备注列不会被波及。",
            "一次只能替换一组内容；要批量替换多组，把对照表交给循环逻辑，或重复运行多次。",
        ],
        widths=[14, 14, 10],
        result_widths=[14, 14, 10],
    )
)

_add_vba(
    VbaSpec(
        key="EXPORTPDF",
        title="导出 PDF：把三张报表各存一份 PDF",
        scene="会计",
        intro=(
            "月末要把资产负债表、利润表、现金流量表发给管理层，对方只看 PDF。"
            "按工作表逐个导出，文件名就是工作表名，省去一页页打印。"
        ),
        tables=[
            TableSpec(
                caption="当前工作簿的工作表",
                headers=["工作表名", "用途"],
                rows=[
                    ["资产负债表", "月末余额"],
                    ["利润表", "本月损益"],
                    ["现金流量表", "本月现金流"],
                ],
                input_cols={0, 1},
            ),
            TableSpec(
                caption="利润表内容（节选）",
                headers=["项目", "本月金额", "本年累计"],
                rows=[
                    ["营业收入", 860000.0, 9420000.0],
                    ["营业成本", 512000.0, 5680000.0],
                    ["管理费用", 96000.0, 1080000.0],
                    ["净利润", 252000.0, 2660000.0],
                ],
                fmts={1: MONEY, 2: MONEY},
                input_cols={0, 1, 2},
            ),
        ],
        result_intro="每个工作表生成一个 PDF，放在指定文件夹里，文件名与工作表名一致。",
        result_tables=[
            TableSpec(
                caption="输出文件夹内容",
                headers=["文件名", "来源工作表", "页数"],
                rows=[
                    ["资产负债表.pdf", "资产负债表", 1],
                    ["利润表.pdf", "利润表", 1],
                    ["现金流量表.pdf", "现金流量表", 1],
                ],
            )
        ],
        params=[
            ("源 Excel 文件", "（留空）", "留空表示用当前打开的工作簿；也可以指定别的 .xlsx 路径。"),
            ("导出方式", "按工作表逐个导出", "选“整本一个 PDF”则只生成一个文件，按工作表顺序合并。"),
            ("输出文件夹", "D:\\报表\\2026-12", "目录不存在时会自动创建，不会覆盖同名文件以外的内容。"),
        ],
        why=[
            "隐藏工作表默认不导出，这是有意的：参数表、辅助计算表不该出现在给管理层的 PDF 里。",
            "导出的是“打印区域 + 页面设置”的效果，先在“页面布局”里设好缩放和页边距，PDF 才不会断行。",
            "逐表导出适合分发，整本导出适合归档；整本导出时工作表顺序就是 PDF 的页序。",
            "文件名冲突会自动加序号，不会悄悄覆盖上一版。",
        ],
        widths=[16, 16],
        result_widths=[18, 16, 8],
    )
)

_add_vba(
    VbaSpec(
        key="DEDUPEROWS",
        title="多列去重：同一个学生同一门课只留最后一条",
        scene="学校",
        intro=(
            "选课系统导出两次，同一个学号同一门课出现两遍，成绩还改过。"
            "按「学号 + 课程」判断重复，保留最后一次记录。"
        ),
        tables=[
            TableSpec(
                caption="报名表（学号 + 课程重复，成绩以后一次为准）",
                headers=["学号", "姓名", "课程", "成绩"],
                rows=[
                    ["S001", "张明", "物理", 82],
                    ["S001", "张明", "化学", 76],
                    ["S002", "李静", "物理", 91],
                    ["S001", "张明", "物理", 88],
                    ["S003", "王强", "物理", 67],
                    ["S002", "李静", "物理", 93],
                    ["S003", "王强", "化学", 71],
                    ["S001", "张明", "化学", 79],
                ],
                input_cols={0, 1, 2, 3},
            )
        ],
        result_intro="每个「学号 + 课程」只剩一行，成绩取最后一次录入的值。",
        result_tables=[
            TableSpec(
                caption="结果表（保留最后一次）",
                headers=["学号", "姓名", "课程", "成绩"],
                rows=[
                    ["S001", "张明", "物理", 88],
                    ["S002", "李静", "物理", 93],
                    ["S003", "王强", "物理", 67],
                    ["S001", "张明", "化学", 79],
                    ["S003", "王强", "化学", 71],
                ],
            )
        ],
        params=[
            ("源工作表名称", "报名表", "去重只读这张表，原表不动。"),
            ("判断重复的关键列", "A,C", "多列用逗号隔开：表示“学号 + 课程”一起相同的才算重复。"),
            ("保留哪一条", "最后一次", "成绩修订过就用“最后一次”；先录入的为准就选“第一次”。"),
            ("表头行数", "1", "表头不参与比较，也不会被删。"),
            ("结果表名称", "去重结果", "新表另存，方便和原表对照。"),
        ],
        why=[
            "单列去重会把“张明选了物理又选了化学”误删，多列组合才能表达“同一个学生同一门课”。",
            "关键列要填列字母而不是列标题，多列用英文逗号分隔。",
            "“保留最后一次”依赖数据原有的先后顺序，先去排序再运行，结果才符合业务预期。",
            "去重只按关键列比较，其余列取保留那条的整行内容，不会做字段合并。",
        ],
        widths=[10, 10, 10, 8],
        result_widths=[10, 10, 10, 8],
    )
)

_add_vba(
    VbaSpec(
        key="UNMERGEANDFILL",
        title="取消合并并填充：让车间列能筛选能排序",
        scene="生产",
        intro=(
            "排产表为了好看把同一个车间的单元格合并了，结果一筛选就只剩第一行有车间名。"
            "取消合并并把值填满整个区域，数据才真正可用。"
        ),
        tables=[
            TableSpec(
                caption="排产表（A 列原本是合并单元格，这里显示为只有首行有值）",
                headers=["车间", "产线", "工单", "计划产量"],
                rows=[
                    ["冲压车间", "A 线", "WO-3001", 1200],
                    [None, "B 线", "WO-3002", 900],
                    [None, "C 线", "WO-3003", 700],
                    ["装配车间", "A 线", "WO-3004", 1500],
                    [None, "B 线", "WO-3005", 1100],
                ],
                input_cols={0, 1, 2, 3},
            )
        ],
        result_intro="取消合并后每个单元格都有值，按车间筛选、按车间汇总都能正常工作。",
        result_tables=[
            TableSpec(
                caption="处理后的排产表",
                headers=["车间", "产线", "工单", "计划产量"],
                rows=[
                    ["冲压车间", "A 线", "WO-3001", 1200],
                    ["冲压车间", "B 线", "WO-3002", 900],
                    ["冲压车间", "C 线", "WO-3003", 700],
                    ["装配车间", "A 线", "WO-3004", 1500],
                    ["装配车间", "B 线", "WO-3005", 1100],
                ],
            )
        ],
        params=[
            ("工作表名称", "排产表", "只处理这一张表。"),
            ("处理区域", "A2:A200", "限定到需要填充的那一列，避免把其他合并标题也拆开。"),
        ],
        why=[
            "合并单元格在 Excel 里只有左上角存值，其余位置是空的；这就是筛选后“车间名丢了”的原因。",
            "宏的顺序是“先取消合并，再把左上角的值填满原区域”，所以不会丢数据。",
            "处理区域要包含所有合并块，漏掉最后一块就会有一列空着。",
            "如果合并区域里本来就有不同的值（合并会丢值），取消合并后只会保留左上角那个，运行前先确认。",
        ],
        widths=[14, 10, 12, 12],
        result_widths=[14, 10, 12, 12],
    )
)

_add_vba(
    VbaSpec(
        key="MERGEDOWN",
        title="自动向下合并：把重复的门店名并成一格",
        scene="零售",
        intro=(
            "门店排班表里，同一家门店占了好几行，门店名重复写了很多遍，打印出来显得杂乱。"
            "把上下相邻、内容相同的单元格合并成一块，表格立刻清爽，还能顺手指定文字靠哪边。"
        ),
        tables=[
            TableSpec(
                caption="排班表（门店列有连续重复值）",
                headers=["门店", "班次", "员工"],
                rows=[
                    ["城东店", "早班", "张三"],
                    ["城东店", "中班", "李四"],
                    ["城东店", "晚班", "王五"],
                    ["城西店", "早班", "赵六"],
                    ["城西店", "晚班", "钱七"],
                    ["城北店", "中班", "孙八"],
                ],
                input_cols={0, 1, 2},
            )
        ],
        result_intro=(
            "门店列合并成三块（城东店 3 行、城西店 2 行、城北店 1 行），"
            "文字按选择的「左上」对齐；班次和员工列完全没动。"
        ),
        result_tables=[
            TableSpec(
                caption="合并后的排班表（空格表示已并入上面的单元格）",
                headers=["门店", "班次", "员工"],
                rows=[
                    ["城东店", "早班", "张三"],
                    [None, "中班", "李四"],
                    [None, "晚班", "王五"],
                    ["城西店", "早班", "赵六"],
                    [None, "晚班", "钱七"],
                    ["城北店", "中班", "孙八"],
                ],
            )
        ],
        params=[
            ("工作表名称", "排班表", "留空则处理当前活动工作表。"),
            ("处理区域", "A2:A200", "只框选门店这一列，班次和员工列保持原样。"),
            ("合并内容", "合并相同单元格", "只合并连续相同的值；选「合并空白单元格」时，有值的单元格会向下吞并紧跟其后的空白。"),
            ("合并后对齐方式", "左上", "可选左上到右下共 9 个方向，默认居中。"),
        ],
        why=[
            "每一列从上往下找「有值的那一格」：选「合并相同单元格」就把它下面连续相同的值并进来。",
            "选「合并空白单元格」时，改由这一格向下吞并紧跟其后的空白——区域最上面没有文字的空白保持不动。",
            "选「以上两项都要」则先并相同值、再吞空白，例如分组标题连同它下面的空行一起变成一块。",
            "每一列各自判断：只框选门店列时，旁边的班次、员工列完全不受影响。",
        ],
        widths=[14, 10, 10],
        result_widths=[14, 10, 10],
    )
)

_add_vba(
    VbaSpec(
        key="FUZZDATA",
        title="数据随机模糊：把真名真号换成「长得像」的假数据",
        scene="通用",
        intro=(
            "要把客户名单发给外部做演示，又不能让真实姓名、单位、电话流出去。"
            "宏把数据换成另一套看起来同样真实的假数据：数字换数字、人名换人名、单位换单位，"
            "连后缀都保留，但内容跟原表完全无关。"
        ),
        tables=[
            TableSpec(
                caption="待外发的客户名单（真实数据不能直接给出去）",
                headers=["姓名", "单位", "金额", "备注"],
                rows=[
                    ["张三", "计算机学院", 9887, "长期合作"],
                    ["李四", "计算机学院", 52301, "月结"],
                    ["王五", "山东农业大学", 660, "现结"],
                    ["赵六", "杭州华信科技有限公司", 1450.5, "季度结算"],
                    ["钱七", "北京协和医院", 0.67, "试用"],
                ],
                input_cols={0, 1, 2, 3},
            )
        ],
        result_intro=(
            "同一套结构、完全不同的内容：姓名变成另一个人名，学院/大学/公司还是学院/大学/公司，"
            "金额位数不变、数值全变；两行「计算机学院」在「相同单元格同结果」模式下换成同一个新学院。"
        ),
        result_tables=[
            TableSpec(
                caption="模糊后的名单（可以直接外发）",
                headers=["姓名", "单位", "金额", "备注"],
                rows=[
                    ["陈英", "大连纺织商贸学院", 7632, "长期合作"],
                    ["梁伟", "大连纺织商贸学院", 40128, "月结"],
                    ["周杰", "沈阳政法信息大学", 328, "现结"],
                    ["罗子", "太原嘉禾电子有限公司", 9200.8, "季度结算"],
                    ["医物", "太原安泰医院", 5.13, "试用"],
                ],
            )
        ],
        params=[
            ("工作表名称", "客户", "留空表示当前活动工作表；处理整个文件时忽略此项。"),
            ("处理区域", "A2:E7", "选「用户选择区域」时先在 Excel 里框选。"),
            ("处理范围", "用户选择区域", "也可以选「整个工作表」或「整个 EXCEL 文件（所有工作表）」。"),
            ("模糊方式", "相同单元格处理成同样数据", "想让同一个人名、同一家单位在表里保持一致，就选这一项。"),
        ],
        why=[
            "数字按位数逐位替换：9887 变 7632、1450.5 变 9200.8，位数和小数位都对得上，看不出是假的。",
            "机构名保留后缀（大学/学院/公司/医院…），主体换成「城市 + 行业 + 类型」，山东农业大学就成了沈阳政法信息大学。",
            "两个或三个汉字、首字是常见姓氏时按人名处理：张三变陈英、李四变梁伟。",
            "公式单元格自动跳过：公式照常算，算的是模糊后的假数据；合并块只写左上角，不会报错。",
        ],
        widths=[10, 26, 12, 12],
        result_widths=[10, 26, 12, 12],
    )
)

_add_vba(
    VbaSpec(
        key="MASKFIELDS",
        title="字段打码：名单外发前把姓名、手机号、证件号打上星号",
        scene="通用",
        intro=(
            "客户名单要发给外部做回访，姓名、手机号、身份证、银行卡都不能原样出去。"
            "宏按规则给每一格留下首尾几位、中间打星：张三 → 张*、13812348888 → 138****8888，"
            "位数和列宽都不变，形式还对得上，真实信息却已经看不见了。"
        ),
        tables=[
            TableSpec(
                caption="待外发的客户名单（真实姓名、号码需要打码）",
                headers=["姓名", "手机号", "身份证", "银行卡", "邮箱", "备注"],
                rows=[
                    ["张三", "13812348888", "110112199001011234", "6222021234567891234", "zhangsan@qq.com", "长期合作"],
                    ["李四海", "13900001111", "32010219851231002X", "6217000012345678", "lisi@163.com", "月结"],
                    ["欧阳修", "15912345678", "440304199203045678", "4367421234567890", "ouyang.xiu@126.com", "现结"],
                    ["王五", "18688889999", "110101200001019876", "6212261234567890123", "wangwu@company.cn", "现结"],
                ],
                input_cols={0, 1, 2, 3, 4, 5},
            )
        ],
        result_intro=(
            "姓名留首字（张*、李**、欧**），手机号留前 3 后 4（138****8888），"
            "身份证留前 4 后 4（1101**********1234），银行卡只留后 4 位（***************1234），"
            "邮箱留首字母和域名（z***@qq.com）；备注既不是号码也不是邮箱，按姓名规则变成 长***。"
        ),
        result_tables=[
            TableSpec(
                caption="打码后的名单（可以直接外发）",
                headers=["姓名", "手机号", "身份证", "银行卡", "邮箱", "备注"],
                rows=[
                    ["张*", "138****8888", "1101**********1234", "***************1234", "z***@qq.com", "长***"],
                    ["李**", "139****1111", "3201**********002X", "************5678", "l***@163.com", "月*"],
                    ["欧**", "159****5678", "4403**********5678", "************7890", "o***@126.com", "现*"],
                    ["王*", "186****9999", "1101**********9876", "***************0123", "w***@company.cn", "现*"],
                ],
            )
        ],
        params=[
            ("工作表名称", "案例数据", "留空表示当前活动工作表；处理整个文件时忽略此项。"),
            ("处理区域", "A8:F11", "选「用户选择区域」时先在 Excel 里框选；这份示例的数据在 A8:F11。"),
            ("处理范围", "用户选择区域", "也可以选「整个工作表」或「整个 EXCEL 文件（所有工作表）」。"),
            ("打码规则", "自动识别", "按内容判断号码类型；也可以指定单一规则，只打某一类字段。"),
        ],
        why=[
            "打码按内容判断：11 位且 1 开头当手机号，15/18 位当身份证，12~19 位当银行卡，带 @ 当邮箱，其余文本按姓名规则。",
            "保留的位数是「能对上人、看不出内容」的折中：手机留 3+4、身份证留 4+4、银行卡只留后 4。",
            "结果按文本写入并先把单元格设成文本格式，手机号、身份证不会变成 1.38E+10，列宽与其它格式不变。",
            "规则只依赖单元格内容，所以同一份内容每次运行的结果完全一样，重跑不会越跑越乱。",
            "公式单元格整格跳过：公式照常计算，它引用的单元格打完码后结果跟着变。",
        ],
        widths=[10, 15, 22, 22, 20, 14],
        result_widths=[10, 15, 22, 22, 20, 14],
        in_place=True,
    )
)

_add_vba(
    VbaSpec(
        key="AMOUNTWORDS",
        title="财务钱数大写：235.67 写成贰佰叁拾伍元陆角柒分",
        scene="会计",
        intro=(
            "报销单、发票、凭证上，金额后面都要跟一行财务大写，手工写既慢又容易写错角分。"
            "把报销金额选给宏，它按财务规则写成大写，可以写在下面一行，也可以直接替换原格。"
        ),
        tables=[
            TableSpec(
                caption="报销单（D 列是要翻译的金额，E 列留空给大写）",
                headers=["日期", "事由", "经办人", "金额"],
                rows=[
                    ["03-02", "外地出差交通费", "张三", 235.67],
                    ["03-05", "客户招待", "李四", 1280],
                    ["03-09", "办公用品", "王五", 96.5],
                    ["03-12", "退票手续费（红字）", "赵六", -58.9],
                ],
                input_cols={0, 1, 2, 3},
            )
        ],
        result_intro=(
            "每一笔金额下面多出一行大写：贰佰叁拾伍元陆角柒分、壹仟贰佰捌拾元整、"
            "玖拾陆元伍角、负伍拾捌元玖角；原数字原样保留。"
        ),
        result_tables=[
            TableSpec(
                caption="翻译后的报销单（大写写在金额下方一行）",
                headers=["日期", "事由", "经办人", "金额"],
                rows=[
                    ["03-02", "外地出差交通费", "张三", 235.67],
                    ["", "", "", "贰佰叁拾伍元陆角柒分"],
                    ["03-05", "客户招待", "李四", 1280],
                    ["", "", "", "壹仟贰佰捌拾元整"],
                    ["03-09", "办公用品", "王五", 96.5],
                    ["", "", "", "玖拾陆元伍角"],
                    ["03-12", "退票手续费（红字）", "赵六", -58.9],
                    ["", "", "", "负伍拾捌元玖角"],
                ],
            )
        ],
        params=[
            ("工作表名称", "报销单", "留空表示当前活动工作表。"),
            ("钱数区域", "D2:D5", "在 Excel 里框选要翻译的金额格。"),
            ("大写写在哪里", "在下方单元格生成大写", "另一项「在当前单元格直接大写」会把原格换成文字，公式也会被结果值取代。"),
        ],
        why=[
            "金额先一次性读到位再写：否则「写在下方」时，刚写进去的大写文字会被当成下一笔金额重新读取。",
            "整数补「整」，只有角时不补「整」（写「X角」），只有分时补「零X分」，和财务凭证的写法一致。",
            "按亿、万、个三级拆开，中间缺位补「零」：100000000.11 写成「壹亿元壹角壹分」。",
            "负数前面加「负」；非数字格和合并单元格的非左上角格自动跳过，不会写乱。",
        ],
        widths=[10, 20, 10, 12],
        result_widths=[10, 20, 10, 24],
    )
)

_add_vba(
    VbaSpec(
        key="SERIALNUMBERS",
        title="加序号：合并单元格前也能一行不差地编号",
        scene="学校",
        intro=(
            "学院列已经上下合并，一个学院占好几行，手工在左边敲序号很容易错位。"
            "让宏照着右边的合并块编号：一块数据配一个号，序号块也跟着合并成同样高。"
        ),
        tables=[
            TableSpec(
                caption="学生名单（学院列已上下合并；A 列留空给序号）",
                headers=["序号", "学院", "姓名"],
                rows=[
                    [None, "计算机学院", "张三"],
                    [None, "计算机学院", "李四"],
                    [None, "计算机学院", "王五"],
                    [None, "外国语学院", "赵六"],
                    [None, "外国语学院", "钱七"],
                    [None, "体育学院", "孙八"],
                ],
                input_cols={0, 1, 2},
                merge_cols={1},
            )
        ],
        result_intro=(
            "左边 A 列写好序号，并且跟着右边一起合并：计算机学院 3 行拿一个「一」，"
            "外国语学院 2 行拿「二」，体育学院「三」；换成字母就是从 A 开始的 A、B、C。"
        ),
        result_tables=[
            TableSpec(
                caption="编号后的名单（序号块与学院块一起合并）",
                headers=["序号", "学院", "姓名"],
                rows=[
                    ["一", "计算机学院", "张三"],
                    ["一", "计算机学院", "李四"],
                    ["一", "计算机学院", "王五"],
                    ["二", "外国语学院", "赵六"],
                    ["二", "外国语学院", "钱七"],
                    ["三", "体育学院", "孙八"],
                ],
                merge_cols={0, 1},
            )
        ],
        params=[
            ("工作表名称", "学生名单", "留空表示当前活动工作表。"),
            ("序号列区域", "A8:A13", "框选要放序号的那一列（数据左边空着的一列），序号就写在这一列。"),
            ("序号样式", "中文数字 一、二、三…", "也可以选阿拉伯数字、英文大写字母、英文小写字母。"),
            ("起始序号", "1", "想从 2 开始就填 2，后面的号自动顺延。"),
        ],
        why=[
            "宏从选区第一行往下走：右边单元格合并了几行，这一列的序号就合并成几行，一块数据配一个号。",
            "每走完一块序号加一，所以合并块占多行也不会跳号或重号。",
            "序号就写在选中的这一列，所以框选要放序号的空列（如 A8:A13）；右边是空的或这一列本来就有文字时，宏会拦下来提示选错列。",
            "字母序号按 26 进制顺延（Z 之后是 AA、AB）；中文数字覆盖 1~9999。",
        ],
        widths=[8, 14, 10],
        result_widths=[8, 14, 10],
    )
)

_add_vba(
    VbaSpec(
        key="FILLBLANKS",
        title="填充空白：把科目列的空白补成上一行",
        scene="会计",
        intro=(
            "费用明细按科目分组，第二行开始的科目格都是空的，看起来清楚，却不能透视。"
            "向下沿用上一行内容，把每一行都补成完整记录。"
        ),
        tables=[
            TableSpec(
                caption="费用明细（B 列科目只有每组首行有值）",
                headers=["日期", "科目", "部门", "金额"],
                rows=[
                    ["2026-12-02", "差旅费", "销售部", 1860.0],
                    ["2026-12-05", None, "技术部", 2480.0],
                    ["2026-12-11", "办公费", "行政部", 320.5],
                    ["2026-12-15", None, "财务部", 128.0],
                    ["2026-12-18", None, "技术部", 458.9],
                ],
                fmts={3: MONEY},
                input_cols={0, 1, 2, 3},
            )
        ],
        result_intro="每一行都带上完整科目，直接做透视表就能按科目汇总。",
        result_tables=[
            TableSpec(
                caption="填充后的明细",
                headers=["日期", "科目", "部门", "金额"],
                rows=[
                    ["2026-12-02", "差旅费", "销售部", 1860.0],
                    ["2026-12-05", "差旅费", "技术部", 2480.0],
                    ["2026-12-11", "办公费", "行政部", 320.5],
                    ["2026-12-15", "办公费", "财务部", 128.0],
                    ["2026-12-18", "办公费", "技术部", 458.9],
                ],
                fmts={3: MONEY},
            )
        ],
        params=[
            ("工作表名称", "费用明细", "只处理这张表。"),
            ("处理区域", "B2:B500", "填要补的那一列；多列可以分别运行。"),
            ("填充方式", "向下沿用上一行", "顺序敏感：必须先有分组首行，再向下填。"),
            ("固定填充值", "（留空）", "选“填固定值”时才用，比如统一填“待分类”。"),
        ],
        why=[
            "填充方向选错会把下一组的科目带到上一组，金额就归错了，务必确认分组是“首行有值、下面空白”。",
            "区域里相邻单元格是公式时，宏会把公式一起填下去并自动调整相对引用，常量则复制值。",
            "填充只是补全显示，不会合并分组；要不要合并由你决定，数据分析反而需要不合并。",
            "做完填充建议立刻做数据透视表验证：科目汇总金额应与原表合计一致。",
        ],
        widths=[14, 12, 12, 12],
        result_widths=[14, 12, 12, 12],
    )
)

_add_vba(
    VbaSpec(
        key="CLEANTEXT",
        title="文本清洗：清掉客户名里的空格、换行和 BOM",
        scene="商业",
        intro=(
            "CRM 导出的客户名带着首尾空格、单元格内换行，甚至开头还有看不见的 BOM。"
            "肉眼几乎一样，查找、去重、对账却全部失准。"
        ),
        tables=[
            TableSpec(
                caption="导出的客户名（C 列是清洗后的样子）",
                headers=["客户名（原始）", "字符数", "客户名（清洗后）", "清洗后字符数"],
                rows=[
                    ["  晨光文具  ", None, "晨光文具", None],
                    ["华南纸业\n", None, "华南纸业", None],
                    ["金桥电子\t", None, "金桥电子", None],
                    ["恒信物流", None, "恒信物流", None],
                ],
                formulas={1: "=LEN(A{r})", 2: "=TRIM(A{r})", 3: "=LEN(C{r})"},
                input_cols={0},
                result_cols={1, 2, 3},
            )
        ],
        result_intro="清洗后长度统一，客户名可直接用于查找和去重；宏处理的是原列，不新增列。",
        result_tables=[
            TableSpec(
                caption="清洗后的客户名",
                headers=["客户名", "字符数"],
                rows=[["晨光文具", 4], ["华南纸业", 4], ["金桥电子", 4], ["恒信物流", 4]],
            )
        ],
        params=[
            ("工作表名称", "客户清单", "只处理这张表。"),
            ("处理区域", "A2:A500", "文本列；不要把金额列选进来，数字不会被误改。"),
            ("清理项目（可多选）", "去首尾空格 + 换行转空格 + 删除控制字符 + 删除零宽字符", "多选时按顺序执行，先清不可见字符再去空格更彻底。"),
        ],
        why=[
            "全角空格（CHAR(12288)）和零宽空格（CHAR(8203)）不是普通空格，普通 TRIM 处理不了，必须勾选对应项。",
            "“去首尾空格”和“删除所有空格”不同：客户名中间的空格（如“华南 纸业”）通常要保留。",
            "数字和日期会被跳过，我只处理文本，不会把 00123 变成 123。",
            "清洗会改动原数据，运行前建议先复制一份到新表，或在副本上先跑。",
        ],
        widths=[20, 8, 18, 12],
        result_widths=[18, 8],
    )
)

_add_vba(
    VbaSpec(
        key="SPLITCELLTEXT",
        title="分列：把「颜色:红;尺寸:L」拆成两列",
        scene="商业",
        intro=(
            "商品规格挤在一个单元格里，格式是「键:值;键:值」。"
            "按分号拆行、按冒号拆列，规格就变成了可筛选的字段。"
        ),
        tables=[
            TableSpec(
                caption="商品规格（B 列需要拆分）",
                headers=["商品", "规格"],
                rows=[
                    ["T 恤", "颜色:红;尺寸:L"],
                    ["T 恤", "颜色:蓝;尺寸:M"],
                    ["运动裤", "颜色:黑;尺寸:XL"],
                    ["帽子", "颜色:白;尺寸:F"],
                ],
                input_cols={0, 1},
            )
        ],
        result_intro="拆分后每个属性独占一列，筛选“红色 + L”这类组合变得简单。",
        result_tables=[
            TableSpec(
                caption="拆分结果（右侧新增两列）",
                headers=["商品", "颜色", "尺寸"],
                rows=[
                    ["T 恤", "红", "L"],
                    ["T 恤", "蓝", "M"],
                    ["运动裤", "黑", "XL"],
                    ["帽子", "白", "F"],
                ],
            )
        ],
        params=[
            ("工作表", "案例数据", "只处理「案例数据」这张表；换成自己的表就填自己的表名。"),
            ("要拆分的列", "B", "填列字母；拆分结果写到右侧空白列。"),
            ("表头行数", "1", "第 1 行是表头，不参与拆分。"),
            ("拆分方式", "键=值拆成多列", "还有“按分隔符”和“按固定宽度”两种，适合地址、编码。"),
            ("分隔符", ";", "本项目里属性之间用分号，键和值之间用冒号。"),
            ("输出位置", "拆成右侧多列", "也可以“拆成多行”，适合一格里有多条明细。"),
            ("结果工作表名", "（留空）", "留在原表就不填；拆成多行时建议新建表。"),
        ],
        why=[
            "分隔符要区分全角半角：中文输入法下的“；”和英文“;”不是同一个字符，混用会导致拆不开。",
            "“键=值”模式会自动把冒号左边当列名、右边当值，不需要事先知道有几种属性。",
            "同一行里属性顺序不同（尺寸在前、颜色在后）也能正确归位，这是键值模式比纯分隔符强的地方。",
            "拆分结果会覆盖右侧原有内容，运行前先确认右侧是空列。",
        ],
        widths=[12, 22],
        result_widths=[12, 10, 10],
    )
)

_add_vba(
    VbaSpec(
        key="MERGEFOLDERWORKBOOKS",
        title="合并文件夹：把 12 个月的报表并成一本",
        scene="会计",
        intro=(
            "每个月一个 Excel 文件，结构完全一样。要出年度分析，先得把 12 个文件并成一张表。"
            "合并文件夹比逐个打开复制快得多，还能记录数据来自哪个文件。"
        ),
        tables=[
            TableSpec(
                caption="文件夹 D:\\报表\\2026 里的文件",
                headers=["文件名", "工作表", "行数"],
                rows=[["2026-01 费用.xlsx", "费用", 320], ["2026-02 费用.xlsx", "费用", 298], ["2026-03 费用.xlsx", "费用", 341]],
                input_cols={0, 1, 2},
            ),
            TableSpec(
                caption="每个文件内部的结构（示例：2026-01）",
                headers=["日期", "科目", "金额"],
                rows=[
                    ["2026-01-05", "差旅费", 1860.0],
                    ["2026-01-12", "办公费", 320.5],
                    ["2026-01-26", "业务招待费", 960.0],
                ],
                fmts={2: MONEY},
                input_cols={0, 1, 2},
            ),
        ],
        result_intro="合并后所有月份的数据集中在一张表，行尾自动记录来源文件名。",
        result_tables=[
            TableSpec(
                caption="汇总结果（节选）",
                headers=["日期", "科目", "金额", "来源文件"],
                rows=[
                    ["2026-01-05", "差旅费", 1860.0, "2026-01 费用.xlsx"],
                    ["2026-01-12", "办公费", 320.5, "2026-01 费用.xlsx"],
                    ["2026-02-03", "差旅费", 2480.0, "2026-02 费用.xlsx"],
                    ["2026-02-18", "办公费", 128.0, "2026-02 费用.xlsx"],
                    ["2026-03-09", "业务招待费", 1520.0, "2026-03 费用.xlsx"],
                ],
                fmts={2: MONEY},
            )
        ],
        params=[
            ("Excel 文件所在文件夹", "D:\\报表\\2026", "只要这个文件夹里的文件，子文件夹默认不递归。"),
            ("工作表名称或序号", "费用", "填名称最稳；所有文件的工作表名必须一致。"),
            ("表头行数", "1", "每个文件都跳过首行，只在汇总表保留一份表头。"),
            ("添加来源文件列", "是", "排查数据来源、按月份分组时非常有用。"),
            ("来源列的标题", "来源文件", "默认“来源文件”，可改成“月份”之类。"),
            ("汇总表名称", "年度汇总", "生成在该文件夹里的新文件。"),
        ],
        why=[
            "所有文件的工作表名、列顺序必须一致，否则会错列；先用一个文件试跑，确认列对得上。",
            "第一个文件的样式会被完整保留，后续文件只保留字体、数字格式和边框，列宽沿用第一个文件。",
            "合并文件生成在源文件夹里，下次再跑会包含上次的汇总文件——建议把汇总文件放到别的目录。",
            "文件被其他人打开时会读取失败，宏会跳过并提示；先让所有人关闭文件再跑。",
        ],
        widths=[24, 10, 8],
        result_widths=[14, 14, 12, 20],
    )
)

_add_vba(
    VbaSpec(
        key="SPLITTOWORKBOOKS",
        title="拆分文件：按销售员拆成独立工作簿",
        scene="商业",
        intro=(
            "总表里有三个销售员的数据，绩效沟通时不能互相看到。"
            "按「销售员」列拆成三个 .xlsx 文件，每人一份。"
        ),
        tables=[
            TableSpec(
                caption="销售总表（按 C 列销售员拆分）",
                headers=["订单号", "客户", "销售员", "金额"],
                rows=[
                    ["SO-3001", "晨光文具", "陈磊", 12800.0],
                    ["SO-3002", "华南纸业", "陈磊", 8600.0],
                    ["SO-3003", "金桥电子", "周敏", 21500.0],
                    ["SO-3004", "广源贸易", "周敏", 4300.0],
                    ["SO-3005", "恒信物流", "李强", 7400.0],
                    ["SO-3006", "东方办公", "李强", 9800.0],
                ],
                fmts={3: MONEY},
                input_cols={0, 1, 2, 3},
            )
        ],
        result_intro="每个销售员一个文件，文件名带序号和姓名，直接发给本人即可。",
        result_tables=[
            TableSpec(
                caption="输出文件夹",
                headers=["文件名", "行数", "金额合计"],
                rows=[
                    ["01-陈磊.xlsx", 2, 21400.0],
                    ["02-周敏.xlsx", 2, 25800.0],
                    ["03-李强.xlsx", 2, 17200.0],
                ],
                fmts={2: MONEY},
            )
        ],
        params=[
            ("源 Excel 文件", "（留空）", "留空表示当前工作簿。"),
            ("源工作表名称", "销售总表", "要拆分的那张表。"),
            ("拆分依据列", "C", "销售员列；空值会生成一个“空白”文件。"),
            ("表头行数", "1", "每个新文件都带表头。"),
            ("输出文件命名方式", "序号 + 姓名", "也可以只用序号，或统一前缀 + 序号。"),
            ("文件名开头文本", "销售明细", "实际文件名形如“01-陈磊”，前缀只在你选择时生效。"),
            ("序号位数", "2", "两位得到 01、02；超过 99 个分组时自动加长。"),
            ("输出文件夹", "D:\\绩效\\2026-12", "留空则输出到源文件所在的文件夹。"),
        ],
        why=[
            "拆分依据列必须是分类字段；金额、日期这种几乎是唯一值的列会生成成百上千个文件。",
            "文件名里的非法字符会被自动替换，重名时自动加序号，不会覆盖已有文件。",
            "拆分是把数据复制到新文件，原总表不动；要控制权限，记得把总表本身另外保管。",
            "数据量大时逐文件写入会慢，先把总表按拆分列排序可以快很多。",
        ],
        widths=[12, 14, 12, 12],
        result_widths=[16, 8, 12],
    )
)


_add_vba(
    VbaSpec(
        key="TIEREDCALC",
        title="阶梯计算：销售提成按累进和整笔两种口径",
        scene="商业",
        intro=(
            "提成规则是分档的：5 万以内 3%、5–10 万 8%、10–20 万 15%、20 万以上 20%。"
            "同一条规则可以按“累进”（每段各算各的）或“整笔”（达到哪档全额按该档）执行，结果差很远。"
        ),
        tables=[
            TableSpec(
                caption="档位表（下限升序，最后一档上限填 999999999 表示无上限）",
                headers=["下限", "上限", "费率"],
                rows=[
                    [0, 50000, 0.03],
                    [50000, 100000, 0.08],
                    [100000, 200000, 0.15],
                    [200000, 999999999, 0.20],
                ],
                fmts={0: INT, 1: INT, 2: "0%"},
                input_cols={0, 1, 2},
            ),
            TableSpec(
                caption="销售业绩与两种提成口径（橙色列是两种算法的差额）",
                headers=["销售员", "销售额", "累进提成", "整笔提成", "差额"],
                rows=[["陈磊", 32000], ["周敏", 88000], ["李强", 150000], ["王芳", 260000]],
                formulas={
                    2: "=SUMPRODUCT(($B{r}>$A${d0}:$A${e0})*(($B{r}+$B${d0}:$B${e0}-ABS($B{r}-$B${d0}:$B${e0}))/2-$A${d0}:$A${e0})*$C${d0}:$C${e0})",
                    3: "=B{r}*LOOKUP(B{r},$A${d0}:$A${e0},$C${d0}:$C${e0})",
                    4: "=D{r}-C{r}",
                },
                fmts={1: MONEY, 2: MONEY, 3: MONEY, 4: MONEY},
                input_cols={0, 1},
                result_cols={2, 3, 4},
            ),
        ],
        result_intro="累进提成按段叠加，整笔提成在跨档时会出现明显跳变——这就是两种口径的差别。",
        result_tables=[
            TableSpec(
                caption="同样的档位表，宏写入的结果",
                headers=["销售员", "销售额", "累进提成", "整笔提成", "差额"],
                rows=[
                    ["陈磊", 32000, 960.0, 960.0, 0.0],
                    ["周敏", 88000, 4540.0, 7040.0, 2500.0],
                    ["李强", 150000, 13000.0, 22500.0, 9500.0],
                    ["王芳", 260000, 32500.0, 52000.0, 19500.0],
                ],
                fmts={1: MONEY, 2: MONEY, 3: MONEY, 4: MONEY},
            )
        ],
        params=[
            ("工作表", "案例数据", "档位表和业绩表都在「案例数据」这一张表里；用自己的表就填自己的表名。"),
            ("要计算的数值列", "B", "销售额所在列。"),
            (
                "表头行数",
                "14",
                "数据从第 15 行开始：前 14 行是标题、档位表和数据表头，全部跳过；填小了也不会写坏档位表，因为宏会跳过档位表占用的行。",
            ),
            ("档位表区域", "A7:C11", "包含表头也可以，宏会自动识别下限/上限/费率三列。"),
            (
                "结果列",
                "C",
                "结果写在这一列；C 列原有的公式会被同值覆盖，想保留公式就把结果列改成空列 F。",
            ),
            ("计算方式", "累进（分段）", "要“达到某档全额按该档”就选整笔。"),
            ("保留小数位", "2", "提成按分保留两位。"),
        ],
        why=[
            "累进的本质是“把金额沿档位边界切开，每段乘本段费率再相加”；整笔是“命中档的费率乘全部金额”。",
            "档位表必须按下限从小到大排列，宏靠下限定位；顺序乱了结果会静默出错。",
            "最后一档上限填 999999999 表示无上限，不要留空，否则落不进任何一档。",
            "「表头行数」本案例填 14：数据从第 15 行才真正开始；宏同时会跳过档位表占用的行，所以填错了也不会把档位表算坏。",
            "跨档时整笔口径会突然跳高一截，报给业务前先确认合同写的是哪一种，避免争议。",
        ],
        widths=[12, 14, 14, 14, 12],
        result_widths=[12, 14, 14, 14, 12],
    )
)

_add_vba(
    VbaSpec(
        key="MOVECOLUMNSTOSHEET",
        title="列搬运：把 A 表的三列搬到 B 表指定列",
        scene="会计",
        intro=(
            "上游给的凭证明细在 A 表，下游模板在 B 表，列顺序还不一样。"
            "手工复制容易错行，MOVECOLUMNSTOSHEET 按行顺序一次搬到位。"
        ),
        tables=[
            TableSpec(
                caption="A 表（源数据）",
                headers=["凭证号", "日期", "金额"],
                rows=[
                    ["记-001", "2026-12-01", 12800.0],
                    ["记-002", "2026-12-03", 3600.0],
                    ["记-003", "2026-12-05", 580.0],
                ],
                fmts={2: MONEY},
                input_cols={0, 1, 2},
            ),
            TableSpec(
                caption="B 表（目标模板，C 列和 E 列要填）",
                headers=["序号", "摘要", "凭证号", "方向", "金额"],
                rows=[
                    [1, "支付货款"],
                    [2, "差旅报销"],
                    [3, "办公用品"],
                ],
                input_cols={0, 1, 3},
            ),
        ],
        result_intro="按行一一对应写入，B 表原有内容与格式保持不变。",
        result_tables=[
            TableSpec(
                caption="写入后的 B 表",
                headers=["序号", "摘要", "凭证号", "方向", "金额"],
                rows=[
                    [1, "支付货款", "记-001", "借", 12800.0],
                    [2, "差旅报销", "记-002", "借", 3600.0],
                    [3, "办公用品", "记-003", "借", 580.0],
                ],
                fmts={4: MONEY},
            )
        ],
        params=[
            ("A 表文件", "（留空）", "留空表示当前工作簿。"),
            ("A 表工作表名", "凭证明细", "源数据所在工作表。"),
            ("A 表需要移动的列", "A,B,C", "按顺序对应到 B 表的列，数量要一致。"),
            ("A 表表头行数", "1", "跳过表头，从第 2 行开始搬。"),
            ("B 表文件", "（留空）", "同一工作簿时留空即可。"),
            ("B 表工作表名", "模板", "目标工作表。"),
            ("移动到 B 表哪些列", "C,E", "数量必须与 A 表列数相同，顺序一一对应。"),
            ("B 表表头行数", "1", "从第 2 行开始写入。"),
            ("格式选项", "保留 B 表格式", "选“保留 B 表格式”可避免把源表的底色带过来。"),
            ("写入文件", "当前工作簿", "也可以另存为新文件，原文件不动。"),
        ],
        why=[
            "两边的列数必须一致：A 表填 3 列、B 表填 2 列会错位，宏会先校验再执行。",
            "只按行顺序搬运，不按关键字匹配；两边行数不同时，多出来的行会被忽略（或少写）。",
            "B 表如果已经有数据，默认从表头下一行开始覆盖，运行前确认目标区域是空的。",
            "配置可以导出成 JSON，下个月同样的搬运直接导入即可，不用重新点一遍。",
        ],
        widths=[12, 14, 12],
        result_widths=[8, 14, 12, 8, 12],
    )
)

_add_vba(
    VbaSpec(
        key="RECONCILESHEETS",
        title="对账：银行流水和账面余额逐笔比",
        scene="会计",
        intro=(
            "银行导出一份流水，账面另有一份。要快速找出“银行有账面没有”“账面有银行没有”"
            "以及“同一笔金额不一致”的记录。"
        ),
        tables=[
            TableSpec(
                caption="A 表：银行流水（关键字 = 流水号）",
                headers=["流水号", "日期", "金额"],
                rows=[
                    ["BK-1001", "2026-12-02", 12800.0],
                    ["BK-1002", "2026-12-05", 3600.0],
                    ["BK-1003", "2026-12-09", 580.0],
                    ["BK-1004", "2026-12-15", 24500.0],
                ],
                fmts={2: MONEY},
                input_cols={0, 1, 2},
            ),
            TableSpec(
                caption="B 表：账面记录",
                headers=["凭证号", "日期", "金额"],
                rows=[
                    ["BK-1001", "2026-12-02", 12800.0],
                    ["BK-1002", "2026-12-05", 3600.0],
                    ["BK-1003", "2026-12-09", 850.0],
                    ["BK-1009", "2026-12-20", 4300.0],
                ],
                fmts={2: MONEY},
                input_cols={0, 1, 2},
            ),
        ],
        result_intro="结果表只列差异：仅 A 表有、仅 B 表有、以及两表金额不同的记录。",
        result_tables=[
            TableSpec(
                caption="对账结果",
                headers=["差异类型", "关键字", "A 表金额", "B 表金额", "差额"],
                rows=[
                    ["仅 A 表有", "BK-1004", 24500.0, None, None],
                    ["仅 B 表有", "BK-1009", None, 4300.0, None],
                    ["值不同", "BK-1003", 580.0, 850.0, -270.0],
                ],
                fmts={2: MONEY, 3: MONEY, 4: MONEY},
            )
        ],
        params=[
            ("A 表文件 / 工作表", "银行流水.xlsx / 流水", "两侧都可以是不同文件。"),
            ("A 表关键字列", "A", "流水号；必须在两表中唯一。"),
            ("A 表对比列", "C", "要比对的金额列。"),
            ("A 表表头行数", "1", "从第 2 行开始比对。"),
            ("B 表文件 / 工作表", "账面.xlsx / 明细", "另一侧的数据源。"),
            ("B 表关键字列 / 对比列", "A / C", "关键字列与金额列。"),
            ("输出范围", "只输出差异", "选“全部匹配结果”可以连相同的行一起列出。"),
            ("结果表名称", "对账结果", "另存为 A 表旁边的新文件。"),
        ],
        why=[
            "关键字必须唯一且两边格式一致：一边是“BK-1001”、另一边是“bk-1001 ”就会全部对不上，先 TRIM 再统一大小写。",
            "金额比对用容差（如 0.01），浮点误差会让“看起来一样”的两个数被判成不同。",
            "只输出差异最实用：会计要的是例外清单，相同的行不需要再看。",
            "对账结果另存新文件，原始数据保持不动，符合审计留痕的要求。",
        ],
        widths=[12, 14, 12],
        result_widths=[14, 12, 12, 12, 10],
    )
)

_add_vba(
    VbaSpec(
        key="SUBTOTALBYGROUP",
        title="分类汇总：按区域和品类出一张汇总表",
        scene="商业",
        intro=(
            "订单明细有 8 行，管理层只想看“每个区域每个品类卖了多少”。"
            "按两列分组求和，结果另存成新文件，明细不受影响。"
        ),
        tables=[
            TableSpec(
                caption="订单明细（A 区域、B 品类、D 金额）",
                headers=["区域", "品类", "订单号", "金额"],
                rows=[
                    ["华东", "文具", "SO-4001", 8600.0],
                    ["华东", "耗材", "SO-4002", 4300.0],
                    ["华东", "文具", "SO-4003", 3100.0],
                    ["华北", "文具", "SO-4004", 12000.0],
                    ["华北", "耗材", "SO-4005", 2100.0],
                    ["华南", "文具", "SO-4006", 6400.0],
                    ["华南", "耗材", "SO-4007", 2450.0],
                    ["华南", "文具", "SO-4008", 9800.0],
                ],
                fmts={3: MONEY},
                input_cols={0, 1, 2, 3},
            )
        ],
        result_intro="每个「区域 + 品类」组合只占一行，可直接贴进月报。",
        result_tables=[
            TableSpec(
                caption="汇总结果",
                headers=["区域", "品类", "金额合计"],
                rows=[
                    ["华东", "文具", 11700.0],
                    ["华东", "耗材", 4300.0],
                    ["华北", "文具", 12000.0],
                    ["华北", "耗材", 2100.0],
                    ["华南", "文具", 16200.0],
                    ["华南", "耗材", 2450.0],
                ],
                fmts={2: MONEY},
            )
        ],
        params=[
            ("源 Excel 文件", "（留空）", "留空表示当前工作簿。"),
            ("源工作表名称", "订单明细", "只读这张表。"),
            ("分组列", "A,B", "多列用逗号隔开，表示“区域 + 品类”组合。"),
            ("汇总数值列", "D", "要汇总的金额列。"),
            ("汇总方式", "求和", "还支持平均值、计数、最小值和最大值。"),
            ("表头行数", "1", "第一行是表头。"),
            ("结果文件名", "区域品类汇总", "生成在源文件旁边并自动打开。"),
        ],
        why=[
            "分组列填两列就是“组合分组”：先按区域、再按品类，顺序决定汇总表的行序。",
            "汇总方式是全局生效的，一张表只做一种计算；要同时看金额和笔数就跑两次。",
            "结果另存新文件，源明细不动，符合“明细只增不改”的习惯。",
            "分组前先确认没有多余空格：\"华东 \"和\"华东\"会被当成两个区域。",
        ],
        widths=[10, 10, 12, 12],
        result_widths=[10, 10, 12],
    )
)

_add_vba(
    VbaSpec(
        key="BATCHCONVERTFORMAT",
        title="批量转格式：把收上来的 .xls 全部转成 .xlsx",
        scene="学校",
        intro=(
            "各科室交来的表格有 .xls、.xlsm，格式五花八门。"
            "统一转成 .xlsx 才能用同一套模板处理，原文件保留不动。"
        ),
        tables=[
            TableSpec(
                caption="收件文件夹 D:\\收件箱",
                headers=["文件名", "格式", "状态"],
                rows=[
                    ["高一成绩.xls", ".xls", "旧版格式"],
                    ["高二成绩.xls", ".xls", "旧版格式"],
                    ["高三成绩.xlsm", ".xlsm", "含宏"],
                    ["教师名单.xlsx", ".xlsx", "已是新格式"],
                ],
                input_cols={0, 1, 2},
            )
        ],
        result_intro="转换结果放在独立文件夹，原文件一个都没动。",
        result_tables=[
            TableSpec(
                caption="输出文件夹 D:\\收件箱\\已转换",
                headers=["文件名", "来源文件"],
                rows=[
                    ["高一成绩.xlsx", "高一成绩.xls"],
                    ["高二成绩.xlsx", "高二成绩.xls"],
                    ["高三成绩.xlsx", "高三成绩.xlsm"],
                    ["教师名单.xlsx", "教师名单.xlsx"],
                ],
            )
        ],
        params=[
            ("源文件夹", "D:\\收件箱", "只处理这一层的文件，不进子文件夹。"),
            ("源文件类型", "xls + xlsm", "可多选，避免把已经是 xlsx 的再转一遍。"),
            ("转换为", "xlsx", "也可以转成 xls 或 csv；csv 只保留第一张工作表。"),
            ("输出文件夹", "D:\\收件箱\\已转换", "和目标文件夹同名会误伤源文件，宏会拒绝执行。"),
        ],
        why=[
            "转换是“另存为”，原文件不动；共享盘上给别人留了原格式，不会影响他们。",
            "含宏的 .xlsm 转成 .xlsx 会丢宏，只需要数据时没问题，需要保留宏就选 .xlsm 目标格式。",
            "文件名相同但扩展名不同的情况会自动区分，不会互相覆盖。",
            "转换前关掉正在编辑的文件，否则会提示“文件被占用”并跳过。",
        ],
        widths=[18, 10, 12],
        result_widths=[18, 18],
    )
)

_add_vba(
    VbaSpec(
        key="DISTANCEMATRIX",
        title="距离/运费矩阵：四个仓库两两算运费",
        scene="生产",
        intro=(
            "四个仓库之间要互相调货，运费按“起步价 + 每公里单价”算。"
            "已知经纬度，先算球面距离，再乘单价得到运费矩阵。"
        ),
        tables=[
            TableSpec(
                caption="仓库坐标（点位表）",
                headers=["仓库", "纬度", "经度"],
                rows=[
                    ["上海仓", 31.2304, 121.4737],
                    ["广州仓", 23.1291, 113.2644],
                    ["北京仓", 39.9042, 116.4074],
                    ["成都仓", 30.5728, 104.0668],
                ],
                fmts={1: "0.0000", 2: "0.0000"},
                input_cols={0, 1, 2},
            )
        ],
        result_intro=(
            "矩阵对角线是自己到自己（0 公里）；运费矩阵的对角线仍按起步价 50 元计，"
            "其余按起步价 50 元 + 每公里 1.2 元计算。"
        ),
        result_tables=[
            TableSpec(
                caption="距离矩阵（公里）",
                headers=["", "上海仓", "广州仓", "北京仓", "成都仓"],
                rows=[
                    ["上海仓", 0, 1213, 1067, 1660],
                    ["广州仓", 1213, 0, 1888, 1237],
                    ["北京仓", 1067, 1888, 0, 1517],
                    ["成都仓", 1660, 1237, 1517, 0],
                ],
                fmts={1: INT, 2: INT, 3: INT, 4: INT},
            ),
            TableSpec(
                caption="运费矩阵（元）",
                headers=["", "上海仓", "广州仓", "北京仓", "成都仓"],
                rows=[
                    ["上海仓", 50.0, 1505.6, 1330.4, 2042.0],
                    ["广州仓", 1505.6, 50.0, 2315.6, 1534.4],
                    ["北京仓", 1330.4, 2315.6, 50.0, 1870.4],
                    ["成都仓", 2042.0, 1534.4, 1870.4, 50.0],
                ],
                fmts={1: MONEY, 2: MONEY, 3: MONEY, 4: MONEY},
            ),
        ],
        params=[
            ("工作表", "案例数据", "点位表在「案例数据」里；换成自己的表就填自己的表名。"),
            ("点位表区域", "A7:C11", "三列：点位名称、纬度、经度。"),
            ("输出内容", "距离矩阵 + 运费矩阵", "只要距离就把运费参数留空。"),
            ("距离单位", "公里", "也可以选英里，公式按球面距离换算。"),
            ("起步价 / 每单位距离单价", "50 / 1.2", "运费 = 起步价 + 距离 × 单价；对角线按起步价处理。"),
            ("保留小数位", "1", "距离保留 1 位小数，运费保留 2 位更自然。"),
            ("矩阵工作表名", "距离矩阵", "结果写到新工作表。"),
        ],
        why=[
            "经纬度必须是十进制度数，不能是“31°13'49\"”这种度分秒，先转换再运行。",
            "球面距离用半正矢公式，城市间误差在 0.5% 以内，做运费估算足够。",
            "矩阵是对称的（A→B 与 B→A 相同），只算一半也能出全表，宏会补齐另一半。",
            "运费只看直线距离，实际路线要按里程系数修正（通常 ×1.2–1.4），这一点要在方案里写明。",
        ],
        widths=[14, 12, 12],
        result_widths=[12, 12, 12, 12, 12],
    )
)

_add_vba(
    VbaSpec(
        key="MONTECARLO",
        title="蒙特卡洛：项目成本的 P10 / P50 / P90",
        scene="生产",
        intro=(
            "三个成本项各有一个区间（最小/最可能/最大），加起来到底要多少？"
            "随机抽样 5000 次，给出“八成把握不超过多少”这类结论。"
        ),
        tables=[
            TableSpec(
                caption="成本事项（单位：万元）",
                headers=["事项", "最小", "最可能", "最大"],
                rows=[
                    ["设备采购", 120, 150, 210],
                    ["安装调试", 30, 45, 80],
                    ["培训与试产", 15, 25, 50],
                ],
                fmts={1: MONEY, 2: MONEY, 3: MONEY},
                input_cols={0, 1, 2, 3},
            )
        ],
        result_intro="P90 表示“有九成把握不超过这个数”，比单点估算更适合做预算审批。",
        result_tables=[
            TableSpec(
                caption="模拟结果（5000 次，三角分布）",
                headers=["指标", "金额（万元）", "含义"],
                rows=[
                    ["P10", 213.1, "偏低情形（一成的可能比它还低）"],
                    ["P50", 240.6, "中位数：一半可能低于它"],
                    ["P90", 272.1, "留足余量：九成把握不超过它"],
                    ["平均值", 241.7, "5000 次的期望值"],
                    ["标准差", 22.4, "波动大小，越小越稳"],
                ],
                fmts={1: MONEY},
            )
        ],
        params=[
            ("工作表", "案例数据", "事项表在本文件的「案例数据」里；换成自己的表就填自己的表名。"),
            ("事项表区域", "A7:D10", "四列：事项、最小、最可能、最大。"),
            ("模拟次数", "5000", "次数越多越稳，5000 次通常够用，10 万次更平滑但更慢。"),
            ("分布类型", "三角分布", "只有区间和众数时用三角；有历史数据可选正态。"),
            ("随机种子", "20261216", "固定种子让每次结果一致，方便复现和审计。"),
            ("保留小数位", "1", "金额保留 1 位即可。"),
            ("结果工作表名", "模拟结果", "含汇总指标和分布直方图。"),
        ],
        why=[
            "三角分布只需要最小、最可能、最大三个数，最适合“专家拍区间”的场景。",
            "P90 不是最大值，而是 90% 分位：告诉老板“有九成把握不超过 259 万”，比“大概 225 万”可信。",
            "固定随机种子后结果可复现，否则每次刷新数字都变，评审时说不清。",
            "模拟假设各事项相互独立；如果设备涨价会同时推高安装费，就要引入相关性，结论会更保守。",
        ],
        widths=[14, 10, 10, 10],
        result_widths=[10, 14, 14],
    )
)

_add_vba(
    VbaSpec(
        key="FOLDERPIPELINE",
        title="批处理流水线：一个文件夹的清洗全流程",
        scene="会计",
        intro=(
            "每月收上来的报表都有空白行、多余空格、空白工作表。"
            "流水线一次做完“删空行 → 清洗文本 → 删空表 → 重算”，输出到独立文件夹。"
        ),
        tables=[
            TableSpec(
                caption="待处理文件（D:\\月报\\原始）",
                headers=["文件名", "典型问题"],
                rows=[
                    ["2026-10 费用.xlsx", "夹空白行、科目带空格"],
                    ["2026-11 费用.xlsx", "多出一张空白工作表"],
                    ["2026-12 费用.xlsx", "数字存成文本"],
                ],
                input_cols={0, 1},
            )
        ],
        result_intro="每个文件生成一份处理后的副本，原文件保持不变，另附一张处理报告。",
        result_tables=[
            TableSpec(
                caption="输出文件夹 + 处理报告",
                headers=["文件", "删除空行", "清洗单元格", "删除空表"],
                rows=[
                    ["2026-10 费用.xlsx", 12, 86, 0],
                    ["2026-11 费用.xlsx", 8, 54, 1],
                    ["2026-12 费用.xlsx", 0, 120, 0],
                ],
            )
        ],
        params=[
            ("源文件夹", "D:\\月报\\原始", "只处理这一层。"),
            ("输出文件夹", "D:\\月报\\已处理", "不能和源文件夹相同，宏会拒绝执行。"),
            ("删除空白行", "勾选", "整行为空才删。"),
            ("文本清洗", "勾选", "去首尾空格、换行转空格、删控制字符。"),
            ("删除空白工作表", "勾选", "至少保留一张可见表。"),
            ("重新计算", "勾选", "处理完重算一次，保证公式结果是最新的。"),
            ("处理报告文件名", "处理报告.xlsx", "记录每个文件改了多少处，便于复核。"),
        ],
        why=[
            "顺序很重要：先删空行再清洗文本，能少处理很多无意义的空白单元格。",
            "输出到独立文件夹是硬性保护，避免“处理一半发现不对，原文件已经变了”。",
            "处理报告让你能回答“到底改了什么”，审计和复核都靠它。",
            "被占用的文件会跳过并记进报告，不会让整个批处理中断。",
        ],
        widths=[22, 30],
        result_widths=[22, 10, 10, 10],
    )
)

_add_vba(
    VbaSpec(
        key="SHEETMANAGER",
        title="工作表整理：按名字排序并按前缀隐藏",
        scene="学校",
        intro=(
            "工作簿里有三十多张表，顺序混乱，还有一批内部用的“参考”表不该给别人看。"
            "按名称排序，再按前缀批量隐藏。"
        ),
        tables=[
            TableSpec(
                caption="当前工作表（顺序混乱）",
                headers=["顺序", "工作表名", "用途"],
                rows=[
                    [1, "参考-评分标准", "内部"],
                    [2, "高三(2)班", "对外"],
                    [3, "参考-教师名单", "内部"],
                    [4, "高三(1)班", "对外"],
                    [5, "高三(3)班", "对外"],
                ],
                input_cols={0, 1, 2},
            )
        ],
        result_intro="对外表格按名称升序排好，参考表统一隐藏，发出去的文件干净整齐。",
        result_tables=[
            TableSpec(
                caption="整理后的工作表顺序",
                headers=["顺序", "工作表名", "可见性"],
                rows=[
                    [1, "高三(1)班", "可见"],
                    [2, "高三(2)班", "可见"],
                    [3, "高三(3)班", "可见"],
                    [4, "参考-教师名单", "隐藏"],
                    [5, "参考-评分标准", "隐藏"],
                ],
            )
        ],
        params=[
            ("Excel 文件", "（留空）", "留空表示当前工作簿。"),
            ("操作", "按名称升序排序", "也可以选降序、按前缀隐藏、恢复显示或删除。"),
            ("工作表名前缀", "参考", "隐藏/恢复/删除时使用；排序时忽略这一项。"),
        ],
        why=[
            "“按名称排序”是字典序：高三(10)班 会排在 高三(2)班 前面，要自然顺序请在名字里补零。",
            "隐藏不是删除，接收方仍可通过“取消隐藏”看到内容；真正保密要删掉或另存副本。",
            "批量操作始终保留至少一张可见工作表，避免出现“所有表都隐藏”导致文件打不开。",
            "删除操作不可撤销，先备份或先隐藏确认无误再删。",
        ],
        widths=[8, 18, 10],
        result_widths=[8, 18, 10],
    )
)

_add_vba(
    VbaSpec(
        key="FIXTEXTNUMBERS",
        title="修正文本型数字：让金额能求和、日期能排序",
        scene="会计",
        intro=(
            "系统导出的金额是文本（左对齐、带绿色小三角），日期也是文本，"
            "导致 SUM 得 0、排序乱序。一键改回真正的数值和日期。"
        ),
        tables=[
            TableSpec(
                caption="导出数据（A 列金额、B 列日期都是文本）",
                headers=["金额", "日期", "备注"],
                rows=[
                    ["1,280.50", "2026-12-01", "货款"],
                    ["2,400.00", "2026-12-03", "差旅"],
                    ["860.75", "2026-12-05", "办公"],
                    ["12,000.00", "2026-12-08", "货款"],
                ],
                input_cols={0, 1, 2},
            )
        ],
        result_intro="转换后金额右对齐、日期变成真正的日期，求和与按月筛选立刻可用。",
        result_tables=[
            TableSpec(
                caption="修正后",
                headers=["金额", "日期", "备注"],
                rows=[
                    [1280.5, "2026-12-01", "货款"],
                    [2400.0, "2026-12-03", "差旅"],
                    [860.75, "2026-12-05", "办公"],
                    [12000.0, "2026-12-08", "货款"],
                ],
                fmts={0: MONEY},
            )
        ],
        params=[
            ("工作表名称", "导入数据", "只处理这张表。"),
            ("处理区域", "A2:B200", "同时包含金额列和日期列。"),
            ("处理方向", "文本 → 数值 / 日期", "反向选「全部转成文本」，数字和日期都写成文本。"),
        ],
        why=[
            "文本型数字的识别方法：左对齐、单元格左上角绿色小三角、SUM 结果为 0。",
            "以 0 开头的编号（如 0075）会被跳过，避免“0075”变成“75”丢失前导零。",
            "带千分位逗号的文本会被正确识别；如果还有“元”字，先替换掉再运行。",
            "转换是原地修改，不可撤销；跑之前另存副本，或先用一列测试。",
        ],
        widths=[14, 14, 10],
        result_widths=[14, 14, 10],
    )
)

_add_vba(
    VbaSpec(
        key="CONDITIONALROWS",
        title="按条件删行：把「已取消」的订单清出去",
        scene="商业",
        intro=(
            "订单导出里有已取消的记录，做业绩统计前要先剔掉。"
            "按状态列等于“已取消”批量删除整行，比手工筛选删除快且不易漏。"
        ),
        tables=[
            TableSpec(
                caption="订单表（B 列状态）",
                headers=["订单号", "状态", "金额"],
                rows=[
                    ["SO-5001", "已完成", 12800.0],
                    ["SO-5002", "已取消", 4300.0],
                    ["SO-5003", "待发货", 8600.0],
                    ["SO-5004", "已取消", 2100.0],
                    ["SO-5005", "已完成", 6400.0],
                ],
                fmts={2: MONEY},
                input_cols={0, 1, 2},
            )
        ],
        result_intro="已取消的两行被整行删除，剩余三行行号连续。",
        result_tables=[
            TableSpec(
                caption="删除后",
                headers=["订单号", "状态", "金额"],
                rows=[
                    ["SO-5001", "已完成", 12800.0],
                    ["SO-5003", "待发货", 8600.0],
                    ["SO-5005", "已完成", 6400.0],
                ],
                fmts={2: MONEY},
            )
        ],
        params=[
            ("工作表名称", "订单表", "只处理这张表。"),
            ("判断列", "B", "状态列。"),
            ("比较方式", "等于", "还支持不等于、大于、小于、包含、为空、不为空。"),
            ("比较值", "已取消", "文本要完全一致，注意前后空格。"),
            ("表头行数", "1", "表头不参与判断。"),
            ("处理方式", "删除整行", "也可以选“插入空行”，用来给匹配行留出填写空间。"),
            ("插入行数", "1", "只在“插入空行”时生效。"),
        ],
        why=[
            "删除是物理删除、不能撤销，跑之前先备份；不确定就先“插入空行”看看命中了哪些行。",
            "比较值要精确匹配：\"已取消 \"（带空格）不会命中\"已取消\"。",
            "先确认判断列的取值清单（去重看一眼），避免“取消”“已取消”两种写法只删了一种。",
            "删除后行号会变，引用了具体行的公式可能失效，删完检查一遍关键汇总。",
        ],
        widths=[12, 10, 12],
        result_widths=[12, 10, 12],
    )
)

_add_vba(
    VbaSpec(
        key="SHEETINDEX",
        title="生成目录：给二十张表做一个可点击的目录",
        scene="会计",
        intro=(
            "年度工作簿有二十多张表，找一张表要翻半天。"
            "自动生成一张「目录」，每行一个超链接，点一下就到。"
        ),
        tables=[
            TableSpec(
                caption="当前工作簿的工作表",
                headers=["工作表名", "内容"],
                rows=[
                    ["资产负债表", "月末余额"],
                    ["利润表", "本月损益"],
                    ["现金流量表", "本月现金流"],
                    ["固定资产", "台账"],
                ],
                input_cols={0, 1},
            )
        ],
        result_intro="目录表放在最前面，重复运行会先清空旧目录，不会越点越多。",
        result_tables=[
            TableSpec(
                caption="目录（可点击）",
                headers=["序号", "工作表", "内容"],
                rows=[
                    [1, "资产负债表", "月末余额"],
                    [2, "利润表", "本月损益"],
                    [3, "现金流量表", "本月现金流"],
                    [4, "固定资产", "台账"],
                ],
            )
        ],
        params=[
            ("目录表名称", "目录", "不存在就新建，已存在则清空重建。"),
        ],
        why=[
            "隐藏工作表不会进目录，参数表、辅助表因此不会出现在目录里。",
            "重复运行会先清空再生成，所以可以随时补表后重跑，不会出现重复条目。",
            "超链接指向工作表本身而不是具体单元格，表内增删行都不会失效。",
            "目录表建议放在第一个位置并冻结首行，表多的时候更好找。",
        ],
        widths=[18, 14],
        result_widths=[8, 18, 14],
    )
)

_add_vba(
    VbaSpec(
        key="PAYSLIPS",
        title="工资条：每条记录展开成「表头 + 数据 + 空行」",
        scene="会计",
        intro=(
            "工资表是一人一行，但发到员工手里要变成“表头 + 本人一行 + 空行”的工资条。"
            "十个人手工复制一百次容易错，宏几秒展开。"
        ),
        tables=[
            TableSpec(
                caption="工资表（第 1 行是表头）",
                headers=["工号", "姓名", "部门", "应发", "扣款", "实发"],
                rows=[
                    ["E001", "张明", "生产部", 8600.0, 620.0, 7980.0],
                    ["E002", "李静", "财务部", 9200.0, 780.0, 8420.0],
                    ["E003", "王强", "生产部", 7800.0, 540.0, 7260.0],
                ],
                fmts={3: MONEY, 4: MONEY, 5: MONEY},
                input_cols={0, 1, 2, 3, 4, 5},
            )
        ],
        result_intro="三个人展开成 9 行：表头、数据、空行依次重复，原工资表完全不动。",
        result_tables=[
            TableSpec(
                caption="工资条（第 1 条）",
                headers=["工号", "姓名", "部门", "应发", "扣款", "实发"],
                rows=[["E001", "张明", "生产部", 8600.0, 620.0, 7980.0]],
                fmts={3: MONEY, 4: MONEY, 5: MONEY},
            ),
            TableSpec(
                caption="工资条（第 2 条）",
                headers=["工号", "姓名", "部门", "应发", "扣款", "实发"],
                rows=[["E002", "李静", "财务部", 9200.0, 780.0, 8420.0]],
                fmts={3: MONEY, 4: MONEY, 5: MONEY},
            ),
        ],
        params=[
            ("工资表名称", "工资表", "要展开的原始表。"),
            ("表头行数", "1", "通常是 1 行；两行表头就填 2。"),
            ("工资条表名", "工资条", "结果写在新工作表里。"),
        ],
        why=[
            "展开后行数 ≈ 人数 ×（表头行数 + 1 数据行 + 1 空行），一百人就是三百行，属正常。",
            "空行是留给裁切和签收的，不是多余行；不想要就在结果里筛选空行删掉。",
            "原工资表不动，改完数据重新生成即可；不要直接在工资条上改金额，下次生成会被覆盖。",
            "表头行数填错会把姓名行当成表头重复，展开结果一眼就能看出来，先跑两个人验证。",
        ],
        widths=[10, 10, 12, 12, 12, 12],
        result_widths=[10, 10, 12, 12, 12, 12],
    )
)


_add_vba(
    VbaSpec(
        key="SEARCHROWS",
        title="跨表查找：一个学号，两个工作表的记录一起捞出来",
        scene="学校",
        intro=(
            "学籍在「案例数据」，选课在第二张表「选课记录」。要查 2023001 的全部信息，"
            "过去得一张表一张表地翻；宏一次扫完本工作簿，把命中的整行连同表头抄到新表，"
            "按来源工作表分块，命中的格子标金。"
        ),
        tables=[
            TableSpec(
                caption="学籍总表（工作表「案例数据」）",
                headers=["学号", "姓名", "班级", "专业"],
                rows=[
                    ["2023001", "张伟", "高一(3)班", "计算机"],
                    ["2023002", "李娜", "高一(1)班", "会计"],
                    ["2023003", "王强", "高一(3)班", "计算机"],
                    ["2023004", "赵敏", "高一(2)班", "市场营销"],
                ],
                input_cols={0, 1, 2, 3},
            )
        ],
        extra_sheets=[
            (
                "选课记录",
                [
                    TableSpec(
                        caption="选课记录（工作表「选课记录」）",
                        headers=["学号", "课程", "成绩"],
                        rows=[
                            ["2023001", "数据结构", 92],
                            ["2023002", "数据库", 85],
                            ["2023001", "操作系统", 88],
                            ["2023003", "计算机网络", 76],
                        ],
                        input_cols={0, 1, 2},
                    )
                ],
            )
        ],
        result_intro=(
            "新工作表「查找结果」：先一块「案例数据」的学籍行，再一块「选课记录」的选课行，"
            "每块都带自己的表头，命中的学号用金色底标出；标题栏写明共几行、来自几个工作表。"
        ),
        result_tables=[
            TableSpec(
                caption="案例数据 ｜ 命中 1 行",
                headers=["学号", "姓名", "班级", "专业"],
                rows=[["2023001", "张伟", "高一(3)班", "计算机"]],
            ),
            TableSpec(
                caption="选课记录 ｜ 命中 2 行",
                headers=["学号", "课程", "成绩"],
                rows=[["2023001", "数据结构", 92], ["2023001", "操作系统", 88]],
            ),
        ],
        params=[
            ("查找内容", "2023001", "编号用「包含即可」最省心；怕误命中就选「完全一致」。"),
            ("匹配方式", "包含即可", "包含＝格子里出现这段字就算；完全一致＝整格相同。"),
            ("只在哪一列找", "A", "留空会扫每一列；学号都在 A 列，填 A 更快也更准。"),
            ("跳过的工作表", "结果预览,怎么用", "示例的说明页不必搜；正式用时留空即可。"),
            ("表头行数", "7", "两张表都是标题占 6 行，第 7 行是表头，第 8 行起才是数据。"),
            ("表头抄几行", "1", "只抄第 7 行那块真表头；上面的标题、说明留在原表，不搬过去。"),
            ("结果工作表名", "查找结果", "新表按来源分块，块头一行写着工作表名。"),
        ],
        why=[
            "学号散在学籍、选课、成绩多个工作表里，逐张翻最怕漏，宏一次扫完本工作簿。",
            "每块都带表头，抄出来的每一段都能单独看懂，不用回头对原表。",
            "命中的格子用金色标出，一屏就能定位到是哪一格对上了。",
            "只读原表、结果另存一张新表，原数据不会被改坏；同名的旧结果会先删掉重建。",
        ],
        widths=[14, 12, 14, 14],
        result_widths=[14, 12, 14, 14],
    )
)


def main(argv: list[str]) -> int:
    wanted = {a.upper() for a in argv[1:]}
    built = 0
    for spec in SPECS:
        if wanted and spec.key.upper() not in wanted:
            continue
        path = build(spec)
        built += 1
        print(f"{spec.key:>14}  {path.relative_to(ROOT)}")
    for vba in VBA_SPECS:
        if wanted and vba.key.upper() not in wanted:
            continue
        path = build_vba(vba)
        built += 1
        print(f"{vba.key:>14}  {path.relative_to(ROOT)}")
    print(f"\n{built} example(s) written to {OUT_DIR.relative_to(ROOT)}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main(sys.argv))
