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

import sys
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


def _merge_text(ws, row: int, text: str, ncols: int, *, font, fill=None, height=None, align=None) -> None:
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=ncols)
    cell = ws.cell(row=row, column=1, value=text)
    cell.font = font
    cell.alignment = align or Alignment(horizontal="left", vertical="center", wrap_text=True)
    if fill:
        for col in range(1, ncols + 1):
            ws.cell(row=row, column=col).fill = _fill(fill)
    if height:
        ws.row_dimensions[row].height = height


def _build_table(ws, table: TableSpec, start_row: int, tokens: dict[str, int]) -> int:
    """Write one table starting at `start_row`; return the row after it."""
    caption = ws.cell(row=start_row, column=1, value=table.caption)
    caption.font = SECTION_FONT
    caption.alignment = Alignment(vertical="center")

    header_row = start_row + 1
    for idx, text in enumerate(table.headers, start=1):
        cell = ws.cell(row=header_row, column=idx, value=text)
        cell.font = HEADER_FONT
        cell.fill = _fill(BLUE)
        cell.border = BORDER
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws.row_dimensions[header_row].height = 26

    for offset, row_values in enumerate(table.rows):
        row = header_row + 1 + offset
        for col in range(len(table.headers)):
            value = row_values[col] if col < len(row_values) else None
            formula = table.formulas.get(col)
            if isinstance(formula, list):
                formula = formula[offset]
            if formula is not None:
                value = str(formula).format(r=row, **tokens)
            cell = ws.cell(row=row, column=col + 1, value=value)
            cell.font = BODY_FONT
            cell.border = BORDER
            if col in table.fmts:
                cell.number_format = table.fmts[col]
            if col in table.input_cols:
                cell.fill = _fill(YELLOW_LIGHT)
            elif col in table.result_cols:
                cell.fill = _fill(BLUE_LIGHT)
            else:
                cell.fill = _fill(GREY)

    last_row = header_row + len(table.rows)
    return last_row + 2


def build(spec: ExampleSpec) -> Path:
    wb = Workbook()
    wb.calculation.fullCalcOnLoad = True
    ws = wb.active
    ws.title = spec.sheet
    ncols = max(len(t.headers) for t in spec.tables)

    _merge_text(ws, 1, spec.title, ncols, font=TITLE_FONT, fill=NAVY, height=30)
    _merge_text(
        ws,
        2,
        f"场景：{spec.scene}　|　对应功能：{spec.key}　|　改黄色格子的数字，蓝色结果会自动重算",
        ncols,
        font=SCENE_FONT,
        height=18,
        align=Alignment(horizontal="left", vertical="center"),
    )
    _merge_text(ws, 3, spec.intro, ncols, font=BODY_FONT, fill=ORANGE_LIGHT, height=34)

    for idx, (label, fill, color) in enumerate(LEGEND):
        cell = ws.cell(row=4, column=idx + 1, value=label)
        cell.font = Font(name=FONT, size=9, bold=True, color=color)
        cell.fill = _fill(fill)
        cell.border = BORDER
        cell.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[4].height = 18

    tokens: dict[str, int] = _table_tokens(spec)
    row = 6
    for table in spec.tables:
        row = _build_table(ws, table, row, tokens)

    why_row = row + 1
    _merge_text(ws, why_row, "为什么这样写 / Why it works", ncols, font=WHY_HEAD_FONT, fill=PURPLE_LIGHT, height=22)
    for offset, text in enumerate(spec.why):
        _merge_text(
            ws,
            why_row + 1 + offset,
            f"{offset + 1}. {text}",
            ncols,
            font=WHY_FONT,
            fill=PURPLE_LIGHT,
            height=30,
        )
    footer_row = why_row + len(spec.why) + 2
    _merge_text(ws, footer_row, spec.footer, ncols, font=NOTE_FONT, height=18)

    for idx, width in enumerate(spec.widths[:ncols], start=1):
        ws.column_dimensions[get_column_letter(idx)].width = width
    ws.freeze_panes = "A6"
    ws.sheet_view.showGridLines = False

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


def main(argv: list[str]) -> int:
    wanted = {a.upper() for a in argv[1:]}
    built = 0
    for spec in SPECS:
        if wanted and spec.key.upper() not in wanted:
            continue
        path = build(spec)
        built += 1
        print(f"{spec.key:>14}  {path.relative_to(ROOT)}")
    print(f"\n{built} example(s) written to {OUT_DIR.relative_to(ROOT)}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main(sys.argv))
