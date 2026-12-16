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
