# ClaraEasyExcel

<div align="center">

![版本](https://img.shields.io/badge/version-1.8.1-blue)
[![许可证: MIT](https://img.shields.io/badge/license-MIT-blue.svg)](./LICENSE)
![Python](https://img.shields.io/badge/python-3.11%2B-blue)
![平台](https://img.shields.io/badge/platform-windows-blue)

**轻量 Excel 外挂助手 — 悬浮置顶、一键启动、无需安装。**

[English](./README.md) · 中文 · [版本更迭](#版本更迭)

</div>

---

ClaraEasyExcel 是一款小而轻的 **悬浮外挂小窗口**，紧贴 Microsoft Excel 运行，帮助
Excel 新手快速编写常用内部公式和（规划中）VBA 宏：

- **智能意图识别** — 输入"匹配"或 lookup，ClaraEasyExcel 自动推荐 VLOOKUP
- **逐步参数向导** — 不用死记参数顺序和引号，跟着向导填就对
- **内置注意事项与警告** — 为什么查找表要加 `$`、什么时候用 FALSE / TRUE
- **实时错误诊断** — Excel 返回 `#N/A`？ClaraEasyExcel 告诉你原因和修正方法
- **一键写入** — 公式直接落到活动单元格，干净利落

我们以 **纯外挂** 形态交付（而非 Excel 插件）—— 一个 PyInstaller 打包的 EXE，
零注册表改动、零部署烦恼。详见 [为什么选外挂？](#为什么选外挂而非-excel-插件)。

---

## 目录

- [为什么选外挂而非 Excel 插件？](#为什么选外挂而非-excel-插件)
- [功能特性](#功能特性)
- [架构](#架构)
- [快速开始](#快速开始)
- [Roadmap](#roadmap)
- [许可证](#许可证)
- [版本更迭](#版本更迭)

---

## 为什么选外挂而非 Excel 插件？

|                       | 外挂（本项目）            | Excel 插件（VSTO / Office JS） |
|-----------------------|:-------------------------:|:------------------------------:|
| 开发环境              | Python + PySide6 + pywin32 | VS + Office 开发工具 / Node + Yeoman |
| 部署                  | 一个 PyInstaller EXE      | ClickOnce / MSI + 信任中心各种拦截 |
| GUI 自由度            | 完整 Qt 控件集            | VSTO 仅限 WPF；Office JS 受 HTML 沙箱限制 |
| Excel 跨版本兼容性    | COM 接口 2007 → 365 稳定  | Office JS 规范随版本变化       |
| 外部调用 / LLM 接入   | 零摩擦                    | Office JS 沙箱有限制           |

外挂路线 **开发更简单、发布更省心、扩展更自由**。COM 自动化接口自 Excel 2007
以来一直稳定，十年内大概率不会变 —— 我们就赌这一点。

---

## 功能特性

### 公式引擎（v1.3.13 — 5 个核心公式）

每个公式都自带完整的 **引导 → 生成 → 诊断** 流水线：

| 公式 | 意图关键词（示例） | 向导步数 | 诊断覆盖 |
|------|-------------------|----------|---------|
| **VLOOKUP** | 匹配 / 查找 / vlookup | 5 步 | `#N/A` / `#REF!` / `#VALUE!` |
| **XLOOKUP** | xlookup / 新式查找 / 从左查找 | 6 步（Office 365 / 2021） | `#N/A` / `#NAME?`（不支持版本） |
| **INDEX+MATCH** | index / match / 两维查找 | 5 步 | `#N/A` / `#VALUE!` — 所有 Excel 版本通用 |
| **SUMIF** | sumif / 条件求和 | 4 步 | `#VALUE!` / `#NAME?` |
| **SUMIFS** | sumifs / 多条件求和 | 6 步 | `#VALUE!`（区域大小不一致） |
| **COUNTIF** | countif / 条件计数 | 3 步 | `#VALUE!` |
| **COUNTIFS** | countifs / 多条件计数 | 5 步 | `#VALUE!` |
| **AVERAGEIF** | averageif / 条件平均 | 4 步 | `#DIV/0!`（没有匹配项） |
| **IFERROR** | iferror / #N/A / 容错 | 3 步 | `#NAME?` |
| **IFS** | ifs / 多条件判断 | 6 步（Excel 2016+） | `#NAME?`（不支持版本） |
| **CONCAT / CONCATENATE** | concat / 拼接 / 合并文本 | 2 步 | `#NAME?` → 降级 CONCATENATE |
| **LEFT / RIGHT / MID** | left / right / mid / 截取子串 | 5 步 | `#VALUE!` |
| **FIND / SEARCH** | find / search / 查找位置 | 5 步 | `#VALUE!`（找不到） |
| **SUBTOTAL** | subtotal / 忽略隐藏行的统计 | 3 步 | `#VALUE!`（函数代码无效） |
| **NOW / TODAY** | now / today / 当前时间或日期 | 2 步 | 易失函数——自动刷新 |

每个公式都附带语法定义、示例、使用技巧，以及 **自动绝对引用（`$`）** ——
公式下拉时查找表不会意外漂移。

### UI

- **无边框悬浮窗口** — 可拖动、置顶、可最小化 / 关闭
- **首页** — 关键词搜索 → 公式卡片列表
- **向导页** — 逐步填写参数，实时提示、警告、"从 Excel 选单元格"按钮：
  可先切换到任意工作表，点击或框选一次即自动填入（带表名，如 `Sheet2!B:D`）
- **预览页** — 公式实时预览、一键写入、复制到剪贴板、自动诊断并提供"一键套用"修复
- **中英文切换** — 标题栏按钮切换，关闭时自动保存语言状态

---

## 架构

```
┌─────────────────────────────────────────────────────────────────┐
│                          entry.py                               │
└──────────────────────────┬──────────────────────────────────────┘
                           ▼
                  ┌─────────────────┐
                  │  mkr / app.py   │  launch()
                  └────────┬────────┘
                           ▼
┌──────────────────────────────────────────────────────────────────┐
│                         mkr / gui.py                            │
│  ┌─────────┐  ┌─────────┐  ┌─────────┐                        │
│  │ Home    │  │ Wizard  │  │ Preview │   QStackedWidget         │
│  └────┬────┘  └────┬────┘  └────┬────┘                        │
└───────┼────────────┼────────────┼───────────────────────────────┘
        │            │            │
        ▼            ▼            ▼
┌──────────────────────────────────────┐   ┌──────────────────────┐
│ mkr / intent.py  关键词 → 公式推荐 │──▶│ mkr / formulas /     │
│                                      │   │ base.py + vlookup, ... │
│                                      │   │ @register() 装饰器    │
└──────────────────────────────────────┘   └───────────┬──────────┘
                                                       │
                                                       ▼
                                     ┌─────────────────────────────┐
                                     │ mkr / excel_bridge.py        │
                                     │ pywin32 · Excel.Application  │
                                     │ connect / get_active_cell /  │
                                     │ set_formula / get_cell_error │
                                     └──────────────┬──────────────┘
                                                    ▼
                                               Microsoft Excel
```

辅助模块：

| 模块 | 作用 |
|------|------|
| `mkr/i18n.py` | 全部中英文文本 —— 统一 `tr(key, lang)` 接口 |
| `mkr/config.py` | 配置持久化 —— 语言、窗口位置、最近公式、自动连接开关。PyInstaller 冻结时便携模式（EXE 同目录 `config.json`），不可写降级到 `%APPDATA%\ClaraEasyExcel` |

---

## 快速开始

### 环境

- **仅限 Windows**（pywin32 + Excel COM）
- Python ≥ 3.11（已在 3.15 测试）
- 已安装 Microsoft Excel（2019 / 2021 / 365 测试通过）

### 安装

```powershell
cd ClaraEasyExcel

# 创建虚拟环境（推荐但非必须）
python -m venv .venv
.\.venv\Scripts\activate

pip install -e .          # 运行时依赖：PySide6 + pywin32
pip install -e ".[dev]"   # + pytest + ruff
```

### 运行源码

```powershell
# 双击 run.bat，或者：
pythonw entry.py          # 无黑色控制台（推荐）
# 或者：
python entry.py           # 显示控制台（调试时用）
```

### 打包为单文件 EXE

```powershell
pyinstaller --onefile --windowed --name ClaraEasyExcel entry.py
# 输出：dist\ClaraEasyExcel.exe
```

### 开发检查

```powershell
ruff check .
pytest -v
```

---

## Roadmap

- **v1.1.0** — 新增 XLOOKUP、INDEX+MATCH、IFS、SUMIFS、COUNTIFS、IF、LEFT/RIGHT/MID、FIND、SUBTOTAL；VBA 宏模板引擎（预装 10 个常用宏）
- **v2.0.0** — 关键词匹配 → LLM 自然语言；支持嵌套公式生成与自然语言 VBA；可选 Ollama 本地后端

---

## 许可证

MIT — 详见 [LICENSE](./LICENSE)

---

<a id="版本更迭"></a>
## 版本更迭

### 最新 — v1.8.1（2026-12-04）

- **「套 IFERROR 容错（找不到时显示空白）」在所有公式里都固定为最后一个选项。** 它只是把错误掩盖成空白、并不真正修公式，所以统一排在真正能解决问题的一键方案之后。排序在预览页渲染时统一处理（`_order_suggestion_cards`），对全部公式生效：一键修复方案在前、纯提示居中、IFERROR 兜底永远最后。

### v1.8.0（2026-12-03）

- **VLOOKUP 查找列选错时，一键套用现在能真的生成可用公式。** 两个叠加 bug 导致之前的一键套用过不了：① `"*"&Sheet2!B2&"*"` 被误判为纯引号字面量，去掉首尾引号变成 `*"&Sheet2!B2&"*` 这种垃圾字符串，全工作簿搜候选自然搜不到；② `diagnose()` 根本不接受 bridge，写入后 #N/A 报错时只给静态卡片，主动探测完全没跑。现在：先识别通配符模式、正确抽取中间单元格读值；diagnose 接受 bridge，post-write 报错也主动全工作簿搜候选列；真实数据验证：用户公式 `VLOOKUP("*"&Sheet2!B2&"*", A:H, 3, FALSE)`（第一列是序号，实际值在 B 列）一键套用变成 `VLOOKUP("*"&Sheet2!B2&"*", $B:$H, 2, FALSE)`，Excel 返回"李璇"（正确）。
- **所有 15 个公式类的 `diagnose` 签名统一成 `diagnose(formula, error, *, bridge=None, **args)`**，gui 层的 bridge 和 wizard_args 现在能传给任何公式的 diagnose，为后续让其他函数也主动探测 Excel 数据、生成真正可用的一键方案铺好路。
- **通配符 fix 不再重复包两层 `*`**：原 lookup 已经是 `"*"&X&"*"` 时，不会再生成 `"*"&"*"&X&"*"&"*"` 的垃圾公式。

### v1.7.6（2026-12-03）

- **「一键套用」按钮改到卡片左侧。** 窗口缩小时按钮常被滚动条挡住，现在按钮靠左，右侧留出空白。

### v1.7.5（2026-12-03）

- **修复最后一步（预览页）经常无法拖动窗口。** 原因：该页大部分面积被「公式预览框」「一键方案公式框」和体检建议滚动区占据，这些控件会吞掉按下事件（可选中的文字、滚动区域），事件传不到窗口，拖动就失效。现在改为应用级事件过滤器统一接管：除按钮、输入框、下拉框、列表、滚动条这些真正的控件外，按住窗口任意位置都能拖动；同时去掉两个公式框的鼠标选中，避免按下即进选区。按钮点击、列表选择、滚动条拖动均保持原样。

### v1.7.4（2026-12-03）

- **四条边的缩放热区从 6px 放宽到 14px，与四个角一致。** 圆角面板的 frame 子控件盖住了窗口外侧那条窄热区，之前鼠标要非常精确地停在 5px 边缘才会出现 ↔ / ↕ 光标。现在上下左右都能从容抓取，光标提示范围同步放大。

### v1.7.3（2026-12-03）

- **四个角现在都能拖动缩放。** 两个问题叠加：① 圆角面板的 frame 子控件盖住了窗口外侧那条 6px 热区，角落几乎点不到；② 角区返回值是 `"lt"/"rb"`，而光标映射表用的是 `"tl"/"br"`，所以角上从不显示对角光标，看起来像不能拖。现在角部改用 14px 的宽松热区，统一为 `tl/tr/bl/br`，并由应用级事件过滤器在子控件上拦截角部按压，直接进入缩放而不是移动窗口。

### v1.7.2（2026-12-03）

- **去掉右下角的方块把手，恢复圆角外观。** 该把手被全局 `QWidget` 样式涂成实心方块，正好压在面板的圆角上。缩放功能本身不依赖它——拖动任意边或四个角仍可调整大小，右下角圆角现在完整露出。

### v1.7.1（2026-12-03）

- **修复鼠标离开窗口边缘后指针卡在缩放/拖动样式。** 以前缩放光标只设置在窗口本体上，指针移进面板内部控制区后，这些子控件收不到移动事件，光标就一直停留在双箭头样式。现在整棵控件树都开启鼠标跟踪，并由应用级事件过滤器统一根据指针位置刷新：在边缘显示对应缩放手型，进入面板内部立即恢复普通箭头；后创建的列表卡片等控件也会自动纳入。

### v1.7.0（2026-12-03）

- **一键套用现已覆盖所有函数。** 把 VLOOKUP v1.6.3 的探测逻辑抽成公共 `probe` 模块，全函数复用：
  - **XLOOKUP / INDEX+MATCH** — 查找值不在查找列时，自动扫描 Excel 找到真正包含它的列，一键改写查找区域（返回区域和行范围保持不变），而不是只丢一个 #N/A。
  - **SUMIF / SUMIFS / COUNTIF / COUNTIFS / AVERAGEIF** — 对纯文本条件做实地检查。条件值在条件区域里不存在时，给出两个方案：把区域指向真正包含它的列，或改成 `*包含*` 通配符。
  - **FIND** — 提供忽略大小写的 `SEARCH` 等价写法。
  - **LEFT/RIGHT/MID** — 识别 MID 起始位置非法并改成 1。
  - **SUBTOTAL** — 提供 `+100` 版本，可同时跳过手动隐藏行。
  - **所有函数** — 统一给出跨文件提醒和「套一层 IFERROR」的一键方案（未套过时）。
- 公共工具：地址解析/重建（前缀 + 列 + 行范围）、实时取值、整列扫描、按工作簿/sheet 优先级的候选排序。

### v1.6.5（2026-12-03）

- **整个窗口可以自由调整大小。** 拖动任意边或四个角即可缩放，右下角还新增了一个可见的缩放把手。最小尺寸保持 300×360，布局不会塌。圆角面板外增加了 5px 透明边缘作为拖动热区，鼠标移到不同边会变成 ↔ / ↕ / ⤡。关闭时仍会记住窗口大小。

### v1.6.4（2026-12-03）

- **预览页新增「上一步」按钮**，位于「复制公式」和「写入 Sheet2!R5」之间。点击后回到向导页，且所有已填写内容保持不变，改错选值不用从头再来。

### v1.6.3（2026-12-03）

- **修复「主动探测永远返回 None」。** `_with_protection` 成功时直接返回被包裹函数的原始结果（这里是 list），但 `read_range_values` / `find_lookup_candidates` / `list_open_workbooks` 仍然对它调 `.get("ok")` → 抛 `AttributeError` → 被外层吞掉变成 `None`。结果就是 VLOOKUP 永远无法确认「查找值不存在」，因此一张带按钮的卡片都出不来。三处都改为先用 `isinstance(out, dict)` 判断。
- **候选排序。** 当查找值在多个工作簿里都存在时，修复方案优先选**与原查找表同工作簿 + 同 sheet** 的那一列；只有确实在别处时才生成完整限定引用。之前是哪个工作簿先被 Excel 列出来就用哪个。
- **卡片排序。** 带「一键套用」的卡片现在排最上面，不会被纯提示卡片挤到滚动区下面。
- 已用真实工作簿验证：`VLOOKUP(Sheet2!B2, '[国开行转账明细 - 副本.xlsx]Sheet2'!$C:$I, 3, FALSE)` → 探测读到 `20260929548200`，在 B 列找到，输出 `…!$B:$I, 4, FALSE` 并附带「一键套用」按钮。

### v1.6.2（2026-12-02）

- **修复「一键套用按钮从未出现」的根因。** 两个 bug 叠加：
  1. `ExcelComBridge.get_cell_value` / `read_range_values` 走的是 `ActiveSheet.Range(address)`，无法解析带工作簿限定的地址（如 `'[文件.xlsx]Sheet2'!D10`），直接抛异常。于是所有「主动查 Excel」的检查都静默返回 `None`，VLOOKUP 只剩跨文件之类的结构性提醒，从来没有可套用的 fix。现在两个方法统一走新的 `_resolve_range()`：先试 `Application.Range`（支持 `A1`、`Sheet2!A1`、`'[文件]Sheet2'!A1`），失败再回退到活动 sheet。
  2. `_first_col_ref` 把 sheet 前缀重复拼了一次（`Sheet2!$G$1:Sheet2!$G$3000`），还把 `$` 拼成了 `$$G$3000` —— 非法地址。现在正确输出 `Sheet2!$G$1:$G$3000`。
- **`find_lookup_candidates` 不再排除原工作簿 / 原 sheet。** 查找值所在的列往往就在出问题的同一张表里（比如范围从 `G` 开始，但键其实在 `E` 列）。现在只跳过原来那个确认无匹配的列——而它本来也不会被选中。扫描深度提升到 3000 行 / 最多读 120 列。
- **一键套用不会再在「写入」时被丢弃。** 以前 `_write_to_excel` 会用向导参数重新 build 公式，把套用的修复悄悄覆盖回原始的错误公式。现在只要套用过修复，就直接写入预览里的 body；`set_formula` 会重置套用状态。
- 套用修复后不再用「旧的向导参数」重跑预检（否则会把已修的「找不到」卡片又刷回来），但仍然会检查写入后的实际错误。

### v1.6.1（2026-12-02）

- **公式方案卡片现在会在预览页（最后一步）提前出现——点「写入」之前就能看到。** v1.6.0 只有在 Excel 实际算出错误后才显示卡片，用户必须先点写入才能看到哪里错了。v1.6.1 在 FormulaBase 新增了 `suggest(body, **args)` 钩子——不等 Excel 执行，只看公式本身的结构就能给出预防建议。PreviewScreen 的 `render_diagnostics` 把两类卡片合并到同一个可滚动列表里：💡 体检建议（琥珀色边框、「体检建议」徽章）+ 🚨 实际错误（红色边框、「实际错误」徽章）。
- VLOOKUP 率先有了 3 种真·预防检查：
  - 用了近似匹配（TRUE/1） → 提醒「查找列必须先排序」，并给出一键切回精确匹配的修复
  - 返回列索引 = 1 → 等于把查找值又抄了一遍，提示改别的列
  - 查找表来自另一个文件（含 `[...]`） → 提醒源文件要保持打开
- 每张卡片保留「一键套用」按钮；套用后会重新跑 suggest + diagnose，所以换了新 body 后体检建议自动刷新。
- 新增 i18n 键：diag_precheck、diag_section_pre / post、diag_precheck_prompt、diag_fix_prompt、preview_ready。
- 旧的 `set_diagnostics` 已删除——`_show_preview`、`refresh_texts`、`_write_to_excel` 三个入口统一走 `render_diagnostics(wizard_args)`。

### v1.6.0（2026-12-02）

- **公式错误时，每个修复方案都变成一张卡片：点一下即可套用。** 当 Excel 对公式返回 `#N/A` / `#REF!` / `#VALUE!` 等错误时，预览页现在每张卡片对应一种可能的修复方案，卡片里依次展示：📌 错误类型 + 为什么错 + 💡 大白话方案说明（例如「用 A2 作为查找对象，去 $D:$D 的第一列里找，返回第 3 列」）+ 替换公式本身（等宽字体）+「一键套用」按钮。用户可以读完所有方案，挑自己最能看懂的那个点一下——预览框立即换成修复后的公式。
- `Suggestion` 新增 `zh_plan` / `en_plan` 字段存放方案的大白话说明；VLOOKUP 的 diagnose 现在会先把当前公式拆参数（查找值 / 查找表 / 返回列 / 匹配方式），再针对 `#N/A` 生成「通配符模糊匹配 / IFERROR 容错 / 拼写检查」三种可套用方案，针对 `#REF!` 生成「把返回列索引改成不超过查找表列数」的具体方案，`#VALUE!` 方案会把当前参数原样列出来让用户核对。
- PreviewScreen 从单一的 `diag_text` / `diag_fix_btn` 改成可滚动的卡片列表；切语言时所有卡片重渲染，保证方案说明也是当前语言；写入后再查一次单元格状态，如果还报错就继续显示修复方案。

### v1.5.0（2026-12-02）

- **新增 10 组公式，总计 15 种。**  XLOOKUP（新式 VLOOKUP，自带未找到回退值）、INDEX+MATCH（万能两维查找，兼容所有 Excel 版本）、SUMIFS / COUNTIFS（多条件 AND 逻辑）、AVERAGEIF（条件平均）、IFS（多分支判断，Excel 2016+）、LEFT / RIGHT / MID（子串截取三合一）、FIND / SEARCH（查找文本位置）、SUBTOTAL（忽略隐藏行的统计——筛选列表必备）、NOW / TODAY（当前时间/日期，自动刷新）。
- 每组公式都带完整元数据（语法、示例、双语 tips、按错误类型的 diagnose），首页搜索和自然语言意图识别也覆盖了新公式的关键词。
- `tests/test_formulas.py` 注册表数量从 5 改成 ≥ 15；ruff 检查全部通过。

### v1.4.4（2026-12-02）

- **不用点按钮，直接在 Excel 里选就够了——任何一步都生效。** 每个「单元格 / 区域」步骤都会静默监视 Excel 的选区（每 400 ms）。如果你没点「选单元格」/「框选区域」，而是直接在 Excel 里点单元格或拖选区域，引用会自动显示在该步的输入框里。手动输入引用时不会被打扰；「选单元格」/「框选区域」按钮的行为保持原样。

### v1.4.3（2026-12-01）

- **第 1 步会自动填入 Excel 当前选中的单元格。** 打开公式向导时如果你正停在目标单元格上，这个引用会直接显示在第 1 步，可以马上点「下一步」；点「选单元格」重新选择则覆盖预填值，与原来一致。

### v1.4.2（2026-12-01）

- **第 1 步选定的输出单元格会锁定工作簿和工作表。** 打开多个文件时，从第 1 步到最终写入之间来回切换 Excel，公式可能被写到写入瞬间活动的工作簿里。现在向导会记住输出单元格所属的工作簿（名称 + 文件夹），写入时在已打开的工作簿中精确找回它并写入；如果该文件已被关闭，会提示「workbook not open」，而不是悄悄写到别的文件里。跨文件引用也按这个锁定的工作簿判断前缀，`[Book.xlsx]Sheet2!$B:$D` 始终正确。

### v1.4.1（2026-12-01）

- **打开多个 Excel 时，现在一定连接最前面的那个。** 以前连接会一直停留在最早附着上的实例。现在：有 Excel 获得焦点就连那个；焦点在别的程序（包括本软件这个置顶悬浮窗）时，取 Z 序最顶层的 Excel；被最小化的 Excel 不再参与。状态栏每 2 秒重新检测一次，所以「Excel 已连接 · 书名.xlsx」显示的就是眼前这个文件，不会再写到看不见的窗口里。

### v1.4.0（2026-12-01）

- **所有公式的第 1 步改为先选输出单元格。** 每个向导的第 1 步都是「① 输出单元格」：先在 Excel 中点选公式要写入的单元格（与 Excel 的习惯一致——先点目标格，再填公式）。预览页的写入按钮会显示「写入 Sheet1!R2」，并精确写入该单元格；第 1 步留空则保持原行为（写入当前活动单元格）。所有公式参数整体后移一步（VLOOKUP 变为 5 步、SUMIF 4 步、COUNTIF / IFERROR 3 步、CONCAT 2 步）。

### v1.3.19（2026-12-01）

- **README 示例改用通用文件名。** 变更记录和用法示例中引用真实用户文件的地方，统一替换为「销售明细.xlsx」/「销售明细 - 副本.xlsx」。

### v1.3.18（2026-12-01）

- **跨文件取数时，引用会自动带上工作簿名。** 之前从「销售明细.xlsx」选 `Sheet1!B2`、从「销售明细 - 副本.xlsx」框选 `Sheet2!B:D`，生成的公式是 `VLOOKUP(Sheet1!B2, Sheet2!$B:$D, …)`——Excel 会在公式所在工作簿里找 `Sheet2`，因此永远跨不到另一个文件。现在选区快照会记录来源工作簿（及所在文件夹），在预览和写入时自动补上 `'[销售明细 - 副本.xlsx]Sheet2'!$B:$D` 前缀；同一个文件内的引用仍然保持简洁。取数模式下判断"切换工作表"也改为比较工作簿 + 工作表，两个文件都有同名 Sheet1 时不会再误判。用户手动改过的参数保持原样。

### v1.3.17（2026-11-30）

- **向导步骤内容区现在支持滚动。** 每个向导步骤底部的注意事项（tips）和提示在窗口较小时会被压缩看不见——因为底部按钮行占满了剩余空间。现在步骤主体（标题 → tips）放进 `QScrollArea`，底部按钮行固定在窗口底下，窗口太小时可以滚动查看 tips。

### v1.3.16（2026-11-30）

- **首页公式卡片单击即可启动向导。** 原来公式列表用的是 `itemDoubleClicked` 信号，需要双击才会打开。改为 `itemClicked`，现在单击卡片就能进入向导。

### v1.3.15（2026-11-30）

- **向导最后一步按钮文字改为"下一步"。** 向导最后一步（如 VLOOKUP 4/4）的右下角按钮之前显示的是预览页的"写入活动单元格"，但点击后实际上是跳到预览页（预览页另有自己的写入按钮）。现在向导每一步的下一步按钮统一显示"下一步 →"。

### v1.3.14（2026-11-30）

- **选和基准地址相同的区域现在可以自动确认了。** v1.3.13 加了
  `_pick_saw_change` 作为确认保护，防止点 Sheet 标签时 down→up 泄漏——但副作用
  是：如果用户进入取数模式时选中的恰好就是目标区域，或者切 Sheet 后 rebase 的
  地址正好就是要选的格，`sig` 永远等于 `base["ref"]`，`_pick_saw_change` 永远不
  会被设置，轮询就会一直等 30 秒超时而不是松开鼠标立即确认。现在确认条件简化为
  `sig != base["ref"] or click_done`，配合新的 `_pick_ignore_up` 标志——当标签点击
  的按下跨越了 rebase 边界时，抑制紧接着的那一次 down→up，既保证"主动 click 即
  确认"，又不放松"Tab click 不确认"。新增回归覆盖：(a) 进入时已选中目标区域，
  (b) 切 Sheet 后点击自动选中的格，(c) 原有的 Tab click 不得确认场景。

### v1.3.13（2026-11-30）

- **点击 Sheet 标签不再自动确认 `A1`。** 取数轮询原来有两处问题：(1) 切 sheet 时
  rebased 了 `_pick_click_done` 但没 rebased `_pick_pressed`，所以点标签本身的
  down→up 会泄漏到新 sheet 的轮询窗口里；(2) 确认条件 `sig != base["ref"] or
  _pick_click_done` 把所有 down→up 都当成一次取数，包括点 Sheet 标签那次
  —— 这就是为什么切 Sheet2 后 Excel 自动选中的 `Sheet2!A1` 被直接填入、窗口
  弹回。现在 rebased 同时清空 `_pick_pressed` 和 `_pick_saw_change`，确认条件
  改为要求地址必须真正偏离基准（`sig != base["ref"]`）；先选别处再点回同格的
  重选场景通过 `_pick_click_done and _pick_saw_change` 保留。新增回归测试
  `tests/test_pick_flow.py::test_switch_sheet_then_drag_BD_confirms_only_BD`，
  完整模拟"销售明细.xlsx 第 2 步"的用户操作路径。

### v1.3.12（2026-11-30）

- **软件不再自行启动 Excel。** `connect()` 原本会重试 8 秒，仍找不到窗口时就用
  `Dispatch` 新建一个可见的 Excel 并加一个空白工作簿——冷启动时用户自己的 Excel
  稍晚出现，就会看到多出来的空白 Excel。现在启动软件只"附着"到已打开的 Excel；
  找不到时状态栏显示"Excel 未运行 — 请先打开 Excel 文件"，窗口每 4 秒静默重试
  （遵守 `auto_connect` 设置）。
- 重试由 8 次 × 1 秒改为 3 次 × 0.2 秒，冷启动不再卡住界面数秒。
- 删除 `_we_started_it` 及 `co_uninit()` 里的 `Quit()` 分支：软件从不拥有 Excel
  实例，也就绝不会关闭用户的 Excel。
- 新增测试 `tests/test_bridge_no_spawn.py`，断言 `Dispatch` 永远不会被调用。

### v1.3.11（2026-11-27）

- **状态栏渐变里不再出现绿色。** 原来的冷端是冰青色 `#8BE9FD`，它与白色或紫色背景
  混合时绿通道会占上风，看起来发绿。现在改为金黄 `#FFD479` → 白 → 蓝紫 `#9DB8FF`，
  每一段都是偏蓝的；浅色主题的冷端也从青色换成 `#1D4ED8`。测试中断言冷端
  B > G，避免绿色再次混入。

### v1.3.10（2026-11-27）

- **状态栏文字改为三段渐变**，不再是单一颜色：金黄 → 白 → 冰蓝横贯文字，在紫色
  背景上更醒目，同时保留呼吸式闪烁。`QLabel` 只能绘制纯色，因此由
  `StatusLabel.paintEvent` 用渐变画笔绘制文字，且渐变按文字实际宽度铺开（不会浪费
  在右侧空白上）。浅色主题下自动换成深琥珀 → 近黑 → 深青，保证对比度。

### v1.3.9（2026-11-27）

- **左下角的状态文字改为"呼吸式"闪烁**：透明度在 1.0 与 0.45 之间以 2.6 秒周期、
  InOutSine 曲线缓慢起伏，比生硬的开关式闪烁更有质感。`QLabel` 本身没有透明度
  属性，因此用 `QGraphicsOpacityEffect` + `QPropertyAnimation` 实现。新增测试
  `tests/test_status_pulse.py`。

### v1.3.8（2026-11-27）

- **左上角标题只保留 `ClaraEasyExcel`。** 后面的"— Excel 智能助手 vX.Y.Z"在紧凑
  窗口里本来就被截断了，现在连横线一起删除。

### v1.3.7（2026-11-27）

- **修复：卡片第一行顶部被裁、两行看起来压在一起。** 列表行的样式里还留着
  `padding: 6px`，卡片实际拿到的矩形比代码预留的高度少 12px（宽度也少 12px），
  Qt 于是把文字标签压到最小高度以下，粗体标题的上缘就被切掉了。现在去掉行的
  padding，行高改为 `max(heightForWidth, minimumSizeHint) + 4`。
- 第一行字号回到 12px（v1.3.5 曾把它加到 13px）。
- 新增回归测试 `test_card_text_is_never_squeezed`：在 320×420 下渲染首页，断言
  卡片和文字标签都不会小于自身最小高度。

### v1.3.6（2026-11-27）

- **修复公式卡片内两行文字挤在一起的问题**：加粗标题与下面的示例公式原来只隔
  1px。现在行间距 5px，标题下方再加 3px 内边距，两行层次分明。

### v1.3.5（2026-11-27）

- **公式卡片不再显示下面的说明段落。** 每张卡片现在只有标题行——公式名 + 一句
  简要说明（如 `VLOOKUP 条件查找`）——加上示例公式。省出来的高度给了这一行和行间
  距，5 个公式正好铺满首页，不再出现下方大片空白。
- `tests/test_home_cards.py` 现在锁定"卡片只有两行文字"。

### v1.3.4（2026-11-27）

- **窗口整体缩小：由 420×600 改为 320×420（宽约 -24%，高约 -30%）**，各处
  留白同步收紧，遮挡 Excel 的面积明显减少。
  - 三个页面、标题栏、公式卡片、列表行的边距与间距全部缩小；按钮、输入框、
    公式框的内边距和字号也各降一档。
  - 卡片宽度改为跟随可视区（以前按最长示例公式撑开，在窄窗口里会出现横向滚动条
    并截断文字），过长的示例公式自动换行。
  - 保存的窗口尺寸若仍等于旧默认值 420×600，视为"从未手动调整过"，将按新的紧凑
    尺寸打开；用户自己拖过的尺寸保持不变。
  - 最小尺寸调整为 300×360。

### v1.3.3（2026-11-27）

- **修复：鼠标扫过公式卡片时会一行一行地亮起。** 卡片样式用了裸 `QWidget`
  选择器，把卡片里每个 `QLabel` 也一起选中了——每行文字各自绘制圆角背景、各自
  带 `:hover`，所以鼠标沿三行说明往下扫时，亮起的是光标所在的那一行而不是整张卡片。
- 现在样式限定为 `QWidget#formulaCard`，内部文字标签背景透明且不接收鼠标事件：
  **整张卡片**作为一个整体高亮，鼠标不会"卡"在某一行上。
- 顺带修正：卡片示例公式跟随界面语言（英文界面此前显示的是中文示例）。
  新增回归测试 `tests/test_home_cards.py`。

### v1.3.2（2026-11-27）

- **修复：「下一步」左边的按钮是空白的。** `btn_prev` 虽然创建了、也绑定了返回
  的处理函数，但 `_refresh_static_texts()` 从未给它设置文字，所以「下一步」旁边
  显示的是一个没有字的按钮。现在它始终显示 **上一步 / Back**，切换语言后也正确。
- 新增回归测试：`tests/test_wizard_flow.py`。

### v1.3.1（2026-11-27）

- **修复：可以框选任意工作表的区域，且想拖多久就拖多久。** 以
  销售明细.xlsx 第 2 步（框选区域，目标是 Sheet2 的 B:D 列）为例：
  原先连点 Sheet2 工作表标签都会被当成"选好了"，一次长距离拖选也会被截断成一列。
  - **切换工作表属于导航，不算选择。** 点击其他工作表标签会让选区变成新表的
    活动单元格，旧逻辑只比较地址，于是把它当成了"用户选的就是它"。现在检测到
    工作表变化时只更新基准、绝不确认。
  - **按住左键时不确认任何选区。** 从 B 拖到 D 的过程中会在 `B:B` 停留超过一次
    轮询；在那里确认会把区域固化成一列，而且把窗口弹回前台还会直接中断拖动。
    现在通过 `GetAsyncKeyState` 读取真实按键状态，只在松开鼠标后才确认。
  - **取到的引用带工作表名**（`Sheet2!B:D`），生成的公式因此指向正确的表：
    `VLOOKUP(A2, Sheet2!$B:$D, 3, FALSE)`。整列 / 整行选区自动简化：
    `B1:D1048576` → `B:D`，`A3:XFD3` → `3:3`。
  - 新增回归测试 `tests/test_pick_flow.py`。

### v1.3.0（2026-11-27）

- **选单元格现在在 Excel 中选一次即自动确认。** 点击「选单元格 / 框选区域」后，
  侧边窗口会自动最小化，让 Excel 完全置于前台；在 Excel 中点击或框选目标一次，
  约 400 毫秒后地址会自动填入，窗口也会自动弹回——无需再切回本软件点确认。
- 轮询间隔从 500 毫秒缩短到 200 毫秒，且要求连续两次轮询结果一致才确认：单击
  即时捕获，拖动框选则在拖动结束后才捕获，不会取到半途的选区。
- 向导中所有选单元格 / 选区域的步骤都统一为这套「一次选择即确认」的逻辑。
- 若 20 秒内未检测到新选择，窗口会自动弹回并保持取数模式，仍可点「读取选中单元格」
  手动兜底（例如想取进入模式时就已选中的那个单元格）。

### v1.2.3（2026-11-27）

- **修复：向导一次点击跳过好几步**（例如填完 VLOOKUP 第 1～4 步、返回首页再
  进入，点一次「下一步」会从第 1 步直接跳到第 4 步）。
  根因：`_render_step()` 里调用的是无参 `btn_next.disconnect()`，PySide6 会抛
  `TypeError`（“not enough arguments”）且**什么也没断开**，于是每渲染一步就多
  叠加一个 `clicked` 连接，点一次相当于连点多次。
- 现在 `btn_next` 通过记录槽位的 `_connect_next` 绑定，始终只有一个处理方法。
  新增回归测试 `tests/test_wizard_flow.py`：一次点击只前进一步、重新进入向导
  必从第 1 步开始。

### v1.2.2（2026-11-27）

- **修复「提示已写入 A1，但文件里什么都没有」。**
  根因：从资源管理器 / 开始菜单打开的 Excel 通常**没有注册到 COM ROT**，
  旧代码就会悄悄再启动一个空白 Excel 往里面写（它的活动单元格永远是 A1）；
  这些隐藏实例还会残留并劫持后续所有写入。
- 现在改为**绑定到你正在使用的那个可见 Excel 窗口**：枚举 `XLMAIN` 窗口，
  通过 MSAA 取工作表窗口背后的原生对象（`OBJID_NATIVEOM`），优先当前前台
  窗口和有真实文件路径的工作簿。
- 只要有 Excel 窗口存在就**绝不再启动第二个 Excel**；ROT 实例只有在它的
  窗口确实可见时才被采用。
- 状态栏会显示已绑定的工作簿名（如 `已连接 · 销售明细.xlsx`），
  写入成功后显示 `✓ 已写入 — R2 · 销售明细.xlsx`，写到哪里一目了然。

### v1.2.1（2026-11-27）

- **默认颜色**：窗口启动时使用**深紫色**预设（`#5C2D91`），不再默认跟随
  Windows 强调色。
- 主题菜单新增首项**「深紫色（默认）」**，切到别的颜色后可一键切回默认。
- 「跟随 Windows 主题色」与自定义颜色功能与 v1.2.0 一致，仍可正常使用。

### v1.2.0（2026-11-27）

- **新增：标题栏「主题」按钮**。
  - **跟随 Windows 主题色**（默认）：从
    `HKCU\Software\Microsoft\Windows\CurrentVersion\Explorer\Accent`
    （`AccentColorMenu`）读取 Win10/11 强调色，窗口自动与系统主题一致。
  - **自定义颜色…**：打开取色器，整套配色由这一个颜色推导。
  - 其余颜色（卡片、输入框、公式预览框、描边、按钮、悬停、警告）全部
    **自动推导**。文字颜色按 WCAG AA 选择：白色在底色上达到 **4.5:1** 才用
    浅色文字，否则改用浅色卡片 + 深墨文字。
  - 选择会保存在 `config.json`（`"theme": "auto"` 或 `"#RRGGBB"`）。

### v1.1.2（2026-11-27）

- **界面配色**：窗口底色改为**深紫色**（`#5C2D91`），卡片与输入框使用更深一层的
  紫色（`#4E2578` / `#3A1A5C`），描边为浅薰衣草色，文字为近白色 —— 回到深色底主题，
  并按新色相重新调校。
- 依旧**全面无绿**（离屏渲染 + 逐像素扫描验证）。

### v1.1.1（2026-11-27）

- **界面配色**：窗口底色改为 Windows 11 自带的**「深橙黄色」**（`#F7630C`）；
  卡片、输入框、公式预览框与次要按钮边框统一改为暖调奶油底 + 深墨色文字，
  窗体描边使用浅奶油色 —— 在明亮暖色底上依然清晰可读。
- 依旧**全面无绿**（离屏渲染 + 逐像素扫描验证）。

### v1.1.0（2026-11-27）

- **界面配色**：整体底色改为 Windows 11 自带的**「鸢尾花色」**（`#8764B8`）；
  卡片、输入框与公式预览框使用更深一层的鸢尾紫，层次分明、文字清晰。
- **彻底去绿**：界面上所有绿色元素全部移除 —— 状态/按钮标签中的 `✅` emoji
  改为文字符号 `✓`（跟随主题文字颜色）。已用离屏渲染逐像素扫描验证：
  **绿色像素为 0**。
- `gui.py` 色板收敛为一组鸢尾花色阶（`_BG` / `_BG_CARD` / `_BG_DEEP` /
  `_BORDER` / `_ACCENT`），以后调色只需改这一处。

### v1.0.9（2026-11-27）

- **修复**：VLOOKUP 向导中的「选单元格」无法选取，且点击后程序卡死
  - **根因 1 — 模态框死锁**：按钮弹出了**模态 `QMessageBox`**，而主窗口是置顶无边框窗口。模态框的嵌套 Qt 事件循环阻塞了主窗口、挡在 Excel 前面导致无法点选；关闭对话框时又在嵌套循环尚未退栈时立刻发起 COM 读取 —— UI 线程与 Excel 互相死锁。
  - **根因 2 — 窗口消失**：窗口使用了 `Qt.Tool`，**不生成任务栏按钮**。任何 `showMinimized()`（取数模式或标题栏「—」）都会让程序隐藏且无法再调出。
  - **修复 —— 实时、非阻塞取数（无对话框、不最小化）**：
    1. 点击「选单元格」进入取数模式，用一个 `QTimer` 每 **500 毫秒**通过静默 COM 读取（`read_selection_address`，不切换 ScreenUpdating / EnableEvents，避免拖动选区时 Excel 闪烁）轮询 Excel 的选择区域。
    2. 只要你在 Excel 中点了另一个单元格（地址连续两次轮询一致 —— 因此拖动选择区域不会被中途截断），就自动填入地址。
    3. 按钮同时变为 **「✓ 读取选中单元格」** 作为手动兜底；约 30 秒仍未检测到新选择时，会提示你点击它。
    4. 取数流程中没有任何 `QMessageBox`，窗口也不会隐藏，因此不可能再死锁或消失。
  - **同时修复**：窗口标志去掉 `Qt.Tool`，现在有任务栏按钮，标题栏的最小化按钮不再是「有去无回」。

### v1.0.8（2026-11-26）

- **修复**：首页"CONCAT 拼接文本"卡片出现两个重复
  - **根因**：`concatenate.py` 叠了两个 `@register` 装饰器（CONCAT + CONCATENATE），旧版 `register()` 把两个都写进了 `_REGISTRY` dict。`all_formula_names()` 返回两个 key → GUI 渲染两张 CONCAT 卡片。
  - **修复**（最小 3 处改动）：
    1. `base.py` registry 拆成 `_REGISTRY`（仅 canonical 主名）+ `_ALIASES`（alias → canonical 映射）。新增 `_INSTANCE_TO_NAME` 反向表让 `register()` 检测到同一类被多装饰器命中时自动降级后续为别名。
    2. `get_formula(name)` 先查主名再查别名 —— 意图搜索里无论用户打 CONCAT 还是 CONCATENATE 都能搜到同一个公式实例。
    3. `concatenate.py` 调换装饰器顺序，让 **CONCAT**（Excel 2019+ 新版推荐名）成为首页展示的 canonical 卡片，CONCATENATE 存为别名。
  - **实测**：`all_formula_names()` 精确返回 5 项（无重复）；`get_formula("CONCAT") is get_formula("CONCATENATE")` → True。

### v1.0.7（2026-11-26）

- **修复**：点击"写入活动单元格"永远提示写入 A1，实际什么都没写进用户的 Excel
  - **真正根因**（逐步 COM trace 实锤）：
    * 用户从开始菜单启动的 Excel 窗口，**根本不注册在 COM Running Object Table 里** —— 等 20 秒也没用。只有 `win32com.client.Dispatch` 创建的 Excel 实例才会注册。所以 connect() Phase-1 重试 GetActiveObject × 15 必然全部失败 —— 用户的 Excel 是找不到的。
    * v1.0.6 随后 fallback 到 Dispatch **`Visible=False`**，静默创建了一个后台 Excel（这个注册在 ROT）。之后所有 GetActiveObject 调用永远返回这个 Dispatch 实例。每个 _rebind() → GetActiveObject 也拿到这个隐藏代理，它的 ActiveCell 永远是 A1。所以我们的公式一直在写一个不可见的 Excel；用户眼前的 Excel 永远是空的 —— 这就是为什么每次点击都提示 "A1"。
  - **修复**：
    1. **绝不 Dispatch Visible=False** —— 要 Dispatch 就 Visible=True，让用户看得见
    2. **connect() 三阶段确定性连接**：
       * Phase 1 —— GetActiveObject 重试最多 **15×1s**
       * Phase 2 —— 还找不到就 Dispatch Visible=True，标记 `_we_started_it=True`（粘性）
       * Phase 3 —— Dispatch 后再 GetActiveObject 一次（这次必然成功），换 proxy 但保持 `_we_started_it=True`
    3. **_rebind() 不再重置 `_we_started_it`** —— 粘性标记一次设定终身不变
  - **实测验证**：connect() 正确绑到用户 Excel（Visible=True, Caption='工作簿1 - Excel'），写入 CONCAT 公式到活动单元格，读回 Value/Formula 正确。co_uninit 不退出用户 Excel。

### v1.0.6（2026-11-26）

- **修复**：点击"写入活动单元格"后什么都没发生 —— 实际上写到了一个后台隐藏的 Excel 实例
  - **根因追踪（COM trace 实锤）**：当 `GetActiveObject` 失败时（Excel 刚启动后 COM ROT 注册有 1~3s 延迟 —— 进程活着但 GetActiveObject 拿不到），`connect()` 悄悄 fallback 到了 `Dispatch` —— 这会创建一个**全新的 Excel 实例**。proxy 就一直绑在这个不可见的实例上。所有后续写入都进了 Dispatch 实例，用户眼前的 Excel 永远空的。
  - **修复 —— 每个 COM 调用前强制 `_rebind()`**：`get_active_cell` / `set_formula` / `get_cell_error` / `set_value` 等**每次操作前**先调 `_rebind()`，里面强制跑 `win32com.client.GetActiveObject` 重新换 proxy。这样无论 connect 时是什么状态，**永远写到用户当前正在看的那个 Excel 窗口**。
  - **额外防护**：
    1. `connect()` 重试 `GetActiveObject` **6 次 × 1 秒**才放弃 Dispatch —— 给 COM 注册足够的时间
    2. Dispatch fallback 现在以 `Visible=False`（后台静默）启动，并且设 `_we_started_it=True` —— 这样我们只在退出时关闭**自己创建的**实例，用户的 Excel 保持打开
    3. `co_uninit()` 只在 `_we_started_it=True` 时才调 `Quit()` —— 绝对不退出用户自己开的 Excel
  - **实测验证**：真实 Excel 已打开的场景下写入活动单元格 A1，读回 `Value=2.0`，`Formula==1+1`。`_rebind()` 始终返回正确实例。

### v1.0.5（2026-11-26）

- **修复**：点击"写入活动单元格"后 **Excel 里什么都没发生**（公式根本没被写入）
  - **三层叠加根因**，通过逐步 trace COM 桥接层全部定位：
  - **1. Dispatch 启动的 Excel 没有工作簿** — `win32com.client.Dispatch("Excel.Application")` 只创建 Excel 进程，**不自动打开工作簿**，所以 `ActiveWorkbook` / `ActiveSheet` / `ActiveCell` 全部是 `None`，任何访问都会报 `NoneType has no attribute X`。修复：Dispatch 后立即调用 `Workbooks.Add()`；GetActiveObject 后也二次检查用户是否关掉了所有工作簿。
  - **2. `.Address(False, False)` 已过时** — 当前 Excel（365）的 dynamic-dispatch 代理里，`.Address` 是 **字符串属性**（直接返回 `"$A$1"`），不是可调用方法。`Address(False, False)` 会抛 `TypeError: 'str' object is not callable`。修复：新增 `_a1(range)` 辅助函数，用 `Row` + `Column` 自行拼接 A1 地址 —— 确定性、不依赖 COM 方法签名、Excel 跨版本稳定。
  - **3. `_XL_ERROR_CODES` 表完全错误** — 本 Excel 版本 `Range.Value` 返回的整数错误码跟手写表完全对不上。7 种错误码（#DIV/0! / #N/A / #NAME? / #NULL! / #NUM! / #REF! / #VALUE!）全部按实测 COM 输出重新映射，表现在能正确识别。
  - **试过但放弃的方案**：
    - QThread + `QMetaObject.invokeMethod` QueuedConnection —— QThread 的 STA COM 代理在 `CoInitialize` 二次调用后直接失效（COM apartment 跟 QThread 事件循环不兼容），还不如同步方案。
  - **最终交付**：`excel_bridge.py` 回归 **GUI 线程同步调用** —— 只需在 app 启动时 `co_init()` 一次，所有 COM 调用走 `_with_protection()`（关闭 DisplayAlerts/ScreenUpdating/EnableEvents 防护 Excel 后台阻塞），退出时 `co_uninit()` 一次。无 signal 链、无 `_pending_*` 状态机、无 QThread 管理。

### v1.0.4（2026-11-26）

- **修复**：点击"写入活动单元格"后整个程序卡死
  - **根因**：所有 Excel COM 调用（读活动单元格、写公式、读单元格错误、……）都在 **PySide6 GUI 主线程**上同步执行。COM 代理调用内部需要等待 Excel 主线程响应 —— 一旦 Excel 正在做后台重算、弹出 `DisplayAlerts` 对话框、或者 VBA 宏还没跑完，COM 调用就会阻塞 GUI 事件循环，整个窗口看起来像"死"了。
  - **修复**：彻底重写 `excel_bridge.py` 为 `ExcelBridgeThread(QThread)`：
    1. 所有 `win32com` COM 代理都在独立 QThread 里创建，并且**只在这个线程里使用**。`pythoncom.CoInitialize()` 也只在这个线程里初始化。GUI 线程不碰 COM —— 一条都不碰。
    2. GUI 发起 Excel 请求时通过 `QMetaObject.invokeMethod(..., QueuedConnection)` 投递到 worker 线程的 slot；结果通过 Qt `Signal` 回传。
    3. 每次 Excel 写入前自动关闭 `ScreenUpdating=False`、`EnableEvents=False`、`DisplayAlerts=False`，防止 Excel 后台工作阻塞调用。
  - **GUI 同步改造**：`_write_to_excel`、`_show_preview`、Wizard 的"从 Excel 选单元格"全部改成异步 signal 链路。没有任何 `bridge.xxx()` 返回 dict 后 GUI 立即同步使用的情况 —— 所有碰 Excel 的调用都走 `request_xxx()` + 对应的 slot。
  - **验证通过**：14/14 单元测试、0 ruff 警告、模块 import OK。

### v1.0.3（2026-11-26）

- 彻底消除双击 `run.bat` 时出现的 CMD **黑色控制台窗口**
  - **根因**：双击任何 `.bat` 文件，Windows 必然先拉起一个 CMD 控制台；bat 里用 `pythonw.exe` 只能隐藏 Python 自己的黑窗，CMD 的黑框还是会出现。
  - **修复**：启动器拆分成两份文件：
    1. `run.bat` —— 只负责探测 Python 路径，然后调 `start "" wscript run.vbs "python路径"` 并 **立即** `exit /b 0`。CMD 窗口在 1~2 帧内就会关闭。
    2. `run.vbs` —— 用 `WScript.Shell.Run pythonCmd, 0, False`。第二个参数 `0` = 隐藏窗口；这是 Windows 官方推荐的 GUI 无闪现启动方式。
  - **实测验证**：`pythonw.exe` 正常启动，无遗留 `cmd.exe` 进程，屏幕上看不到任何黑窗。
  - `run.vbs` 也可以独立双击作为备用入口（无参数时回退到 PATH 里的 `pythonw.exe`）。

### v1.0.2（2026-11-26）

- 修复 `run.bat` 在 Windows CMD 下报 "'M' 不是内部或外部命令"
  - **根因**：.bat 文件以 Unix LF 行尾写入，而 Windows CMD 只认 CRLF（`\r\n`）。
    多行 `if ( ... )` 块与 `REM` 注释被 CMD 当成乱码解析，`REM =====`
    最终退化成用户看到的 `M`。
  - **修复**：重写 `run.bat` 为纯单行 `if / goto` 分支（避免多行块），
    并强制以 **ASCII + CRLF**（无 BOM）格式落盘。校验结果：43 个 CR + 43 个 LF，
    每行结尾都是 `0D 0A`。
- 快速验证通过：run.bat 直接启动 `pythonw.exe`，控制台无任何报错。

### v1.0.1（2026-11-26）

- 新增 `run.bat` 一键启动脚本（自动检测 venv / pythonw 回退）
- 原 README 拆分为两份独立文件：`README.md`（英文版）+ `README_CN.md`（中文版）
- 每份 README 顶部新增语言切换链接与版本更迭直达锚点
- 版本号提升至 **1.0.1**（`mkr/__init__.py` + `pyproject.toml` —— GUI 标题自动跟随同步）

### v1.0.0（2026-11-26）— 首次 MVP 发布

- 实现 5 个核心公式：VLOOKUP、SUMIF、COUNTIF、IFERROR、CONCAT（兼容 CONCATENATE）
- 每个公式都包含意图关键词识别、2–5 步参数向导、自动绝对引用（`$`）、语法定义、使用技巧、分错误类型的诊断建议
- PySide6 悬浮外挂窗口：无边框、可拖动、置顶、仅使用蓝色调色板
- 三屏流程：首页 → 向导 → 预览
- COM 桥接层（`mkr/excel_bridge.py`）— connect / disconnect / is_connected / get_active_cell / set_formula / get_cell_error
- 中英文切换 + 会话持久化；语言、窗口位置、最近使用公式保存到 `config.json`（EXE 同目录便携模式，不可写降级到 `%APPDATA%`）
- 14 个单元测试覆盖意图识别与公式生成管道；ruff 代码风格检查强制执行
