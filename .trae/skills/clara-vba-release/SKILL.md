---
name: clara-vba-release
description: ClaraEasyExcel 仓库 VBA 模板改动的端到端发布流程，改模板、跑 ruff 与 pytest、真实 Excel 验证、升版写双 README Changelog、robocopy 备份、提交推送、清理临时文件。用户要求修改该仓库的 VBA 宏模板或发布新版本时使用，不适用于其他仓库。
---

# ClaraEasyExcel VBA 模板发布流程

仅作用于本仓库 `C:\Users\Administrator\Desktop\GIT\ClaraEasyExcel`。当用户要求修改 VBA 宏模板、调整其运行逻辑，或为这些改动发布新版本时按本流程走。与本仓库无关的通用 VBA 编写、或纯文档改动不走完整发布流程。

## 仓库关键约定

- 模板注册在 `mkr/vba/templates.py`，用 `@register("Name")` 装饰，继承 `mkr/vba/base.py` 的 `VbaTemplate`。
- `VbaTemplate.needs_workbook` 默认 `True`；设为 `False` 表示「直接运行」走 `ExcelComBridge.run_vba_module_standalone`，无需已打开工作簿（如合并文件夹、拆分、导出 PDF 等会生成文件的模板）。
- 运行入口：`mkr/gui.py` 的 `_run_vba_direct`、`mkr/vba_gui.py`；standalone 在一个临时工作簿里插模块运行。
- 参数校验在模板的 `validate()`；VBA 静态检查在 `mkr/vba/validate.py`（`check_code` / `has_blocking_errors`）。
- Ruff 行宽 120，三引号内的物理行也计入行宽。
- 测试：`tests/test_vba_templates.py`（模板 build/validate/静态检查）、`tests/test_vba_gui.py`（GUI 流程，含 `FakeBridge` 需同步新增 bridge 方法）。

## 改动与测试

1. 先读相关代码定位模板及其对 `ThisWorkbook` / 已连接 Excel 的依赖。
2. 编辑模板；涉及新参数语义（默认值、从 Excel 自动预填等）时，在 `VbaArg` 上加 `role`，并在 `mkr/vba_gui.py` 的 `VbaSetupWidget` 里处理（参照 `_SHEET_ARG_KEYS` / `_AUTO_PICK_KEYS` 的预填与刷新机制）。
3. 更新或新增测试断言（模板层 + GUI 层）。
4. 必须跑通：`python -m ruff check mkr tests`，然后 `python -m pytest -q`，全绿才算通过。

## 真实 Excel 验证（必做，跑通后才能提交）

- 在 `%TEMP%` 写一次性脚本，**不要放进仓库**。用 `openpyxl` 构造带样式的源文件，用 `win32com.client.DispatchEx("Excel.Application")` 起一个受控 Excel 实例。
- 调 `mkr.excel_bridge.ExcelComBridge.run_vba_module_standalone` 走生产路径，用 `openpyxl` 读回输出校验内容与格式；源文件 MD5 必须不变。
- 验证「已打开工作簿」场景：把受控 `app` 赋给 `bridge._excel` 以隔离用户实例；给打开的工作簿加**未保存**的行，用来证明读取的是内存实时内容而非磁盘旧副本。
- 验证后务必清理：删除 `%TEMP%` 下的脚本与目录；只结束**自己启动**的 EXCEL 进程（用 `Id` / `StartTime` / `MainWindowTitle` 区分，绝不动用户已开的 Excel）。

## 升版与文档

- 版本号三处同步：`mkr/__init__.py` 的 `__version__`、`pyproject.toml` 的 `version`、两份 README 顶部徽章（第 5 行）。
- Changelog：`README_CN.md` 写 `### 最新 — vX.Y.Z（YYYY-MM-DD）`，`README.md` 写 `### Latest — vX.Y.Z (YYYY-MM-DD)`；把上一条「最新 / Latest」降级为普通版本号。更新测试数。
- 若模板参数或行为变了，同步两份 README 的功能表对应行与说明。

## 备份、提交、推送

- `robocopy` 备份到 `C:\Users\Administrator\Desktop\GIT\ClaraEasyExcel_backup\<ver>_<slug>\`，参数 `/E /XD ".git" "__pycache__" /XF "config.json"`（退出码 ≤7 视为成功）。
- `git add` 只加本次改动的具体文件，**绝不 `add config.json`**（它是本地配置，仓库中常处于已修改状态）。
- `commit` 后 `push`。网络失败就重试；仍失败要如实告知用户，本地 commit 已完成、待网络恢复再推。

## VBA 静态检查红线（来自 validate.py）

- 禁止 `MsgBox` / `InputBox` 等弹窗；生成文件用路径参数，留空时可用 `Application.GetOpenFilename`。
- `If` 条件不能跨行；`Do` / `For` / `With` / `Select` 必须配对。
- `On Error Resume Next` 之后必须出现 `On Error GoTo 0`。
- 成功和失败两条路径都要恢复 `ScreenUpdating` / `DisplayAlerts` / `EnableEvents`。
