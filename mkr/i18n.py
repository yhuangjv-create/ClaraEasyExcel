"""Bilingual dictionary (zh / en).

All UI strings live here so language switching is a one-line change.
Missing keys fall back to the zh value, then to the key itself.
"""

# Where a customer sends the machine code and the payment proof.  The VIP window
# turns this exact string into a click-to-copy link, so keep it out of the
# translations' hands: one literal, one source of truth.
SUPPORT_MAIL = "chrisod@126.com"

_TRANSLATIONS: dict[str, dict[str, str]] = {
    # ---------- GUI chrome ----------
    "app_title": {
        "zh": "ClaraEasyExcel",
        "en": "ClaraEasyExcel",
    },
    "btn_lang_zh": {"zh": "中文", "en": "中文"},
    "btn_lang_en": {"zh": "English", "en": "English"},
    "btn_min": {"zh": "—", "en": "—"},
    "btn_close": {"zh": "×", "en": "×"},
    "btn_theme": {"zh": "主题", "en": "Theme"},
    "theme_purple": {"zh": "深紫色（默认）", "en": "Deep purple (default)"},
    "theme_auto": {"zh": "跟随 Windows 主题色", "en": "Follow Windows accent"},
    "theme_custom": {"zh": "自定义颜色…", "en": "Custom colour…"},
    "theme_pick_title": {"zh": "选择主界面底色", "en": "Pick the window base colour"},
    "theme_applied": {"zh": "已应用主题色", "en": "Theme applied"},
    "diag_excel_busy": {
        "zh": "Excel 已打开但暂时连不上，请先点一下 Excel 的单元格再重试",
        "en": "Excel is open but unreachable — click a cell in Excel and retry",
    },
    "vba_config_import": {"zh": "导入配置文件", "en": "Import settings"},
    "vba_config_export": {"zh": "导出配置文件", "en": "Export settings"},
    "vba_config_import_title": {
        "zh": "选择要导入的配置文件",
        "en": "Choose a settings file",
    },
    "vba_config_export_title": {"zh": "保存配置文件", "en": "Save settings file"},
    "vba_config_bad_file": {
        "zh": "这个文件读不出来，或者不是本功能导出的配置，请换一个",
        "en": "This file cannot be read or was not exported by this feature",
    },
    "vba_config_loaded": {
        "zh": "已按配置文件填好各项",
        "en": "Settings loaded from the file",
    },
    "vba_config_saved": {"zh": "配置文件已保存", "en": "Settings saved"},

    # ---------- Home screen ----------
    "home_prompt": {
        "zh": "你想做什么？（例如：匹配、求和、统计个数、容错、拼接）",
        "en": "What do you want? (e.g. lookup, sum condition, count, error guard, concat)",
    },
    "home_placeholder": {
        "zh": "直接说需求：给A列求和 / A列大于100的个数",
        "en": "Just ask: sum column A / count column A above 100",
    },
    "home_all": {"zh": "全部公式", "en": "All formulas"},
    "home_recent": {"zh": "最近使用", "en": "Recent"},
    "recent_manage": {"zh": "管理", "en": "Manage"},
    "recent_hide": {"zh": "不显示最近使用", "en": "Don't show recent items"},
    "recent_hidden_tip": {"zh": "最近使用已隐藏", "en": "Recent items are hidden"},
    "recent_settings": {"zh": "最近使用设置", "en": "Recent items settings"},
    "recent_limit_label": {"zh": "显示条数（1–50）", "en": "Number of entries (1–50)"},
    "recent_clear": {"zh": "清除最近使用", "en": "Clear recent items"},
    "recent_remove": {"zh": "从最近使用中移除", "en": "Remove from recent"},
    "recent_limit_saved": {
        "zh": "最近使用显示条数已设为 {n}",
        "en": "Showing {n} recent items",
    },
    "search_results": {"zh": "搜索结果", "en": "Search results"},
    "search_no_match": {
        "zh": "没匹配到公式或宏，试试：合并 / 拆分 / 查找 / VLOOKUP / 求和",
        "en": "No match. Try: merge, split, find, VLOOKUP, sum",
    },

    # ---------- Formula card ----------
    "card_syntax": {"zh": "语法", "en": "Syntax"},
    "card_example": {"zh": "示例", "en": "Example"},
    "card_start": {"zh": "开始填写 →", "en": "Start →"},
    "card_tips": {"zh": "注意事项", "en": "Tips"},

    # ---------- Wizard ----------
    "wizard_step": {"zh": "第 {cur}/{tot} 步 · {title}", "en": "Step {cur}/{tot} · {title}"},
    "wizard_value": {"zh": "当前值", "en": "Value"},
    "wizard_pick_cell": {"zh": "🔗 选单元格", "en": "🔗 Pick cell"},
    "wizard_pick_range": {"zh": "🔗 框选区域", "en": "🔗 Pick range"},
    "wizard_fix_abs": {"zh": "🔒 自动加绝对引用 ($)", "en": "🔒 Auto absolute ($)"},
    "wizard_prev": {"zh": "上一步", "en": "Back"},
    "wizard_next": {"zh": "下一步 →", "en": "Next →"},
    "wizard_done": {"zh": "完成填写！预览如下：", "en": "Done! Preview below:"},
    "wizard_ok": {"zh": "✓ 公式状态：语法正确，无明显错误", "en": "✓ Status: syntax looks fine"},
    "wizard_write": {"zh": "写入活动单元格", "en": "Write to active cell"},
    "preview_write_to": {"zh": "写入 {addr}", "en": "Write to {addr}"},
    "wizard_copy": {"zh": "复制公式", "en": "Copy formula"},
    "wizard_cancel": {"zh": "取消", "en": "Cancel"},
    "wizard_goto_home": {"zh": "返回首页", "en": "Home"},
    # ---------- Errors / diagnostics ----------
    "diag_title": {"zh": "⚠️ 公式错误", "en": "⚠️ Formula error"},
    "diag_analysis": {"zh": "原因分析", "en": "Analysis"},
    "diag_solutions": {"zh": "可能的原因 & 修正方法", "en": "Possible causes & fixes"},
    "diag_fix_action": {"zh": "一键套用", "en": "Apply fix"},
    "diag_applied": {"zh": "✓ 已套用修复方案", "en": "✓ Fix applied"},
    "diag_precheck": {"zh": "💡 公式体检建议", "en": "💡 Pre-write hints"},
    "diag_section_pre": {"zh": "体检建议", "en": "Hint"},
    "diag_section_post": {"zh": "实际错误", "en": "Error"},
    "diag_precheck_prompt": {
        "zh": "公式有可优化处，点击下方「一键套用」应用推荐方案",
        "en": "Formula has room to improve — click Apply fix to adopt a recommendation",
    },
    "diag_fix_prompt": {
        "zh": "写入后发现错误，请选择一张方案卡片修复",
        "en": "Error after write — pick a fix card to correct it",
    },
    "diag_post_no_fix": {
        "zh": "写入后发现错误，但没找到可一键套用的修正方案，请手动调整参数",
        "en": "Error after write — no one-click fix available; adjust parameters manually",
    },
    "diag_info_only": {
        "zh": "💡 公式体检建议（仅供参考，无一键套用方案）",
        "en": "💡 Pre-write hints (for reference only — no one-click fix available)",
    },
    "preview_ready": {
        "zh": "公式已就绪 → 点击右下角「写入 {addr}」",
        "en": "Formula is ready → click Write to {addr} below",
    },
    "diag_more": {"zh": "了解更多", "en": "Learn more"},
    "diag_conn_ok": {"zh": "Excel 已连接", "en": "Excel connected"},
    "diag_conn_fail": {"zh": "Excel 未运行 — 请先打开 Excel 文件", "en": "Excel not running — please open Excel first"},

    # ---------- VBA ----------
    "mode_formula": {"zh": "公式", "en": "Formulas"},
    "mode_vba": {"zh": "VBA 自动化", "en": "VBA automation"},
    "vba_home_prompt": {
        "zh": "想用宏自动完成什么？（例如：合并、拆分、重命名、导出 PDF）",
        "en": "What should a macro automate? (e.g. merge, split, rename, export PDF)",
    },
    "vba_home_placeholder": {
        "zh": "搜索公式或宏模板",
        "en": "Search formulas or macros",
    },
    "vba_all": {"zh": "全部 VBA 模板", "en": "All VBA templates"},
    "vba_level_simple": {"zh": "简单", "en": "Simple"},
    "vba_level_intermediate": {"zh": "中级", "en": "Intermediate"},
    "vba_level_advanced": {"zh": "高级", "en": "Advanced"},
    "vba_setup_hint": {
        "zh": "填好参数后点「直接运行」，结果会显示在下方；跑错了可以点「撤销运行」。",
        "en": "Fill in the options and press “Run now” — the result shows below, "
        "and “Undo run” reverts it.",
    },
    "vba_current_sheet": {
        "zh": "当前工作表：{sheet}",
        "en": "Active sheet: {sheet}",
    },
    "vba_current_sheet_wb": {
        "zh": "当前工作表：{sheet}（工作簿：{workbook}）",
        "en": "Active sheet: {sheet} (workbook: {workbook})",
    },
    "vba_cancel": {"zh": "取消", "en": "Cancel"},
    "example_button": {"zh": "示例 ▾", "en": "Example ▾"},
    "example_preview": {"zh": "预览示例（直接打开）", "en": "Preview the example (open it)"},
    "example_download": {"zh": "下载示例（另存为）", "en": "Download the example (save as)"},
    "example_save_title": {"zh": "保存示例文件", "en": "Save example workbook"},
    "example_saved": {"zh": "示例已保存：{path}", "en": "Example saved: {path}"},
    "example_missing": {
        "zh": "示例文件缺失或无法打开，请重新安装本软件。",
        "en": "The example file is missing or cannot be opened; reinstall the app.",
    },
    "vba_back_edit": {"zh": "← 返回修改", "en": "← Edit"},
    "vba_home": {"zh": "首页", "en": "Home"},
    "vba_insert": {"zh": "插入到 Excel", "en": "Insert into Excel"},
    "vba_run": {"zh": "直接运行", "en": "Run now"},
    "vba_undo": {"zh": "撤销运行", "en": "Undo run"},
    "vba_copy": {"zh": "复制代码", "en": "Copy code"},
    "vba_module": {"zh": "模块名", "en": "Module"},
    "vba_code": {"zh": "生成的代码", "en": "Generated code"},
    "vba_tips": {"zh": "使用提示", "en": "Tips"},
    "vba_check_errors": {"zh": "阻止项", "en": "Blockers"},
    "vba_check_warnings": {"zh": "提示", "en": "Warnings"},
    "vba_checks_ok": {"zh": "✓ 静态检查通过", "en": "✓ Static checks passed"},
    "vba_status_ready": {
        "zh": "Excel 已连接，可插入模块",
        "en": "Excel connected — ready to insert",
    },
    "vba_status_none": {"zh": "Excel 未连接", "en": "Excel is not connected"},
    "vba_vbom_off": {
        "zh": "没能自动完成 Excel 的 VBA 信任设置（可能被公司策略锁定），"
              "暂时无法插入模块。",
        "en": "Excel's VBA trust setting could not be enabled automatically "
              "(likely locked by policy); insertion is unavailable.",
    },
    "vba_vbom_pending": {
        "zh": "VBA 信任设置已自动开启；点「直接运行」会重启一次 Excel 让它生效，"
              "不需要任何手动设置。",
        "en": "VBA trust was enabled automatically; Run now restarts Excel once "
              "to apply it — no manual setting needed.",
    },
    "vba_vbom_ready": {
        "zh": "已自动完成 Excel 的 VBA 信任设置。",
        "en": "Excel's VBA trust setting was enabled automatically.",
    },
    "vba_restart_needed": {
        "zh": "VBA 信任设置已自动开启，但需要重启一次 Excel 才能生效；"
              "请先保存或关闭未命名的工作簿，再点「直接运行」。",
        "en": "VBA trust is on now but needs one Excel restart; save or close "
              "untitled workbooks, then press Run now.",
    },
    "vba_trust_open": {"zh": "打开信任中心设置", "en": "Open Trust Center settings"},
    "vba_trust_recheck": {"zh": "重新检测", "en": "Recheck"},
    "vba_trust_steps": {
        "zh": "① 在弹出的「信任中心」窗口选择「宏设置」\n"
              "（若打开的是 Excel 选项，请先点「信任中心」→「信任中心设置…」）\n"
              "② 勾选「信任对 VBA 工程对象模型的访问」\n"
              "③ 点「确定」，回到本窗口点「重新检测」",
        "en": "① In the Trust Center window open Macro Settings\n"
              "(if Excel Options opened instead, choose Trust Center → Trust Center Settings…)\n"
              "② Tick “Trust access to the VBA project object model”\n"
              "③ Click OK, then press Recheck here",
    },
    "vba_trust_manual": {
        "zh": "如果窗口没有自动出现，请在 Excel 中点击：文件 → 选项 → 信任中心。",
        "en": "If no window appears, use File → Options → Trust Center in Excel.",
    },
    "vba_trust_opened": {
        "zh": "已尝试打开 Excel 的信任设置，请按上面 ①–③ 操作后点「重新检测」。",
        "en": "Excel's trust settings were opened — follow ①–③ above, then press Recheck.",
    },
    "vba_trust_failed": {
        "zh": "没能自动打开设置窗口，请手动操作：文件 → 选项 → 信任中心。",
        "en": "Could not open the settings window; use File → Options → Trust Center.",
    },
    "vba_ready": {
        "zh": "✓ 已准备好，现在可以插入模块了。",
        "en": "✓ Ready — you can insert the module now.",
    },
    "vba_trust_still_off": {
        "zh": "仍未检测到信任访问，请确认已勾选并点「确定」。",
        "en": "VBA trust is still off — tick the box and click OK.",
    },
    "vba_recheck_busy": {
        "zh": "Excel 正在忙（可能还开着信任设置窗口），请先关闭窗口再点「重新检测」。",
        "en": "Excel is busy (the Trust Center may still be open) — close it, then press Recheck.",
    },
    "vba_xlsm_required": {
        "zh": "当前工作簿不能保存宏，请先另存为 .xlsm。",
        "en": "This workbook cannot store macros — save it as .xlsm first.",
    },
    "vba_xlsm_autorun": {
        "zh": "当前是 .xlsx 工作簿：点「直接运行」会在当前文件里直接执行，"
              "结果保存回本文件，不会另存新文件。",
        "en": "This is an .xlsx workbook: Run now executes in the file itself and "
              "saves the result back into it — no separate copy is created.",
    },
    "vba_run_note_convert": {
        "zh": "在当前 .xlsx 里直接运行；结果写回本文件，不另存副本。",
        "en": "Runs in this .xlsx and saves the result back into it — no copy.",
    },
    "vba_run_unsaved": {
        "zh": "结果已写入当前工作簿，但没能自动保存；请在 Excel 里按 Ctrl+S。",
        "en": "The result is in this workbook but could not be saved automatically; "
              "press Ctrl+S in Excel.",
    },
    "vba_save_as": {"zh": "另存为 .xlsm", "en": "Save as .xlsm"},
    "vba_save_as_steps": {
        "zh": "① 在弹出的「另存为」窗口中，保存类型选「Excel 启用宏的工作簿 (*.xlsm)」\n"
              "② 文件名以 .xlsm 结尾，选好保存位置后点「保存」\n"
              "③ 回到本窗口点「重新检测」，即可插入模块",
        "en": "① In the Save As window, choose “Excel Macro-Enabled Workbook (*.xlsm)”\n"
              "② Keep the .xlsm extension, pick a folder, then click Save\n"
              "③ Return here and press Recheck to insert the module",
    },
    "vba_save_as_manual": {
        "zh": "如果窗口没有自动出现，请在 Excel 中点击：文件 → 另存为（类型选 .xlsm）。",
        "en": "If no window appears, use File → Save As in Excel and pick .xlsm.",
    },
    "vba_save_as_opened": {
        "zh": "已打开 Excel 的「另存为」窗口，请按上面 ①–③ 保存为 .xlsm 后点「重新检测」。",
        "en": "Excel's Save As window is open — follow ①–③, then press Recheck.",
    },
    "vba_save_as_failed": {
        "zh": "没能自动打开「另存为」窗口，请手动操作：文件 → 另存为（类型选 .xlsm）。",
        "en": "Could not open the Save As window; use File → Save As and pick .xlsm.",
    },
    "vba_saved_required": {
        "zh": "请先保存工作簿，再直接运行。",
        "en": "Save the workbook before running the macro.",
    },
    "vba_no_excel": {"zh": "请先打开 Excel 文件", "en": "Open an Excel workbook first"},
    "vba_blocked": {
        "zh": "静态检查未通过，已阻止插入。",
        "en": "Static checks failed; insertion is blocked.",
    },
    "vba_insert_confirm": {
        "zh": "将把模块 {module} 写入当前工作簿；同名模块会先导出备份。继续吗？",
        "en": "Module {module} will be written into the workbook; an existing module is backed up first. Continue?",
    },
    "vba_inserted": {"zh": "已插入模块", "en": "Module inserted"},
    "vba_replaced": {"zh": "已替换模块（旧版本已备份）", "en": "Module replaced (old version backed up)"},
    "vba_insert_failed": {"zh": "插入失败", "en": "Insertion failed"},
    "vba_run_confirm": {
        "zh": "将先保存当前工作簿并创建备份，然后直接在真实工作簿中写入并运行 {module}。"
              "如果结果不符合预期，可点「撤销运行」恢复。继续吗？",
        "en": "The workbook will be saved and backed up, then {module} will be inserted "
              "and run in the live workbook. If the result is wrong, press Undo run. Continue?",
    },
    "vba_run_running": {
        "zh": "正在当前工作簿中运行，请稍候…",
        "en": "Running in the live workbook, please wait…",
    },
    "vba_run_ok": {
        "zh": "运行完成（用时 {sec} 秒）；如结果不对，请点「撤销运行」。",
        "en": "Run finished ({sec}s); press Undo run if the result is wrong.",
    },
    "vba_run_failed": {"zh": "运行失败", "en": "Run failed"},
    "vba_run_note": {
        "zh": "直接在当前工作簿运行；运行前自动保存并备份，可撤销。",
        "en": "Runs in the live workbook; it is saved and backed up first and can be undone.",
    },
    "vba_status_standalone": {
        "zh": "无需打开工作簿：点「直接运行」会按你填写的设置直接生成文件。",
        "en": "No workbook needed — Run now creates the files with the settings you chose.",
    },
    "vba_run_note_standalone": {
        "zh": "无需打开工作簿；直接运行会按设置生成文件，不改动你已打开的文件。",
        "en": "No workbook needed; it creates files from your settings and leaves open files untouched.",
    },
    "vba_run_confirm_standalone": {
        "zh": "将运行 {module}：按设置直接生成文件，不会改动你已打开的工作簿。继续吗？",
        "en": "Run {module} now? Files are created from your settings; open workbooks stay untouched.",
    },
    "vba_run_running_standalone": {
        "zh": "正在生成文件，请稍候（文件较多时需要一点时间）…",
        "en": "Creating files, please wait (more files take a little longer)…",
    },
    "vba_run_ok_standalone": {
        "zh": "运行完成（用时 {sec} 秒）；文件已按设置生成。",
        "en": "Done ({sec}s) — the files were created from your settings.",
    },
    "vba_excel_busy": {
        "zh": "Excel 当前无响应（可能有对话框没关），请先处理后重试。",
        "en": "Excel is not responding (a dialog may be open) — close it and try again.",
    },
    "vba_undo_confirm": {
        "zh": "将关闭当前工作簿并恢复运行前的备份，运行后未保存的修改会丢失。继续吗？",
        "en": "The workbook will be closed and restored from the pre-run backup; "
              "unsaved changes made after the run will be lost. Continue?",
    },
    "vba_undo_ok": {
        "zh": "已撤销，工作簿已恢复到运行前状态。",
        "en": "Undone — the workbook is back to its pre-run state.",
    },
    "vba_undo_reopen": {
        "zh": "已恢复文件，请重新打开工作簿。",
        "en": "File restored — please reopen the workbook.",
    },
    "vba_undo_failed": {"zh": "撤销失败", "en": "Undo failed"},

    # ---------- Generic ----------
    "ok": {"zh": "好的", "en": "OK"},
    "copied": {"zh": "已复制到剪贴板 ✓", "en": "Copied to clipboard ✓"},
    "written": {"zh": "已写入并计算 ✓", "en": "Written and calculated ✓"},
    # ---------- v2.0.0 smart command ----------
    "smart_written": {
        "zh": "智能写入 {cell}：={formula}（Ctrl+Z 可撤销）",
        "en": "Smart write {cell}: ={formula} (Ctrl+Z undoes it)",
    },
    "smart_note": {
        "zh": "✓ 已写入 {cell}：={formula}",
        "en": "✓ Written to {cell}: ={formula}",
    },
    "smart_failed": {
        "zh": "智能写入失败：{err}",
        "en": "Smart write failed: {err}",
    },
    "written_format_fixed": {
        "zh": "目标已从文本转为常规，公式已写入并计算 ✓",
        "en": "Target changed from Text to General; formula written and calculated ✓",
    },
    "pick_mode_active": {
        "zh": "已进入取数模式（窗口已最小化）：可以先切换工作表，再点击或框选目标区域。"
              "按住左键拖动时不会误确认，松开左键后自动填入并把窗口弹回，无需回来点确认。",
        "en": "Pick mode on (window minimised): switch worksheets first if you need "
              "to, then click or drag-select the target. Nothing is captured while "
              "the mouse is held down — release it and the address fills in and the "
              "window pops back, no confirm click needed.",
    },
    "pick_no_change": {
        "zh": "未检测到新的选择，窗口已弹回。若要使用当前选中的单元格，可点「读取选中单元格」。",
        "en": "No new selection detected — the window is back. To use the currently "
              "selected cell, click “Read selected cell”.",
    },
    "pick_read_now": {"zh": "✓ 读取选中单元格", "en": "✓ Read selected cell"},
    "confirm": {"zh": "确认", "en": "Confirm"},
    "cancel": {"zh": "取消", "en": "Cancel"},

    # ---------- Formula names / hints ----------
    "fml_vlookup": {"zh": "VLOOKUP 条件查找", "en": "VLOOKUP — Lookup by condition"},
    "fml_vlookup_desc": {
        "zh": "在查找表第一列中搜一个值，返回同一行指定列的内容。",
        "en": "Searches for a value in the first column of a table and returns a value from a specified column.",
    },
    "fml_sumif": {"zh": "SUMIF 条件求和", "en": "SUMIF — Sum by condition"},
    "fml_sumif_desc": {
        "zh": "对满足指定条件的单元格求和。",
        "en": "Sums cells that meet a single criterion.",
    },
    "fml_countif": {"zh": "COUNTIF 条件计数", "en": "COUNTIF — Count by condition"},
    "fml_countif_desc": {
        "zh": "统计满足指定条件的单元格个数。",
        "en": "Counts cells that meet a single criterion.",
    },
    "fml_iferror": {"zh": "IFERROR 错误容错", "en": "IFERROR — Error guard"},
    "fml_iferror_desc": {
        "zh": "公式报错时（如 #N/A）返回你指定的内容，让表格更干净。",
        "en": "Returns a value you specify when the wrapped formula errors (#N/A, #DIV/0, etc.).",
    },
    "fml_concat": {"zh": "CONCAT 拼接文本", "en": "CONCAT — Concatenate text"},
    "fml_concat_desc": {
        "zh": "把多个文本或单元格内容拼成一个字符串。",
        "en": "Joins multiple text items / cell values into one string.",
    },

    # ---------- VIP licence ----------
    "vip_title": {"zh": "ClaraEasyExcel · 终身 VIP", "en": "ClaraEasyExcel · Lifetime VIP"},
    "vip_price": {
        "zh": "9.9 元买断本机：一次付费，终身使用，后续升级免费，不再收费。",
        "en": "¥9.9 per PC: pay once, use forever, free upgrades — no further charges.",
    },
    "vip_status_trial": {
        "zh": "试用中：本机还可免费生成 / 运行 {n} 次",
        "en": "Trial: {n} free runs (generate or run) left on this PC",
    },
    "vip_locked": {
        "zh": "免费试用次数已用完：功能已锁定，激活 VIP 后继续使用",
        "en": "Free trials used up — features are locked; activate VIP to continue",
    },
    "vip_status_expired": {
        "zh": "免费试用已结束，扫码激活后可以继续使用",
        "en": "The free trial is over — activate to keep using this PC",
    },
    "vip_status_vip": {
        "zh": "本机已是终身 VIP 会员，感谢支持！",
        "en": "This PC is a lifetime VIP — thank you!",
    },
    "vip_status_tampered": {
        "zh": "本机试用记录校验失败（可能重装过系统或被修改），请扫码获取激活码",
        "en": "The trial record on this PC does not verify (reinstalled or edited) — "
              "scan to get an activation code",
    },
    "vip_machine_label": {"zh": "本机机器码", "en": "Machine code"},
    "vip_copy": {"zh": "复制", "en": "Copy"},
    "vip_copied": {"zh": "已复制 ✓", "en": "Copied ✓"},
    "vip_qr_wechat": {"zh": "微信支付 · 9.9 元", "en": "WeChat Pay · ¥9.9"},
    "vip_qr_alipay": {"zh": "支付宝 · 9.9 元", "en": "Alipay · ¥9.9"},
    "vip_qr_missing": {"zh": "收款码图片缺失", "en": "Payment QR image missing"},
    "vip_steps": {
        "zh": "① 用微信或支付宝扫码支付 9.9 元\n"
              "② 把上面的机器码及付款截图或者付款时间发给" + SUPPORT_MAIL + "\n"
              "③ 作者核对后，回复用户邮箱，本机激活码\n"
              "④ 把激活码粘贴到下面，或点「导入文件」选作者发来的 .lic 文件，"
              "再点「激活 VIP」即成为终身会员",
        "en": "① Scan with WeChat or Alipay and pay ¥9.9\n"
              "② Send the machine code above plus a screenshot of the payment "
              "(or just the payment time) to " + SUPPORT_MAIL + "\n"
              "③ The author checks it and replies to your email with this PC's activation code\n"
              "④ Paste it below, or click “Import file” and pick the .lic file, "
              "then click “Activate VIP”",
    },
    "vip_mail_tip": {
        "zh": "点击邮箱地址即可复制，再粘贴到你的邮箱里发送",
        "en": "Click the address to copy it, then paste it into your mailbox",
    },
    "vip_code_placeholder": {
        "zh": "在这里粘贴激活码（Ctrl+V），或点「导入文件」",
        "en": "Paste the code here (Ctrl+V), or click Import file",
    },
    "vip_import": {"zh": "导入文件", "en": "Import file"},
    "vip_import_title": {"zh": "选择作者发来的授权文件", "en": "Choose the licence file from the author"},
    "vip_import_bad": {
        "zh": "这个文件里没有找到激活码，请让作者重新发送",
        "en": "No activation code in that file — please ask the author to resend it",
    },
    "vip_activate": {"zh": "激活 VIP", "en": "Activate VIP"},
    "vip_later": {"zh": "稍后再说", "en": "Later"},
    "vip_quit": {"zh": "退出", "en": "Quit"},
    "vip_close": {"zh": "关闭", "en": "Close"},
    "vip_ok_title": {"zh": "激活成功", "en": "Activated"},
    "vip_ok": {
        "zh": "本机已永久激活为终身 VIP：后续版本免费升级，不再收费。",
        "en": "This PC is now a lifetime VIP — free upgrades, no further charges.",
    },
    "vip_bad_title": {"zh": "激活失败", "en": "Activation failed"},
    "vip_bad": {
        "zh": "激活码不正确，或者不是这台电脑的激活码。请核对后重试。",
        "en": "That code is wrong, or it belongs to another PC. Please check and retry.",
    },
    "vip_btn": {"zh": "VIP", "en": "VIP"},
    "vip_btn_tip": {"zh": "激活 / 查看 VIP 会员", "en": "Activate / view VIP membership"},
    # ---------- settings & self-update ----------
    "btn_settings": {"zh": "设置", "en": "Settings"},
    "btn_settings_tip": {"zh": "设置（自动更新）", "en": "Settings (auto-update)"},
    "settings_title": {"zh": "设置", "en": "Settings"},
    "settings_auto_update": {"zh": "自动检查更新", "en": "Check for updates automatically"},
    "settings_auto_update_tip": {
        "zh": "启动时只读取公开的版本号，不上传任何信息；发现新版本可一键升级，升级后仍是 VIP。",
        "en": "On start-up the app only reads the public version number — nothing is uploaded. "
        "New versions install in one click and keep your VIP status.",
    },
    "settings_dev_build": {
        "zh": "当前是源码运行模式，自动更新只在安装版里可用。",
        "en": "Auto-update is only available in the installed build, not when running from source.",
    },
    "settings_version": {"zh": "当前版本 {ver}", "en": "Current version {ver}"},
    "settings_check_now": {"zh": "立即检查", "en": "Check now"},
    "settings_checking": {"zh": "正在检查…", "en": "Checking…"},
    "settings_up_to_date": {"zh": "已是最新版本（{ver}）", "en": "You are up to date ({ver})"},
    "settings_check_failed": {
        "zh": "检查更新失败：{err}（可稍后再试）",
        "en": "Update check failed: {err} (try again later)",
    },
    "update_title": {"zh": "发现新版本 {ver}", "en": "Version {ver} is available"},
    "update_current": {"zh": "当前 {cur} · 安装包 {size}", "en": "Current {cur} · installer {size}"},
    "update_notes_label": {"zh": "更新内容", "en": "What's new"},
    "update_no_notes": {"zh": "（此次发布没有填写说明）", "en": "(no release notes)"},
    "update_now": {"zh": "立即更新", "en": "Update now"},
    "update_later": {"zh": "稍后", "en": "Later"},
    "update_open_page": {"zh": "打开发布页", "en": "Open download page"},
    "update_open_baidu": {"zh": "百度网盘下载", "en": "Baidu Netdisk"},
    "update_downloading": {"zh": "正在下载 {done} {total}", "en": "Downloading {done} {total}"},
    "update_ready": {
        "zh": "下载完成，安装包已保存到：\n{path}\n\n正在自动安装：本窗口会关闭，"
        "安装期间可能弹出权限确认（请点「是」），装好以后新版本会自动打开。",
        "en": "Download finished. The installer is saved at:\n{path}\n\n"
        "Installing now: this window closes, a permission prompt may appear (choose Yes), "
        "and the new version reopens by itself once setup is done.",
    },
    "update_install_manual": {
        "zh": "安装包已下载，但无法自动启动安装程序（可能被杀毒软件或系统策略拦截）。\n\n"
        "安装包位置：\n{path}\n\n已经为你打开该文件夹，双击安装包即可手动升级。",
        "en": "The installer was downloaded but could not be started automatically "
        "(antivirus or a system policy may be blocking it).\n\n"
        "It is saved at:\n{path}\n\nThe folder has been opened — double-click the "
        "installer to upgrade by hand.",
    },
    "update_failed": {"zh": "更新失败：{err}", "en": "Update failed: {err}"},
    "update_cert_failed": {
        "zh": "连不上更新服务器：证书校验失败。请先校准电脑时间（设置 → 时间和语言 → 自动设置时间），"
        "或关闭 GitHub 加速器、杀毒软件的 HTTPS 扫描后重试。（详情：{err}）",
        "en": "Cannot reach the update server: its certificate could not be verified. "
        "Check the PC clock (Settings → Time & language → set time automatically), or turn off any "
        "GitHub accelerator / antivirus HTTPS scanning and retry. (details: {err})",
    },
    # Shown whenever an update cannot be fetched: most customers need no GitHub
    # access at all, because the same installer sits on Baidu Netdisk.
    "update_manual_links": {
        "zh": "也可以手动下载安装包覆盖升级：\n百度网盘：{baidu}（提取码 {pwd}）\nGitHub：{gh}",
        "en": "You can also install the new version by hand:\n"
        "Baidu Netdisk: {baidu} (code {pwd})\nGitHub: {gh}",
    },
    "update_no_checksum": {
        "zh": "这次发布没有提供 SHA256 校验值，为保证安全已停止自动安装。请到发布页手动下载。",
        "en": "This release has no SHA256 checksum, so auto-install is disabled for safety. "
        "Please download it from the release page.",
    },
}


def tr(key: str, lang: str = "zh", **fmt) -> str:
    """Return translated string for `key` in `lang`. Falls back to zh then to the key."""
    entry = _TRANSLATIONS.get(key)
    if entry is None:
        return key.format(**fmt)
    text = entry.get(lang) or entry.get("zh") or key
    return text.format(**fmt)
