# SUBMISSION — Academic PPT Generation & Versioned Editing Skill (`academic-ppt-generator-editor`)

## 1. 好任务（Problem & Motivation）

科研人员在组会汇报、开题/中期、学位答辩与项目评审中，高频需要将同一份论文或实验材料转化为结构清晰的学术幻灯片，并在导师/审稿意见下进行多轮局部编修（压缩页数、调整受众、替换图表、修订结论）。基础 Agent 在该任务上存在六类高频痛点：
- 将论文摘要或正文整段粘入文本框，缺乏页级叙事角色与信息取舍；
- 关键数值按印象取整或抄错，正文图号与插入图表/图注不一致；
- 混淆“可由原始数据表重绘的统计图”与“必须引用原图的实验/显微/机制图”，甚至凭空生成占位曲线；
- 覆盖目标模板的 Slide Master、配色、字体或页脚，或局部修改一页时顺手破坏母版及后续页面；
- 导出 PDF/PNG 后发生字体替换、文本越界或图片裁切且无人核验；
- 多轮修改后缺乏逐页 Diff、修改理由和可验证回退机制，说不清哪一版为最终交付稿。

## 2. 好作品（Skill Architecture, Usage & Applicability）

本作品交付一个独立、纯文本、零二进制的 Agent Skill（入口 [SKILL.md](SKILL.md)，脚本位于 `scripts/`，规范与模板位于 `references/`，合成示例位于 `examples/`），覆盖**论文/提纲建稿**、**数据绑定图表插入**、**手术级原地编修**、**逐页 Diff 与版本回退**以及**14 项导出渲染与数值保真审计**全闭环：
1. **模板与源文稿画像**（`env_and_input_probe.py`、`inspect_pptx_template.py`）：解析目标 `.pptx` 的 Slide Master、Layouts、占位符坐标、`a:clrScheme` 12 项主题色、`a:fontScheme` 字体及页脚安全区。
2. **证据抽取与图表边界治理**（`extract_paper_assets.py`、`render_data_chart.py`）：从 PDF/MD/CSV 抽取文本、标题、图注、结构化表格与 ≥200 DPI 原图裁切；明确区分“位图/实验原图仅等比引用”与“结构化 CSV/JSON 数据可确定性重绘为 300 DPI 图表（带 SHA256 `chart_provenance.json`）”。
3. **叙事角色建稿与数值保真校验**（`validate_deck_spec.py`、`build_deck.py`）：强制每页声明 `narrative_role`、主张（`claim`）、三段式非复读演讲备注及 `source_refs`；校验脚本自动交叉核对中英文图号与关键数值是否在源材料中可追溯，建稿原生复用模板 `TITLE`/`BODY`/`Two Content` 占位符，继承主题色、度量兼容字体、CJK `<a:ea>` 字体绑定、中英文界面本地化、WCAG 对比度与高亮行保底表格。
4. **手术级原地编辑、逐页 Diff、证据映射闭环与版本回退**（`edit_pptx.py`、`diff_and_rollback_pptx.py`）：支持 11 种保源编辑动作（`update_title`、`update_bullets`、`replace_text`、`update_notes`、`replace_image`、`add_image`、`update_table_cell`、`insert_slide`、`add_citation_strip`、`delete_slide`、`reorder_slides`），支持组合形状遍历、表格样式保留、Picture Placeholder 替换与 Mode B 自动输出 `slide_evidence_map.json`，自动留存编辑前快照与 `change_log.json`；`diff_and_rollback_pptx.py` 逐页比对改动并校验未编辑页与母版零漂移，支持一键按 SHA256 回退至任意历史版本。
5. **LibreOffice 渲染与 14 项合规审计**（`render_and_audit_pptx.py`、`build_result_json.py`）：导出 PDF 与逐页 PNG，自动核查母版继承、跨页一致性、WCAG 对比度、等比锁图、越界/重叠、备注去重、PPTX↔PDF 逐页文本/图片/嵌入字体一致性，并输出零字节校验与支持 `--extra-fields-json` 契约合并的 SHA256 `result.json`。

- **适用条件**：从科研论文/数据表+模板新建可编辑学术 PPT、对既有 `.pptx` 执行多轮受控局部编辑与受众改写、以及生成带逐页 Diff 与版本记录的可复核演示交付包。
- **能力边界**：不替代研究者开展文献综述、不重算底层统计检验、不对无原始数据表的位图做逆向数字化重绘（位图一律诚实记录并原图等比插入）。

## 3. 好效果（Verification & Comparative Evidence）

- **公平对照原则**：正式 3 案例 × 3 次重复的 Baseline Agent vs. Skill Agent 评分由 Harbor 评测平台统一运行生成，本提交不包含任何预制答案或编造基准分数。
- **确定性增益机制**：通过 `validate_deck_spec.py` 数值/图号溯源校验、`render_data_chart.py` 数据绑定绘图、`edit_pptx.py` + `diff_and_rollback_pptx.py` 局部编辑未改页不变性检验以及 14 项渲染审计，系统性消除整段粘贴、数字编造、改一页坏整册和导出塌版四类高频失效。
- **本地端到端验证**：`tests/run_self_test.py` 在临时沙箱动态合成自定义机构模板、CSV 实验数据表与原图，端到端实测 Mode A（论文+CSV 数据绑图+模板新建）、Mode B（多轮原地编辑含 `insert_slide` 与 `update_table_cell` + 逐页 Diff 核验未改页零漂移）、Mode C（版本回退校验 SHA256 完全复原）、数值幻觉负例拦截及 14 项审计全部 PASS。
