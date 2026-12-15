# 学术 PPT 生成与编辑 · 计划格式

使用 edit 时填写 edit_source_id，提供 edits 数组。每项必须有 slide（实际放映页序，1 起）、operation、evidence_ids 和目标 shape_id 或 shape_name。备注不用形状 ID。建议写明 reason。先查 deck_inventories.json 的 charts 与 shapes。示例片段如下，具体数值和索引须来自本次材料。
```json
{"operation":"set_chart_value","slide":2,"shape_name":"Plot","series":0,"index":1,"cell":"Sheet1!B3","expected_value":3.1,"new_value":3.4,"evidence_ids":["new"]}
```
- series 和 index 从 0 起。cell 是内嵌表的目标格，外部新版数据的源格由 evidence 另行定位。仅改有工作簿引用的横向或纵向普通数值 val。新值必须在证据中。程序核对全部系列的缓存、类别、单元格，并阻止直接覆盖公式、共享部件或不明范围。不得忽略单位或图注。公式、复杂关联或需要改元数据时，保留原件并指出待处理项。
- set_text 和 set_notes 使用 expected_text 与 new_text。默认匹配完整文字，substring 为 true 时只改唯一子串。尽量把替换范围缩小到必要字符。跨多种富文本样式时重查格式。set_notes 适用于已有备注正文。set_cell 另提供从 0 起的 row 和 column 修改表格文字。
- move_shape 用 x、y，resize_shape 用 cx、cy，单位为 EMU，1 英寸等于 914400。仅处理有显式变换的对象，不要猜测继承占位符坐标。
- 对照 original.pptx、前后预览与 edit_audit.json。独立回读嵌入表、图表、备注。看 changed_parts 及非目标保持计数，再检查目标页内部的无关对象。未实际改变的操作不应重复执行。若是新稿用 generate，见通用图表说明。

### 修订定位与回滚

对图表编辑尽量同时填 category、expected_series 和 cell。提供 source_value_id 与 source_category_id 时，分别连接新版数据与同一行的组名，两个 ID 也写入 evidence_ids。表格横排改用 source_axis=column。图表支持单行和单列的普通范围。遇到数据联动，先找标题、图注、表格和备注里同一组旧值，只改授权范围，逐项列出理由。如果输入中已经有备注页而正文为空，set_notes 的 expected_text 用空串。缺少备注页时用 add_notes、expected_text 为空串、new_text 为新讲稿。跨段编辑要保留段数。

检查 page_diff.json 及 difference 图片。红色表示前后差异，边框为变化范围。自动缩放的坐标轴也可能引起大面积变化。重开图表检查真实数值，保留 original.pptx 用于回滚。无需改动的页或仅改备注的页发生可见变化时停止。容差为任一颜色通道差值大于 8。

## 执行约束与取证

将任务条件逐项抄入 brief 便于复核。按实际要求填写 slide_count、audience（与 audience.role 相同）、language、duration_seconds、require_template、required_files（相对输出路径列表）。可附上必须保留的内容和任务原文。要求不明确的项目留空并说明。输入目录中的所有文件会记录摘要，验证前再次检查。requirements.json 中未加入计划的资料需要逐一说明是否影响成品。原始计划存 author_plan.json，补全后的计划存 presentation_ir.json。返修从原始计划开始，避免重复搬运内容或锁死分配时间。

Word 正文和表格单元格文字可按 materials.json 的 paragraph 编号定位。Excel 按 sheet 和 cell，预览每表至多 1500 个单元格，公式仅读缓存。扫描页或图片引文设置 basis=visual，region 写成 [左,上,右,下] 四个 0 至 1 的小数，另写 PDF 物理页。此项需要视觉复核。无视觉工具时不可判定通过。表图中每个数字都要按类别与单位核对。若有可追踪原表，优先使用下方的 point_refs，表值无法确认时不要猜测。

## 通用字段

保留 seed 的 case_id、sources 与真实 sha256，必要时删去无关来源。增加 mode、title、output_stem（不带扩展名，默认 deck）、evidence 和 slides。已有稿只做局部编辑时使用 edits。生成时如有模板用 `"template":{"source_id":"S2"}`。只有题目许可默认设计时才用 allow_default_template=true。不得把实际案例改成 synthetic。

- 每条 evidence 包含 id、source_id、locator、quote、claim。quote 逐字来自材料，claim 是限定范围后的含义。locator 可用 PDF 的 page（物理页，1 起）、文本的 line_start 和 line_end、工作表的 sheet 和 cell、PPT 的 slide 和 shape_id 或 notes=true。截图或扫描页的可见标记可用 basis=visual、locator.region 和 PDF page，只记录实际能读到的标记，不伪造引语，必须人工或原生视觉复查。
- 每页指定唯一 id、role、title、layout、notes、evidence_ids。可加 key_message、bullets（字符串或带 text 和 evidence_ids 的对象）、citation、visuals 和 transition。母版从 0 起，默认 0。使用真实版式名。默认设计可用 Title Slide 和 Title and Content。讲稿需解释数据、条件、限制和过渡。以 slide_count 整数或 min/max 对象声明页数，确保与任务一致。任务规定的时长、语言和听众在最终审核时逐项对照。
- 选择最能改进理解的视觉证据。要对照数据时优先真实图表，展示原文结构时保留可信裁片。图表和表格必须带 evidence_ids，不能从示意图编造数值。缺值保留 null。普通图片用 kind=image、source_id。PDF 用 kind=pdf、source_id、page、crop。表格用 kind=table 和矩形 rows。图表用 kind=chart、type（column、bar、line 或 pie）、unit、categories、series。每个 series 有 name 和 values。例子如下，仅展示结构。

```json
{"kind":"chart","type":"column","categories":["A","B"],"series":[{"name":"Duration","values":[4,7],"point_refs":[{"category":"A","unit":"ms","evidence_id":"E1","anchor":"A 4 ms"},{"category":"B","unit":"ms","evidence_id":"E1","anchor":"B 7 ms"}]}],"unit":"ms","evidence_ids":["E1"],"caption":"Table 1"}
```

- body_idx、visuals[].idx 使用目标占位符编号。可用 body_box、visuals[].box、footer_box 覆盖位置，均为相对画布的 [左,上,宽,高]。必要时用 title_pt、body_pt、key_pt 调整字号，先精简次要文字。已有色彩语义用 point_colors 提供单系列的十六进制颜色（不带 #）。避免同一对象重复放置。缺资料用 uncertainty 数组，每项注明 detail 和 blocking。
- 保留原始 output_contract 的名称、类型和层级。额外字段可用 result_bindings 从生成结果映射，例如 `"result_bindings":{"pptx_path":"/artifact/presentation"}`。其他任务专属字段用 result_fields 给出有依据的实际值，不覆盖程序写入的状态和证据。输出按原契约收窄时，诊断另存 diagnostics.json。注意相对文件名和契约规定的绝对路径区别。需要额外文件时由 Agent 真实生成并在构建前放好。不要编造路径。
