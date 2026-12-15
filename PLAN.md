# 学术 PPT 模板与格式适配 · 计划格式

使用 adapt 或 generate。真实适配给 template.source_id。使用 starting_deck 指出实际原稿。逐页指定 master（从 0 起）、layout 名称、必要时补 layout_index。槽位依据占位符 idx。用 body_idx 放文字，visuals 的 idx 约束视觉对象所在区域。图片保留四边并居中等比缩放。空白标题位可添加编辑框。版式没有预期槽位时核对其他合适版式，不删掉任务要求。迁移页片段如下。
```json
{"id":"r","role":"result","layout":"Research Split","body_idx":1,"from_slide":{"source_id":"start","slide":2,"title_id":2,"body_ids":[3],"copy_notes":true},"visuals":[{"kind":"source_object","shape_id":4,"idx":2,"unit":"ms","evidence_ids":["measured"]}],"evidence_ids":["measured"]}
```
这里的 title_id、body_ids、shape_id 取自原稿形状 ID，idx 来自目标版式。copy_notes 会保留原稿备注正文并附上出处。普通图片、普通表格及矩形合并表头、常规单图层分类图表可迁移。图表按类别及系列重建，确认单位、图例、轴和数值。原图有裁切时需先判断是否允许恢复全图，再设置 restore_full_image。禁止把含义不明的隐藏部分公开。复杂组合、动画、公式和多轴图不能默认无损迁移。

材料明确允许省略时，用 from_slide.omit 将原对象 ID 字符串映射到理由。omit_pages 同样记录删页理由。检查 migration.json 中未映射对象及页，查看 template_report.json 的母版与版式部件路径，逐页检查主题、位置及标识。避免把缺图或占位符空白当作完成。

原稿有讲者备注时优先设 copy_notes=true。任务要求改写时在 from_slide.notes_reason 记录理由。

### 从母版到对象回读

先从 deck_inventories.json 选用真实母版与布局，优先核对封面、正文、双栏与收尾页。原有装饰和页脚由母版保留，避开它们放置引用。不要用覆盖整页的白色矩形遮挡模板。显式指定 visuals[].idx 后，图片、表格或图表将替换对应的空槽位，保存并重开校验编号。若不允许页脚新增文字，给 citation 空串并把定位留在 notes 与 page_evidence.json。

检查 fidelity.json 的母版、布局、主题、逐项内容与目标范围。图片比较嵌入字节，表格对比文字与合并跨度，普通分类图对比系列顺序、类别和数值。来源轴名称与目标单位不同需用 unit_note 说明，不在此自动换算。复杂主题可能出现序列化差异，先比对实际 XML 和逐页预览，避免以肉眼相似替代检查。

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
