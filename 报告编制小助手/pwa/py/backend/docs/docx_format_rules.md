# docx_format_rules.md — DOCX 合成格式规则库（docx_gen.py）

**作用**：沉淀 `template_to_docx`（模板基底合成）的格式规范与坑位规避规则，作为网页端一键生成 docx 的**格式基线**。任何开发者修改 `backend/generator/docx_gen.py` 时，必须遵守本库规则；新增格式处理逻辑应先对照本库，避免重复踩坑。
**配套**：`docx_gen.py`（实现）、`generate_rules.md`（内容契约：占位→字段映射）、通用模板（格式基准）、`_tmp/fmt_compare/parse_docx.py`（docx 结构解析校验工具）。
**核心原则**：**run 级格式最小化——能继承样式就不写 run 级属性；编号唯一化——自动编号与文本编号二选一，绝不双写。**

---

## 一、规则总览

| 规则编号 | 名称 | 类别 | 严重度 |
|---|---|---|---|
| FR-加粗-1 | run 级 bold 仅 True 时写 | 样式继承 | 高（曾致标题全部丢失加粗） |
| FR-字体-1 | 表格单元格不写西文字体 | 样式继承 | 中 |
| FR-字体-2 | 正文/标题 run 不写西文字体 | 样式继承 | 中 |
| FR-编号-1 | 自动编号与文本编号二选一 | 编号 | 高（曾致双重编号） |
| FR-编号-2 | 标题去「（一）（二）」前缀 | 编号 | 高 |
| FR-编号-3 | 表格标题去「表X.Y-Z」前缀 | 编号 | 高 |
| FR-编号-4 | 图片标题去「图X.Y-Z」前缀 | 编号 | 高 |
| FR-编号-5 | 「内容（一）」每章独立 numId 重置 | 编号 | 高（跨章编号不重置会连续增长） |
| FR-缩进-1 | 首行缩进用 firstLineChars 字符计 | 排版 | 中 |
| FR-缩进-2 | 正文段落 2 字符首行缩进 | 排版 | 低 |
| FR-表格-1 | 表格套用 Table Grid（af1）样式 | 表格 | 中 |
| FR-表格-2 | 大表一次性构建 XML 树再挂载 | 稳定性 | 高（lxml C 层崩溃） |
| FR-表格-3 | 表格必须插入 body 级 sectPr 之前 | 结构 | 高（曾致 59 个表格全部不显示） |
| FR-表格-4 | 表格宽度随窗口自适应 + 全边框 + 列宽内容自适应 | 表格 | 中（栋哥确认的表格样式基线） |
| FR-分节-1 | 每章独立节（NEW_PAGE 分节符） | 结构 | 低 |

---

## 二、规则明细（含示例与检查方式）

### FR-加粗-1：run 级 bold 仅 True 时写

- **规则**：向段落 add_run 后，**只有显式需要加粗（bold=True）时才写 `run.font.bold = True`**；不写 `False`，让样式继承。
- **坑位**：`run.font.bold = False` 会写入 `<w:b w:val="0"/>`，**覆盖** Heading 1~4 样式自身的 `<w:b/>`（加粗），导致章/节/条标题全部变非加粗。同理 italic。
- **示例**：
  ```python
  # ✅ 正确：默认不传 bold → run 无 w:b → 继承样式加粗（标题）
  def add_para(text, style_name=None, bold=False, italic=False, ...):
      run = p.add_run(text)
      if bold is True:
          run.font.bold = True
      if italic is True:
          run.font.italic = True
  # ❌ 错误：run.font.bold = bold（bold=False 时写 w:b w:val=0 覆盖样式）
  ```
- **适用场景**：所有新建段落（标题/正文/引用/表格标题）。
- **检查方式**：解包后查 Heading 1 段落 run rPr 应**不含** `<w:b w:val="0"/>`。

### FR-字体-1 / FR-字体-2：不写 run 级西文字体

- **规则**：新建 run 时**不要**设置 `run.font.name = "Times New Roman"` 或 `rFonts ascii/hAnsi`。模板 `Normal` 样式 `rFonts ascii/hAnsi/cs="宋体"`，中西文同体；run 级强写 Times New Roman 会让西文/数字（如 "K0+000"、"27.270"）变体，破坏模板中西文同体约定。字体完全继承样式。
- **示例**：
  ```python
  # ✅ 正确：只显式控制字号/加粗，字体继承
  run.font.size = Pt(size)
  # ❌ 错误：
  run.font.name = "Times New Roman"
  run._element.rPr.rFonts.set(qn("w:eastAsia"), "宋体")
  ```
- **适用场景**：正文段、标题段、表格单元格（FR-字体-1 专指表格单元格 `_tpl_set_cell_text`；FR-字体-2 指 `add_para` 正文/标题）。
- **检查方式**：正文/标题/单元格 run rPr 不含 `ascii="Times New Roman"`；封面等模板保留段落的 Times New Roman 是模板原有设计，不在此列。

### FR-编号-1：自动编号与文本编号二选一

- **规则**：模板各标题/图表标题样式自带自动编号（numbering.xml），**md 文本中的显式编号必须剥离，不得与自动编号双写**（否则渲染为"表2.1-1 表2.1-2 推荐线…"双重编号）。
- **适用场景**：所有套用带 numPr 样式的段落。
- **检查方式**：表格标题/图片标题/内容（一）段落文本首部无编号串。

### FR-编号-2：标题去「（一）（二）」前缀

- **规则**：heading 解析时剥离 md 文本开头的 `（一）（二）…`（中文数字）前缀，并**用 content 标志记录**（剥离后无法再用 `startswith("（")` 判断样式归属）。
- **示例**：
  ```python
  content = bool(re.match(r"^（[一二三四五六七八九十]+）", text))
  text = re.sub(r"^（[一二三四五六七八九十]+）\s*", "", text)
  blocks.append(("heading", (level, text, content)))
  ```
- **适用场景**：`_tpl_parse_md` heading 分支；重建时 `content=True` → 套「内容（一）」样式 + num_id。
- **检查方式**：「内容（一）」段落文本无"（一）"前缀，样式为 a，段落级 numPr numId 有效。

### FR-编号-3 / FR-编号-4：表格/图片标题去「表X.Y-Z」「图X.Y-Z」前缀

- **规则**：`table_title` / `image_title` 分支剥离文本开头的 `表\d+(\.\d+)*-\d+` / `图\d+(\.\d+)*-\d+` 前缀（如"表2.1-2 "、"图2.1-1 "），编号由「表格标题」（a1）/「图片标题」（a0）样式的自动编号（numId=1 lvl5/lvl4）生成。
- **示例**：
  ```python
  inner = re.sub(r"^表\d+(\.\d+)*-\d+\s*", "", inner)   # 表格标题
  inner = re.sub(r"^图\d+(\.\d+)*-\d+\s*", "", inner)   # 图片标题
  ```
- **适用场景**：`_tpl_parse_md` 表格/图片标题分支。
- **注意**：自动编号的**序号值由 Word 按文档上下文计算**（如"表2.1-1"），可能与 md/golden 显式编号（如"表2.1-2"）存在差异——这是"文本编号→自动编号"方案的固有特性，属预期；如需编号值完全等于 md，应改走"保留文本编号 + 段落级 numId=0 关闭自动编号"（见 FR-编号-1 两方案）。
- **检查方式**：a1/a0 段落文本首部无"表/图+数字"串。

### FR-编号-5：「内容（一）」每章独立 numId 重置

- **规则**：样式 a（内容（一））的 numPr numId=2 是**单级连续列表**，全文档共用会导致"（一）（二）…"跨章不重置（第1章（一）（二）（三）→ 第5章直接（四）（五）…）。模板通过多个 numId 指向同一 abstractNum（abstract 11）实现每章重计。合成器须在**每章标题处创建新 numId**（numbering.xml 追加 `w:num` → abstractNumId=11），章内内容（一）段落显式 `numPr numId=新id`。
- **示例**：
  ```python
  def _new_num_id(doc_, abstract_id):
      numbering = doc_.part.numbering_part.element
      new_id = max(int(n.get(qn("w:numId")) or 0) for n in numbering.findall(qn("w:num"))) + 1
      num = OxmlElement("w:num"); num.set(qn("w:numId"), str(new_id))
      an = OxmlElement("w:abstractNumId"); an.set(qn("w:val"), str(abstract_id))
      num.append(an); numbering.append(num)
      return new_id
  ```
- **适用场景**：重建循环，章标题（Heading 1）出现时换新 numId。
- **检查方式**：全文档「内容（一）」段落 numId 有多个不同值（每章一个）；同一章内相同。
- **注意**：段落级 numPr 插入 pPr 的位置须符合 schema 顺序（pStyle → … → numPr → spacing → …）。

### FR-缩进-1：首行缩进用 firstLineChars 字符计

- **规则**：写首行缩进时同时写 `w:ind firstLineChars`（100=1字符，200=2字符）与备用值 `firstLine`（twips，2字符×12pt=480）。Word 优先按 firstLineChars 随字号换算；固定 Pt 值会随字号缩放产生偏差。
- **示例**：
  ```python
  ind.set(qn("w:firstLineChars"), "200")
  ind.set(qn("w:firstLine"), "480")   # 备用：2字符×12pt×20
  ```
- **适用场景**：正文段落首行缩进。
- **检查方式**：正文段 `ind firstLineChars="200"` 且 `firstLine="480"`（非 48000）。

### FR-缩进-2：正文段落 2 字符首行缩进

- **规则**：正文（Normal 样式）统一 2 字符首行缩进，对齐模板 `firstLineChars=200 firstLine=482`（历史实现 `Pt(21)`=1.75 字符偏小，已废弃）。
- **适用场景**：`add_para(t, style_name="Normal", first_line_chars=200, font_size=12)`。
- **检查方式**：见 FR-缩进-1。

### FR-表格-1：表格套用 Table Grid（af1）样式

- **规则**：`<w:tbl>` 的 tblPr 写 `tblStyle=af1`（Table Grid，模板 styles.xml 自带全边框 single sz=4），并保留内联 `tblBorders`（兼容非 Word 渲染器）。不要只靠内联边框（会丢失 tblStyle 机制）。
- **示例**：
  ```python
  ts = OxmlElement("w:tblStyle"); ts.set(qn("w:val"), "af1")
  tblPr.append(ts)
  ```
- **适用场景**：`add_table` 全部数据表。
- **检查方式**：59 个表格 tblPr 均含 `tblStyle af1`。

### FR-表格-2：大表一次性构建 XML 树再挂载

- **规则**：**大表（>100 行）不要经 python-docx 的 `add_table(rows=N)` 或逐行 `add_row()` 挂树**——本机 lxml 下会偶发 C 层崩溃（无 traceback 静默退出，进程直接消失）。先在 Python 堆内完整构建 `<w:tbl>` 元素树（含全部 tr/tc/p/r），最后**一次性 `body.append(tbl)`**。
- **示例**：`add_table` 当前实现（`_make_cell` 构建单元格段落 XML，`OxmlElement` 逐层组装，最后 `doc.element.body.append(tbl)`）。
- **适用场景**：第12章 V85 计算表（214×12）等大表；历史崩溃点：第5章 251×10、第12章 214×12。
- **检查方式**：完整 12 章连续生成 3 次无崩溃（`run_fixed.py` 模式）。
- **注意**：合并行用 `gridSpan`（而非 python-docx `cell.merge`），减少树操作。

### FR-表格-3：表格必须插入 body 级 sectPr 之前

- **规则**：手动构建的 `<w:tbl>` 挂入 body 时，**必须插入 body 级 `<w:sectPr>` 之前**（OOXML 规范要求 sectPr 是 body 的最后一个元素）。直接 `body.append(tbl)` 会把表格追加到 sectPr 之后，Word 会忽略/异常显示其后全部内容——**曾导致 59 个表格全部"消失"**（XML 里数得到、Word 里看不到）。
- **示例**：
  ```python
  body = doc.element.body
  sectPr = body.find(qn("w:sectPr"))
  if sectPr is not None:
      sectPr.addprevious(tbl)   # 插到 sectPr 前（正确）
  else:
      body.append(tbl)
  ```
- **适用场景**：任何手动构建元素（tbl 等）挂入 body；python-docx 的 `add_paragraph`/`add_table` 内部已自动处理，不涉及。
- **检查方式**：解包后 body 级 sectPr **之后无任何 tbl**（`sectPr 之前的 tbl 数 = 全部表格数`）；每个 a1 表格标题的下一元素为 `<w:tbl>`。

### FR-表格-4：表格宽度随窗口自适应 + 全边框 + 列宽按内容自适应

- **规则**（栋哥 2026-08-12 确认）：所有数据表统一为：**`tblW=auto`（宽度随窗口/内容自动调整）+ `tblLayout=autofit`（列宽按文字内容自适应，不做固定列宽）+ 全边框 `tblBorders` six edges single sz=4（Table Grid 风格，保证完整框线）+ `jc=center`（表格水平居中）+ `tblGrid` 按内容估算列宽（每列 ≈ 该列最长单元格字符数 × 220 twips，下限 600、上限 4000；autofit 下 Word 按实际文字微调）**。
- **示例**：
  ```python
  tblW = OxmlElement("w:tblW"); tblW.set(qn("w:type"), "auto"); tblW.set(qn("w:w"), "0")
  layout = OxmlElement("w:tblLayout"); layout.set(qn("w:type"), "autofit")
  borders = OxmlElement("w:tblBorders")  # top/left/bottom/right/insideH/insideV = single sz4
  # tblGrid: gridCol 宽 = max(600, min(max_len*220, 4000))
  ```
- **适用场景**：所有数据表（md 表格统一此风格）。
- **历史**：曾误改为"50% 宽 + 无边框 + 固定列宽比例"（FR-表格-4 v1），栋哥明确要求"宽度随窗口、边框都有、列宽按内容自适应"后改回本规则（FR-表格-4 v2）。
- **检查方式**：合成件 `tblPr` 含 `tblW auto` + `tblBorders`（六边 single）+ `tblLayout autofit`；`tblGrid` 列数与表格列数一致、宽度按内容估算。

### FR-分节-1：每章独立节（NEW_PAGE 分节符）

- **规则**：章标题（Heading 1，第2~11章）前插入 `doc.add_section(WD_SECTION.NEW_PAGE)` 分节符，由分节符分页（**不再用 pageBreakBefore**）；第12章为横向节（add_section + LANDSCAPE）。对齐模板 26 节结构（封面3 + 正文每章1节 + 横向1）。
- **示例**：
  ```python
  if n_head1 > 0:
      doc.add_section(WD_SECTION.NEW_PAGE)   # 第2章起每章新节
  add_para(text, style_name="Heading 1", keep_next=True)  # 无 pageBreakBefore
  ```
- **适用场景**：重建循环章标题分支。
- **检查方式**：docx 节数 = 3封面 + 11正文 + 1横向 = 15；各节 headerReference/footerReference 保留（rId20/rId21 或继承）。

---

## 二之补：填空法（template_fill_docx）表格填充规则

> 以下规则属于**填空法合成**（保留模板骨架 + 替换红色标记位置），与上方重建法规则互补。修改 `_fill_tables` / `_find_md_table` / `_tbl_col_map` 时须遵守。

### FR-填空-1：规范性表格自动跳过（不填充 + 不改格式）

- **规则**：通用模板中「标题与内容均为黑色字体」的表是**规范条文值表**（模板已含完整规范值，如"分析单元划分原则""圆曲线最小半径""初始运行速度""期望速度""平面交叉设置要求/最小间距"等），应**完全跳过**——既不参与 md 填充，也**不参与 `_normalize_tables` / `_fix_gridspan_consistency` 的全局格式处理**（否则会破坏模板精心设计的 gridSpan/vMerge 跨列跨行合并结构导致错位）。
- **判据**（`_is_normative_table`）：**无红色 run 且 行数 > 1**。红色标记（红色？/红字）是"待填项目数据"指示器；规范表黑色无红且已有多行规范值。反之（含红色标记，或仅表头 1 行待填数据）→ 数据表，需从 md 填充。
- **实现**：`_fill_tables` 用 `_is_normative_table(el)` 判断并 `continue`；同时把规范表元素加入集合返回，`_normalize_tables`/`_fix_gridspan_consistency` 接收 `skip_tbls` 跳过它们。
- **坑位（lxml 身份）**：**不能用 `id()` 存集合**——lxml 在树修改（动态表重建 `el.remove(tr)`/`el.append(tr)`）后会重建 Python 包装对象，`id()` 变导致 skip 失效；用 **set of elements**（`el` 对象本身），lxml 的 `__hash__`/`__eq__` 基于底层 C 节点指针，树修改后仍稳定。
- **示例**：
  ```python
  def _is_normative_table(tbl):
      return len(tbl.findall(qn("w:tr"))) > 1 and not _tbl_has_red(tbl)
  # _fill_tables:  if _is_normative_table(el): normative_elems.add(el); continue
  # _normalize_tables(doc, skip_tbls=normative_elems):  if tbl in skip_tbls: continue
  ```
- **检查方式**：输出 docx 中规范表的 gridSpan/vMerge/tblGrid 与模板逐字节一致（check_merge.py 对比）；`_fix_gridspan_consistency` 对规范表改动数为 0。

### FR-填空-2：表标题三阶段优先匹配（归一化相等 > 互含 > 关键词）

- **规则**：模板表标题 → md 表匹配必须按优先级分层，否则泛词误配：
  - ① **归一化后完全相等**（`_norm_tbl_title`：去表号前缀 + 去词尾"一览表/核查表/表/…" + 去括号说明）——最可靠；
  - ② 原始标题互相包含；
  - ③ 共同关键词 ≥4 字兜底（最后才用）。
- **坑位**（真实事故）：
  - "会车视距核查表" norm 后 ="会车视距"，若不先归一化相等，会先误配 md"表5.2-3 二级公路会车视距要求"（子串"会车视距"）；
  - "回头曲线技术指标" 若直接关键词匹配，会误配第2章"表2.4-1 主要技术指标表"（共同词"技术指标"）；
  - "卵形曲线段落一览表" vs md"表5.1-9 卵形曲线段落**核查**一览表"——中间"核查"插入词使互含失败，必须靠归一化（去"核查一览表"词尾）后相等命中，否则关键词兜底先撞上"表5.1-8 S形曲线段落一览表"（共同词"形曲线段"）。
- **示例**：`_find_md_table` 三阶段实现（见代码）。
- **检查方式**：`_find_md_table` 对第5章全部 23 个模板表标题匹配到正确 md 表（debug_match.py 可复跑）。

### FR-填空-3：列映射无对应列时留空（不靠纯位置兜底）

- **规则**：`_tbl_col_map` 的 ③ 层"关键词+位置接近"**必须要求共同关键词分 > 0 才接受**，`target=None` 表示模板列在 md 中无对应列 → 重建时该列**留空**。禁止"纯位置分（6-abs(mi-ci)）"兜底。
- **坑位**：模板"理论加宽值（m）"列在 md 视距核查表中无对应列，纯位置分会让它命中同位置 md"设计横净距"列 → 错填。
- **示例**：
  ```python
  if kw_score == 0:
      continue   # 无共同关键词 → 不靠纯位置匹配
  # mapping[ci] = target  # None = 留空；重建处 src=None → 空文本
  ```
- **检查方式**：视距核查表（会车/超车/路侧停车）"理论加宽值"列输出为空。

### FR-填空-4：逐格替换的列数保护 + 动态重建继承边框与计算列

- **规则**：
  - 逐格替换分支：模板行 tc 数 ≠ md 行值数时**跳过该行保留模板内容**（如回头曲线技术指标表头行：模板"40"gridSpan 跨2列=4格 vs md 5值，逐格填会错位丢值）。
  - 动态重建分支：
    - **继承表头 tcPr**：新建 tc 时 `copy.deepcopy` 表头对应列的 `tcPr`（含 `tcBorders` 边框 + `tcW` 列宽），再移除 `vMerge`/`gridSpan`、补 `vAlign center`。否则数据行无边框（模板边框是单元格级 tcBorders，表格级无 tblBorders/tblStyle 时，重建行会"没有表格线"）。
    - **跳过方向分组行**（仅首列文字如"上行方向"、其余列全空、首列无数字）。
- **示例**：见 `_fill_tables` 内联注释。
- **检查方式**：动态表数据行 tcPr 含 tcBorders（边框完整）。

> **职责边界（栋哥 2026-08-13 确认）**：业务计算（如"理论加宽值 = 计算横净距 - 设计横净距"）应放在**技能层（md 生成）**，由 md 直接输出完整数据列；**填空法只做按列名自动映射**，不在 docx_gen.py 硬编码任何业务计算。这样 `_tbl_col_map` 靠 `col_key` 归一化后精确匹配（"理论加宽值"→"理论加宽值"）即可，无需特例。

### FR-填空-5：红色提示段落后的「照片示意表」不得误沿用上一表标题

- **规则**：`_fill_tables` 用 `tbl_title` 跟踪"当前表格标题"，只在遇到 **a1 样式**段落时更新。但模板中【请填写地形地貌/水文气象/地质条件…】等红色提示段（样式为 None，非 a1）后面跟的是"项目照片 + 红字说明"示意表——若 `tbl_title` 不更新，会**错误沿用上一个 a1 标题**（如"推荐线建设规模及主要工程内容一览表"），被 `_find_md_table` 匹配到同名 md 表 → 动态重建删除 `trs[1:]` 含照片的数据行 → **丢图**。
- **规则**：遇到**非 a1 且含红色文字的段落**（原【请填写…】提示段，`_fill_red_paras` 填充后仍为红色）时，把 `tbl_title` 置 `None`，让其后的照片示意表走 `if not tbl_title: continue` 保留原样（照片 + 红字说明都不动）。
- **示例**：
  ```python
  if style == "a1":
      tbl_title = _para_text(el).strip()
  elif _para_red_text(el):
      tbl_title = None   # 红色提示段后的照片示意表，非独立数据表
  ```
- **检查方式**：输出 docx 图片数与模板一致（69 张）；地形地貌/水文气象/地质条件三张照片示意表的照片全部保留。

### FR-填空-6：图片标题「黑=规范条文图保留、红=待填项目图」

- **规则**（栋哥 2026-08-13，与表格同原则）：图片标题（a0 样式）为**黑色**的图是模板自带规范条文图（技术路线图、净区宽度图、护栏端头示意图等），**保留模板**；标题为**红色**的图是待填项目图（项目区位图、路基标准横断面、运行速度分布图等）。当前填空法**不实现图片替换**，图片一律原样保留；若后续实现图片填充，须按此颜色原则区分。

---

## 三、坑位速查（历史事故）

| 事故 | 根因 | 对应规则 |
|---|---|---|
| 章/节/条标题不加粗 | `run.font.bold = False` 写 `<w:b w:val="0"/>` 覆盖样式 | FR-加粗-1 |
| 西文/数字变 Times New Roman | run 级 rFonts 强写 | FR-字体-1/2 |
| 表格标题双重编号（表X.Y-Z 表X.Y-Z） | md 文本编号 + 样式自动编号 | FR-编号-1/3/4 |
| 内容（一）双重编号（（一）（一）…） | md 文本"（一）" + 样式自动编号 | FR-编号-1/2 |
| 内容（一）跨章编号连续增长（（四）（五）…） | 全文档共用 numId=2 单级列表 | FR-编号-5 |
| 正文首行缩进 1.75 字符 | `first_line_indent=Pt(21)` 固定磅值 | FR-缩进-1/2 |
| 完整 12 章生成偶发崩溃（进程消失） | 大表经 add_table/add_row 逐行挂树触发 lxml C 崩溃 | FR-表格-2 |
| 59 个表格全部不显示（XML 有、Word 无） | `body.append(tbl)` 把表格追加到 body 级 sectPr 之后，Word 忽略其后的非法内容 | FR-表格-3 |
| 表格样式与模板不一致（铺满 + 全边框） | `tblW=auto` + 手动全边框，`tblGrid` 缺失 | FR-表格-4 |
| 表格误改 50% 宽 + 无边框（栋哥否掉） | 误解模板"主要技术指标表"风格，栋哥确认要"窗口自适应 + 全边框 + 内容自适应" | FR-表格-4 |
| 模板正文分节结构丢失（22 节→1 节） | 骨架删除移除分节符 | FR-分节-1 |

---

## 四、规则库使用说明

1. **自动套用**：规则已直接固化在 `docx_gen.py` 实现中（代码内以 `【格式规则 FR-XXX】` 注释标注），后续生成自动生效，无需额外配置。
2. **检索**：按 `FR-` 编号检索本文件；代码中按 `FR-` 注释反查对应规则。
3. **修改约束**：修改 `docx_gen.py` 格式逻辑前先读本库；新格式处理需同步补规则条目与 `FR-` 注释。
4. **校验工具**：`_tmp/fmt_compare/parse_docx.py`（docx 6 类结构解析）+ `verify_fixed.py`（8 项修复断言），改动后可复跑验证。
5. **编号方案切换**：FR-编号-1 提供两种方案——当前实施"去文本前缀+自动编号"（对齐模板机制，编号值由 Word 计算）；如需"编号值=md golden 值"，改为"保留文本编号+段落级 numId=0 关闭自动编号"（需栋哥确认后统一切换）。
