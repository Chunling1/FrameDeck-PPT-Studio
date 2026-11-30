# 构图保真与可编辑交付

## 已有 PPT 的生图构图与原生回填

在 Studio 目录执行。便携包用 `runtime\python.exe`。prep 和 apply 使用新建或空的输出目录。

```powershell
.\.venv\Scripts\python.exe studio.py redesign-prep "原稿.pptx" --pages 5,6,8 --style-reference "风格样张.png" --out ".studio/构图"
.\.venv\Scripts\python.exe studio.py redesign-concept ".studio/构图/manifest.json" --page 8
.\.venv\Scripts\python.exe studio.py redesign-concept ".studio/构图/manifest.json" --page 8 --agent-reply "reply.json"
.\.venv\Scripts\python.exe studio.py redesign-apply ".studio/构图/manifest.json" --spec ".studio/构图/concept-p08/replica_spec.json" --out ".studio/复刻"
```

`--pages` 的页码从 1 起算，省略时提取全稿。可重复指定 `--style-reference`。保留源 PPTX 及其位置，apply 会核对原件 SHA-256。单页可直接交付 Agent 编译产出的 `replica_spec.json`。多页按交付顺序重复传入 `--spec`，各页的 `concept_image` 相对于其 spec 解析。也支持一份包含 `{"pages":[…]}` 的 spec。

复用已有整页构图时，运行 `redesign-concept <manifest> --page 8 --concept-image <参考图> --copy-mode concise`，收到编译请求后沿用命令并传入 `--agent-reply`。用 `redesign-apply <manifest> --copy-mode concise --spec <编译产物> --out <目录>` 导出。两个命令默认均为 `exact`。

### 素材提取和策划

- 清单中的 `A1` 等对应原图和 Logo，`T1` 对应表格，`C1` 对应图表。ID 在页内唯一。原图和工作簿均另存原字节。图片优先用原片作为参考，必要时另生成兼容的 PNG。表格参考图由 Pillow 渲染。图表优先从 3840 像素宽的 PowerPoint 原页导出中按源坐标裁出，无 PowerPoint 时按图表缓存渲染折线、柱状或散点参考，复杂类型用缓存数据提供参考。原始对象仍用于最终回填。
- `E1` 等对应公式。提取 `a14:m`、`m:oMath` 或 MathType 等旧式公式 OLE 时，清单记录原始位置、公式类型和 XML，并尽量从高清原页裁出预览。编译时设置 `kind: "equation"` 槽位，Studio 等比回填原对象与依赖。OMML 保留 Office 公式结构，旧版 MathType 的编辑取决于本机公式组件。普通文本和独立图片形式的公式沿用对应文本框或原图槽位。
- `manifest.json` 保存逐页原文、备注、`visual_assets` 和 `concept_input`。素材有 `tag`、`summary` 与 `aspect_ratio`，原图带像素尺寸和 `caption`，表格带行列数，图表带图型与系列名。文件路径相对于 manifest 目录。
- 每次 `redesign-concept` 返回 `awaiting_agent` 时读取 `instruction`、`input`、`images`，用 `{"request_id":"本轮返回的 ID","result":{…}}` 回复。按策划 JSON、生图路径与编译 JSON 顺序交回结果，每轮沿用同一条命令更新 `--agent-reply` 文件。
- 策划回复包含 `asset_tags`（ID 到精准标签的映射）、`layout_plan`（`reading_order`、`hierarchy`、`placements`）和 `image_prompt`。每个 `placements[asset_id]` 带 `region` 和占整页面积的百分数 `share`。Studio 保存 `concept-pNN/concept_prompt.json`，补入原文和完整有序的 `reference_images`。
- 生图时将请求的 `input.prompt` 和所有 `images` 同时提交，并按 `input.canvas` 保持源稿画幅。查看结果后交回 `{"image_path":"本机绝对路径"}`。原表、原图及数据的视觉位置必须清晰，备注仅供策划理解，实际备注从源稿回填。

### 看图复刻 JSON

以请求的 `canvas.width/height` 为单位记录像素坐标。编译请求的首张图是 `concept.png`，`visual_anchors` 提供底色、标题框、底条和竖分割线候选。核对成图后填写 `background`、`panels`、`texts`、`rules`、`crops` 和 `native_slots`。未填写底色时采用检测结果。示例中的页码和素材须以 manifest 当前页为准。

```json
{
  "number": 8,
  "concept_image": "concept.png",
  "background": "F5FAFC",
  "panels": [
    {"x": 488, "y": 122, "w": 742, "h": 477, "fill": "FFFFFF",
     "corner_radius": 18, "stroke": "E2E8F0", "stroke_width": 1, "shadow": true,
     "accent_bar": {"side": "left", "color": "1D5BFF", "width": 5}}
  ],
  "texts": [
    {"text": "原生曲线与对照工况", "x": 48, "y": 30, "w": 690, "h": 52,
     "size": 26, "color": "19364A", "bold": true, "valign": "middle",
     "fill": "E0EFF8", "corner_radius": 8, "stroke": "ABC5D7", "pad_x": 12,
     "runs": [{"text": "原生曲线", "bold": true}, {"text": "与对照工况", "bold": false}]}
  ],
  "rules": [{"x": 48, "y": 100, "w": 1160, "h": 2, "color": "40758F"}],
  "crops": [],
  "native_slots": [
    {"asset_id": "C1", "kind": "chart", "x": 510, "y": 142, "w": 700, "h": 435}
  ]
}
```

- `panels` 在正文和原生槽位下层生成独立 PowerPoint 圆角形状，`shadow: true` 写入原生柔和外投影。强调条支持 `left` 和 `top`，`width` 为画布像素。用卡片承载多块文字、公式或表格，用细 `rules` 做分隔。
- `exact` 逐框覆盖所有原文，保留段落、空白、标点与手动换行。遇到同文异位可指定 `source_shape_id`。`concise` 提炼上屏句子，把详细文字按原顺序逐字追加到原演讲者备注的「本页完整原文」段。精炼正文至少用 `size:24`（18 pt），优先 `size:29`（21.75 pt）。保留关键数值、范围、单位和结论语义，可在顶部 KPI 区重复原始指标。两种模式的 `runs` 拼接须逐字等于 `text`，重点数字用 `color:"1D5BFF"`。支持 `align`、`valign` 和内边距。
- 全部证据槽位按清单的 ID 和类型提交一次。图表和表格按槽位尺寸输出，图片、Logo 和公式居中等比缩放。表格优先用约 14–16 pt 粗体表头、12–14 pt 正文。给密集表格分配足够宽高，编译器按原始单元格内容适配字号。冰蓝表头、浅斑马纹、深海蓝首尾线自动应用。完成类单元格首行标蓝加粗，细节续行用石板灰。可在 `style` 中覆盖 `size`、`header_fill`、`header_color`、`body_fill`、`body_color`、`stripe_fill`、`rule_color`。
- 装饰裁剪用 `{purpose:"decoration",x,y,w,h}`，与原文和原生槽位保持分离。提交前逐个看图核查，确保裁剪区域没有数据、文字或原始证据。编译会拒绝重叠区域和缺失的原生槽位。
- 对照图从左到右依次是原页、整页构图参考、原生 PPTX 成品。优先检查 PowerPoint 实际导出，报告标明渲染来源。两种模式均逐页比对表格值和合并、图表和工作簿、公式结构及依赖、图片字节和数字。`exact` 比对逐框文字和段落结构。`concise` 比对备注中的完整原文、上屏编译文案与可见数值，允许 KPI 重复。对照图逐页检查卡片层级、字号、换行和指标语义。

## 从好看的整页图提取布局

生成整页视觉稿时，一页保持一个主视觉。提示词交代标题起点、图文相对位置、主图比例、留白和阅读顺序。用完整的确认文案填充说明区，独立插画保持无字，并给标注和连接线留出空间。事实、数字和引文始终回到用户确认的文本及数据。跨页沿用已选样张的色彩与层级，构图按内容变化。

重建时先定主图边界、标题基线、文本区、间隔、对齐和背景色。Studio 用 Pillow 提供 `visual_anchors` 作为候选参考，包括底色、`title_box`、底部浅色结论条 `bottom_bar` 与竖分割线 `dividers`。对照实际图片，只采用与所见元素吻合的候选。用画布像素记录原生对象的位置、宽高、字号和颜色。图片构图与模板不一致时，可以调整位置、宽高和换行。保留已确认的文案、单位、引用和数据。选中图里没有的模板装饰可以省略。

- **行内富文本层级（`runs`）**：同一文本框内需保留“粗体小标题 + 常规正文”或局部高亮时，可在 `objects` 或 `parts` 中返回 `runs:[{text,bold,color,size}]`，导出为原生 PowerPoint 多 run 段落，同时严格校验拼接后与已确认文案逐字一致。
- **原生底框与分割线（`fill` / `rules`）**：给 `text` 对象附 `fill`、`corner_radius`、`stroke`、`stroke_width` 可还原结论条、卡片或标签底框。整块底框参与重叠检查。原图中的细分割线用顶层 `rules:[{x,y,w,h,color}]` 还原，放在文字、图解与插画的间隔内。

| 页面或元素 | 重建方式 | 目标 |
|---|---|---|
| 封面和章节页 | 主插画裁成独立可移动图片，标题及署名为文本框 | 保留成图的主视觉、图文比例和留白 |
| 复杂机制图 | 保留不需修改的插画，按需要用原生标签和连接线标记；分叉和并列关系使用已确认的节点和原生连接线 | 允许编辑语义层，同时保住绘图质感 |
| 简单流程 | 节点、文字和连接线直接用 PowerPoint 对象 | 移动节点后可以继续调整关系 |
| 统计图和表格 | 由核对过的数据重建；要求编辑数据时使用带数据表的原生图表 | 数字准确，后续能换数据 |
| 原始证据图、Logo 和现场照片 | 使用经过授权的原件 | 保持出处和证据完整 |

裁剪前检查图像轮廓、背景边缘、内部文字和箭头。裁剪框与可编辑文字必须分开，避免重影与白底接缝。如果插画和文字已经融合，优先沿用获准构图重新生成无字素材，或用原始图替换并重新预览。复杂机制的节点与路径需要编辑时，通过原生形状和连接线重建并检验关系。当前工作台支持线性流程、带原生节点的分叉与并列关系和柱状图。关系图须在逐页方案中确认节点 labels 与以 0 为起点的 links；排版模型按原图提取节点的位置、尺寸、对齐、换行、字号、填色、描边、顺序号及连线线宽和颜色。节点文案和连线关系仍来自已确认的数据。若排版失败，保留已通过页面和本页的原始生图，再修正本页的布局。保留整页位图的版本应标为图片版。

## 判断模型是否够用

- **画图模型**看构图、画风一致性、主图完整性和指定区域留白。用同一份代表页指令比较模型输出，允许使用已批准的风格样张作参考。
- **看图和排版模型**看能否识别主图、留白和阅读层级，给出有效裁剪范围与版面坐标。结果常越界或压字时，缩小自动化范围，改用锁定的版面区域和无字独立素材。
- **输出程序**负责原生文字、字体、嵌入数据、比例、连接线和保存校验。模型不负责猜数字，也不能以描述代替原生对象。

每个代表页比较主图范围、图文关系、背景接缝、文本换行、引文和结构。渲染实际样张 PPTX，检查标签、说明、引线与节点是否为独立对象。工作台缩略图由场景数据生成，字体和画面以打开 PowerPoint 导出物为准。图片 PPT 和可编辑 PPT 共享同一套确认后的场景。只改页内内容时优先重审该页和受影响的相邻页。

## 带部件标注的插画

一页包含中央设备图、两侧部件名与功能、页底流程时，分别建立主图裁剪、原生标签、说明、指示线及流程节点。根据主图中部件的位置排两侧文字，标题和说明各有层级。页底流程用已确认的节点和连接方向。

- 在编译器返回的 `objects` 中，原稿的一行正文可改为 `{index, parts:[{text,x,y,w,h,size,color,bold}, …]}`。每个 part 是独立文本框，数组按确认稿的字序和标点排列，坐标按版式自由放置。需要继承换行时可给每项 `lines`，核对行拼接后与该项文案一致。
- `callouts` 每项为 `{index,part,points,color,width}`。`index` 对应原稿对象，`part` 从 0 起算，`points` 按引线顺序提供两到五个画布像素坐标。起点靠近标签侧边，终点在独立插画内并生成一个原生定位点。不能辨认部件时先核对原件。
- 导出前逐条核对标签和落点，检查引线是否经过其他文字，流程是否仍能按预定方向读取。主图可单独替换，部件名、说明、各段引线和定位点可分别修改。


## 关系图页的逐页配置例

    "art_mode": "diagram",
    "diagram": {"labels":["读取状态","已完成","未完成"],"links":[[0,1],[0,2]]}

该页整页视觉稿可出现这三个标签和两条箭头。原生编译保留已确认节点关系，用 diagram_boxes 返回各节点的位置、宽高和样式。lines 可保留原图断行，拼接后与已确认标签一致。按图片提取 align、valign、pad_x/pad_y、bold、stroke/stroke_width、corner_radius 和顺序号 number（如 01）。连线样式 diagram_edges 按已确认的 links 排列，包含 index、color 和 width。编号、节点及连线在 PowerPoint 中分别可编辑。没有需要保留的局部插画时 crops 使用 []。
