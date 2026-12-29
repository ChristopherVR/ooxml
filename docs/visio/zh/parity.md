# Visio 功能清单 {#visio-capability-ledger}

## 有序列表 {#ordered-lists}

“插入”>Container 为普通的顶层形状提供 Horizontal list 和 Vertical list。
它沿列表轴对所选内容排序，在垂直于轴的方向上将各项居中，并加入
四分之一英寸的间距。这些移动和新的框架构成一个撤销步骤。列表会随其成员一起移动。
将形状拖入或拖出会更新有序关系和反向链接。Lock Container 会阻止成员变更。
自由拖动仍会让各项停留在放下的位置。限定类别的列表以及泳道或阶段列表
不在普通列表编辑器的范围内。

Visio 16 打开了 `edit-ordered-list.test.ts` 中由三个矩形组成的示例。
`ContainerProperties.GetListMembers()` 对方向 0 报告 1、2、3，对
方向 2 报告 3、2、1。两者的 `User.msvSDListSpacing` 均为 0.25 英寸，每个项的 `MemberOfContainers` 均为 4。
它们的 `Relationships` 在列表上使用种类为 2 的 `DEPENDSON`，在每个项上使用种类 5。
对于普通容器中的相同形状，`GetMemberShapes` 返回 1、2、3，Visio
分别报告种类 1 和 4。图库、撤销、重做以及文件重新打开由
`e2e/visio/diagram-parts.spec.ts` 覆盖。

## 旧版 VSD 纯文本的段落边界 {#legacy-vsd-plain-text-paragraph-boundaries}

原生 Visio 会在非空二进制形状文本的末尾保存一个结构性换行符。
预览会隐藏该标记，但保留有意加入的尾部换行、
开头换行、制表符和空格。将允许的等长文本编辑另存为单独的 VSD 时，
会保留原始标记，并且仍会拒绝过时的文本或对其控制字符的更改。
原始文件不会被更改。

使用
`scripts/office/visio/record-visio-vsd-text.ps1` 生成原生测试输入，然后将
`VISIO_NATIVE_VSD_TEXT_DIR` 设置为该输出目录。此检查不涵盖
旧版文本字段或未解析的控制字符。

## 组内形状的 Edit Master {#edit-master-in-grouped-shapes}

Edit Master 可以针对图纸的 Document Stencil 或可编辑模具文件中的组或单个形状。
`edit-document-master` 中的 `shapeId`
指明母版中的一个形状。编辑器会沿每一页上对应的 `MasterShape`
路径更新继承的格式，并保留本地覆盖。
它拒绝重写被其他条目共享的母版部件。宽度和高度的更改
作用于整个组。单个成员的调整大小、在母版中绘制几何图形以及原生重新打开比较仍未完成。

## 有界的 ShapeSheet RGB 饱和度与亮度 {#bounded-shapesheet-rgb-saturation-and-luminosity}

对于包含 0 到 255 整数通道的显式 RGB 表达式，
[SAT](https://learn.microsoft.com/en-us/office/client-developer/visio/sat-function)
和 [LUM](https://learn.microsoft.com/en-us/office/client-developer/visio/lum-function)
返回原生的 0 到 240 的值。编辑形状会刷新数值结果，而不改变
公式或文档调色板。调色板引用、HSL 输入和任意
颜色强制转换仍不受支持。

## 有界的 ShapeSheet FORMATEX 长度格式 {#bounded-shapesheet-formatex-length-pictures}

ShapeSheet 公式可以在 STRSAME 和 FIND 等文本使用方内部使用 [FORMATEX](https://learn.microsoft.com/en-us/office/client-developer/visio/formatex-function)。
诸如 0.00 和 #,##0.00 的简单补零数字格式支持字面量 in、inch、cm、mm、ft 和 m。转换普通数字时
需要同时提供两种单位（例如 5.5 cm 到 0.18 ft），而对于已带单位的长度，只需提供
目标单位。调整形状大小会更新依赖它的缓存，而不改变公式。

编辑器不会猜测缺失的显示单位，也不支持区域设置转换、百分比
格式、本地化单位后缀、日历格式或文本操作数。

## 嵌入的 Word 公式，已对照 Visio 16 检查，2026-11-26 {#embedded-word-equations-checked-against-visio-16-2026-11-26}

Visio 16 禁用了 `DoCmd(1646)`（`visCmdMSOInsertEquation`）。`InsertObject` 拒绝了
`Equation.3` 和 `Equation.DSMT4` 这两个 ProgID。`InsertFromFile` 将带有 Office
Math 的 Word 文档作为 `ForeignType="Object"` 形状嵌入。页面引用 `visio/embeddings` 中的一个 DOCX，
包内另有一条单独的缓存 EMF 关系。查看器会根据该 DOCX 绘制 Office
Math 的只读预览，并在编辑图纸时保留完整的嵌入对象、其关系及其 EMF。预览涵盖配置限制之内的公式。Word 页面布局、
旧版公式载荷、公式编辑和原生公式插入仍然未完成。
Visio 16 通过 COM 重新打开了导出的图纸，OLE 对象完好无损，新的
水平位置也得到保留。
[Visio 命令](https://learn.microsoft.com/en-us/office/vba/visio/concepts/docmd-docmd-commands)
[ForeignData](https://learn.microsoft.com/en-us/openspecs/sharepoint_protocols/ms-vsdx/c5a5df0c-02e6-4e72-9042-d5766f614cf5)

## 组织结构图粘合、形状数据与调整大小，已对照 Visio 16 检查，2026-10-31 {#org-chart-glue-shape-data-and-resize-checked-against-visio-16-2026-10-31}

- **粘合形式。** 由核心生成的图表（Organization Chart 模板）通过 COM 在
  Visio 16 中打开。Visio 将我们带有 `ToPart` 103 / 100 的 `ToCell="Connections.X4"` / `Connections.X1` 行
  读作 `Connections.Bottom.X` / `Connections.Top.X`（这是它为 Belt 母版的 Connection 行 Top、Left、Right、Bottom、Float
  起的名称），每条连接线的两端都保持在这些点上，并且通过 COM 移动某个职位（PinX + 1.5）时，线条仍保持在
  Top 点上，EndX/EndY 随之变化。因此带编号的形式原样写出。
  当图表以命名形式（`Connections.Bottom.X`）记录时，Belt
  交换现在也会读取该形式。
- **晋升会携带全部形状数据。** `visioOrgSwapMaster` 会把该职位的每一个 Prop 行（标签、提示、类型、格式、值、隐藏）
  复制到 Manager Belt，而不只是那五个组织结构行。只有持续时间和货币行（类型 6 和 7，编辑器无法写入它们）
  留给母版自己的行。
- **照片框 PinY。** 2026-10-31 记录的 0.0035 in 差异无法复现：将一个 Position Belt 调整为 2 x 1.2、1.8 x 1.0、2.4 x 1.5 和 1.625 x 1.1 in 后，
  其两个直接子形状的 PinX、PinY、Width 和 Height 与 Visio 16 通过 COM 做相同调整后得到的值一致
  （精确到 8 位数字；2 x 1.2 时框的 PinY 为 0.6338172572）。一个单元测试固定了该值。之前的数字可能来自线条粗细缓存方式不同的图表；
  无需修改公式。
- **经理失去最后一名下属：不作改动。** Visio 的 Belt 母版带有
  `User.ShapeType`（Executive 0、Manager 1、Position 2）、`User.HasSubordinates`（一个普通的 0）
  和 `User.msvReplaceClass = "visOrgChart"`，因此类型是由组织结构图
  加载项的替换操作切换的，而不是由公式切换，且无界面的 COM
  应用程序不会运行该加载项（`Addons` 列出了 Organization Chart，但不借助界面就无法
  触达 Subordinate 或 Delete 命令）。在 Visio 自己的向导生成的图表中，
  下属离开或被粘合时，Manager Belt 和 Position Belt 都不会改变（2026-12-29 观察到），因此此处也不做更改。

## 制表位对齐与“制表位”编辑器，已对照 Visio 16 检查，2026-10-31 {#tab-stop-alignment-and-the-tabs-editor-checked-against-visio-16-2026-10-31}

在 Visio 16（已安装，通过 COM）中测量：把 Tabs 行注入页面 XML 的形状（即下一条所述的
`Position<n>`/`Alignment<n>` 对），打开后用
`Page.Export` 将页面导出为 SVG，其 `dx` 偏移给出文本位置（Calibri 12 pt，左边距 0）。
对齐代码为 0 左对齐、1 居中、2 右对齐、3 小数点对齐：一个制表符之后的 12.50 在 1 in 的制表位上居中（`dx` 4.281em）、
结尾对齐（3.142em）或以小数点对齐（4.408em），而在 0 处则从该处开始
（5.421em）。对不含小数点的文本使用小数点制表位，会像右制表位一样使文本以该制表位结尾。没有制表位时，制表符会跳到下一个 0.5 in 的倍数；超过最后一个制表位后，
从该制表位起继续以相同的 0.5 in 为步长；制表符总是移动到严格位于
当前文本右侧的制表位；在右制表位之前放不下的文本直接跟在前一段文本之后。
制表位从边距内文本块的左边缘起算（0.25 in 的边距会使
制表位随之移动）。在居中或右对齐的段落中，该行从自身起点开始排版，
然后整行移到其锚点，因此制表位从该起点起算。

Visio 16 会忽略注入 XML 中只含单个 Position/Alignment 对的 Tabs 行的对齐方式（该制表位按左对齐处理，重新保存的行把对齐值
存成了第二个位置）；有第二个对时，即使是 `0`/`0` 的一对，每个代码也都会被采用。因此编辑器
始终至少写入两对，并用 Visio 自己在重新保存时添加的 0/0 对补齐。

已更改：`visioTabStarts` 原本就处理全部四种对齐方式，现在有了根据
这些位置构建的单元测试（`tab-stops-visio.test.ts`）；渲染器（以及绘制其行的 PDF 导出）现在
会对带制表符的居中和右对齐行进行排版，而不再保留为单个文本段。
“文本”对话框的“制表位”选项卡会写入这些制表位（`format-text` 上的 `tabStops`，是形如
`36, 108 center, 180 decimal` 的列表，单位为磅），由 `edit-text-tabs.test.ts` 和
`e2e/visio/text-tab-stops.spec.ts` 覆盖。对话框字段目前只有英文，
与该对话框的其他字段一致。

带制表位的两端对齐行和分散对齐行以及从右到左的行，自 2026-12-28 起也会跟随
（`mixed-direction-native.test.ts`）。仍未完成：制表位从文本块边距起算，而不是从段落的左缩进起算（未检查）；
编辑器为整个形状写入 Tabs 行 0，因此带有指向其他
Tabs 行的 `tp` 标记的文本会保留那些行；缩短后的列表将多余的对清零，而不是删除
单元格；Visio 自己为单个制表位写出的文件长什么样，目前未知。

## 作为 Visio 数据图形母版的数据图形，2026-10-31（第 6 波） {#data-graphics-as-visio-data-graphic-masters-2026-10-31-wave-6}

**样本是如何获得的。** 第 5 波无法通过 `Visio.InvisibleApp` 绑定图形。
将 `Visible = $false` 的 `Visio.Application` 可以绑定，但仅限于已关联到数据行的形状：把形状关联到一个记录集（用 ADO XML 字符串调用 `DataRecordsets.AddFromXML`，
然后调用 `Shape.LinkToData`），用 `Documents.OpenEx(DVCALL_U.VSSX, 64)` 打开模具，再赋值
`Shape.DataGraphic = Masters.ItemU("Data Table 1")`。随后 Visio 为这些
列构建了它自己的图形（`Data - Test`、一个 Progress bar 和一个 Flags 图标集）并保存；回读
`Shape.DataGraphic` 会给出其名称。Visio 保存的结构（记录在暂存目录中，未
提交）如下：所有者仍是形状 1，但变为 `Type="Group"`，保留自己的几何和文本
（`DisplayMode` 1 将其绘制在成员之后）；其 User 节新增
`visDGDisplayFormat`（`F="USE({UniqueID of the graphic})"`）、`msvLayoutIncludeSubshapes` 和
`visDGDefaultPos`；其 Controls 新增 `msvDGPosition`；页面新增一个 `Data Graphic` 图层
和 `User.msvDGCalloutGap`；文档表新增 `User.msvLastAppliedDataGraphic`。每个标注
都是标注母版的子实例，其 `Prop.msvCalloutField` 是引用所有者形状数据行的公式
（`Sheet.1!Prop._VisDM_Sales`），其 `visDGDefaultPos` 是一个 PNT 点，其
销钉是该点与所有者大小的公式。图形本身是一个类型为 2 的隐藏母版，其页面表保存 `visDGNextItemID` 和
`msvDGCalloutGap`，其形状列出各项
（`visDGUseMaster` = `USE("Progress bar")`、`visDGField0` = `{Sales}`）。随附文件中唯一带有数据图形实例的
是 PivotDiagram 风格的模板（PBASLN、PCRTSK、PCSHFL、
PRSAVL、PRSSTS、PTSKST 和 SOCIAL_DISTANCING）；其他示例或模板都没有。

**写入了什么（`data-graphic-masters.ts`、`data-graphic-instance.ts`、
`edit-data-graphic.ts`）。** 新增的编辑 `set-data-graphic` 使本地形状的图形恰好等于
一个项目列表（基于形状数据行的文本、条形或图标，带有位置和范围）；空
列表则将其移除。它添加了本包自己的标注母版，其编写方式与第 5 波的 CFF 母版相同：
沿用 Visio 的名称（`Text callout`、`Data bar 1`、`Status icons`）、其 `msvCalloutType`、
`msvCalloutField` 和 `visDG*` 单元格，形状则在此处绘制（带边框的文本字段、带第二条
路径且宽度等于范围占比的框架、填充为占比公式的圆形：
红、琥珀、绿）。不复制 Microsoft 的 DVCALL 母版。隐藏的数据图形母版
携带这些项目；所有者的 `visDGDisplayFormat` 以 GUID 指向它。所有者变为组，
标注是其子项，其值单元格是引用所有者行的公式，且每个标注都缓存
Visio 会计算出的结果。位置是“位置”库中的八个位置，存储为
`visDGDefaultPos` 点（`PNT(5,5)`：在每个轴上超出远边缘，`-1` 超出近
边缘，2 居中）；位于同一位置的项目按 `visDGStackHeight` 堆叠。读取、“位置”、
“自动间距”、“配置”和“高级数据图形”列表都基于这些单元格工作
（`ui/data-graphic-native.ts`）；对于有几何且没有标记
部件的本地形状，采用原生图形，其他情况则保留带标记的形状。

**如何保持其正确。** 标注的值单元格是公式，但文件也缓存了它们，
而查看器绘制的是缓存。在形状数据、数据刷新、关联、取消关联或调整大小的编辑之后，受影响页面上的每个
原生图形都会依据其自身单元格以相同的形状 ID 重新写入
（`edit-data-graphic-refresh.ts`）。调整大小、删除和复制所有者时，
会先移除图形，之后再重新写入（组编辑会拒绝带有自身姿态公式的模具成员）：调整大小会按新尺寸重新布置标注，复制品拥有
自己的图形。设置所有者的格式只设置形状自身的单元格，而不设置标注。共享代码需要三处小改动：
公式解析器把带花括号的 GUID 读作文本，`USE` 是不读取任何单元格的函数，并且形状数据编辑不会因为某个标注读取
该行而被拒绝。

**已在 Visio 16 中通过 COM 检查（`Visio.InvisibleApp`，由 `set-data-graphic` 生成的文件）。** 该
形状的 `DataGraphic` 读作 `Data Graphic`；三个标注的 `IsDataGraphicCallout` 报告
为 True 并给出其母版名称；其销钉位于形状的下方、下方和右上方，与
写入的一致。通过 COM 将 `Prop.Sales` 设为 10、将 `Prop.Region` 设为 `South`，文本
标注的字段变为 `South`，条形和图标的 `Prop.msvCalloutField` 变为 10，它们的
`PercentFilled` 变为 0.2，图标的填充变为红色，导出的页面读作 `Region: South`。
由此可见，标注在 Visio 本身中也会跟随数据变化，而不仅仅是在我们的查看器中。

**未完成。** 模具母版的实例（每一个 Data Visualizer 形状）和普通
组仍然使用带标记的形状：Visio 在那里会生成一个包含继承副本的组，而组编辑的
成员规则和姿态公式规则会拒绝它。标注母版是我们自己的：Visio 的数据条样式、图标集和标注形状（DVCALL）
库未提供，而由它们构建的
图形可以读回，但只能通过同样的三种类型编辑。
`msvDGPosition` 控点、`Data Graphic` 图层、页面上的 `msvDGCalloutGap` 以及
`msvLastAppliedDataGraphic` 均未写入（间距在公式中是字面量 0.05 in）。
Visio 的“编辑数据图形”对话框未在我们的文件上打开（COM 无法驱动对话框）；这里绘制了条形和
图标标注，但其外观是在查看器中检查的，没有与 Visio 的逐像素
对比。对所有者进行组合、取消组合以及更改形状均不受支持。

## 制表位单元格，已对照 Visio 16 检查，2026-10-31 {#tab-stop-cells-checked-against-visio-16-2026-10-31}

Visio 16 将段落的制表位保存在一个 Tabs 行中（`tp` 标记所选的行，默认为行 0），
以从 0 开始计数的编号单元格对形式保存：以英寸为单位的 `Position0` 与 `Alignment0`，然后是
`Position1` 和 `Alignment1`。Microsoft 随附的模具母版显示了这一点（ENTITY_M.VSSX 中的 Entity：0.25 和 0.75 in，左对齐；DRILLD_M.VSSX 中的 Pivot Node：1 in，对齐为 2），
而在注入制表位后由 Visio 16 重新保存的页面
形状保留了相同的名称，并带有 `U="IN"`。我们的
读取器本来就读取这些名称，因此代码没有改动；测试现在使用 Visio 保存的 XML
（`tab-stops.test.ts`）。Visio 保存的样本由 `scripts/office/visio/record-visio-tab-stops.ps1` 记录。

未关闭：COM 无法添加制表位。Tabs 节拒绝 `AddRow`（“Operation not allowed
for this row type”），并且对文本形状的单元格写入在保存或重新打开后不会保留，因此 Visio 本身
没有写出任何制表位。对齐代码 1 到 3（居中、右对齐、小数点对齐）遵循
文档记载的顺序，未与 Visio 的文本布局比较，因为 COM 不公开该布局。
在任何模具或已保存文件中都没有见到行号大于 0 的制表位行。

## 区域术语检查，2026-10-31 {#locale-terminology-pass-2026-10-31}

为“图片格式”、“容器格式”、“组织结构图”、
“Data Visualizer”、“数据图形字段”、“棱台和三维旋转”、“跨职能流程图”选项卡以及
文件后台视图新增的 de、es、fr 和 zh-CN 字符串，检查了术语一致性，并非由母语人士审核。更改如下：
de 的 Bevel 为 `Abschrägung`（与“No Bevel”一致）、`Container-Format` 和 `Container-Formatvorlagen`、
后台视图的“Swimlanes”和“Verbindungslinien”，以及文本字符串中的 `.vsdx-Datei`；es 的容器
调整大小消息措辞；fr 的 Crop 为 `Recadrer`（与“裁剪为正方形”和“重置裁剪”一致）；zh-CN 的
“添加评论”为 `添加批注`（与“批注”一致）。“图片格式”的名称（de、es、fr、zh-CN）原本就
符合预期术语。这些字符串仍需母语人士审核。

## Data Visualizer 刷新与连接线标签，2026-10-31 {#data-visualizer-refresh-and-connector-labels-2026-10-31}

- **连接线标签是连接线自己的文本。** `create-line` 接受可选的 `text`；
  该线获得一个文本块（`TxtPinX` 为 `Width*0.5`，`TxtAngle` 为 `-Angle`，使标签保持水平）
  和一个 `Text` 元素，因此标签会随其连接线一起移动、重新布线和删除。Visio 16 通过 COM 打开了
  一个 Data Visualizer 文件，并将 `Yes` 和 `No` 读作连接线的 `Text`。早期版本绘制的文件在下次刷新之前保留其单独的标签文本框，刷新时会将其
  移除。
- **刷新会保留行键匹配的形状。** Process Step ID 和 Shape Type
  均未改变的步骤会保留其形状 ID、格式和已粘合的连接线：只更新其文本、形状数据，以及
  （在跨职能流程图中，当其 Function 改变时）其泳道。`from>to` 键仍然存在
  且两端被保留的连接线会保留其 ID，只更新其标签文本。
  Shape Type 改变的步骤、新增的行和新增的链接会被绘制；表中不再存在的行和链接
  会被删除。用户添加的形状不受影响。
- **一个撤销步骤。** 一次绘制或刷新就是一次 `applyEdits` 调用。模具实例只能
  在仅含删除的事务中删除，因此 `delete-shape` 接受 `deferred: true`：编辑器
  在批次其余部分之后，在其自己的事务中运行这些删除，对调用方来说仍是一次调用。（2026-12-29 更新：在其他编辑之中
  删除组或模具形状的其他批次会按给定顺序运行，见 `edit-delete-runs.ts`。）
- **仍未完成：数据图形母版。** 数据图形仍是单独的带标记形状。给后续接手者的
  发现：通过 Visio 16 的 `InvisibleApp` 执行 `Shape.DataGraphic = master`，会把
  图形的母版导入文档，但不会将其绑定到形状（回读 `DataGraphic`
  为空，页面也没有标注），因此在这里无法通过 COM 捕获应用图形的结果。
  Visio 自己写出的内容是从其随附的 PivotDiagram 模板中读取的：所有者变为
  `Group`，其子项包含原形状的继承副本（`MasterShape`）以及每个标注项
  各一个实例（`Border rectangle`、`Text callout` 等），每个都是模具母版
  实例，其单元格是引用所有者 `Prop` 行的公式（`visDGCalloutItem`、
  `visDGDefaultPos`、`visDGMinBorderSize`、`visDGCBVFill` 的 User 行），另外所有者上有一个 `msvDGPosition`
  控点、一个 `Data Graphic` 图层，而图形本身是数据图形类型的隐藏母版，
  携带 `visDGNextItemID` 和 `msvDGCalloutGap`。要写出这些，需要标注
  项母版（Microsoft 的，来自 `DVCALL` 模具）和所有者到组的转换，这些
  均未尝试。Data Visualizer 仍然不使用 Visio 的在线模板服务。

## 控点、形状操作、User 与 Scratch 单元格以及制表位，2026-10-30 {#control-handles-shape-actions-user-and-scratch-cells-and-tab-stops-2026-10-30}

模型现在为每个形状携带其 Controls 行（`controls`：本地位置、提示、拖动可更改哪些轴以及为何不能），Actions 行（`actions`：菜单文本、已选中、已禁用、不可见、
排序键，以及编辑器是否运行它）、User 单元格（`userCells`）、Scratch 行（`scratch`）以及
各段落的制表位（`tabs`），全部与母版的行合并。被选中的形状
为每个控点绘制一个黄色方块（无法移动时为灰色）。沿自由轴拖动控点（XCon 或
YCon 为 0，且 X 或 Y 公式是大小的比率，可选地位于 `BOUND(...)` 内）
会提交一个 `set-control` 编辑：该单元格变为其自身 BOUND 限制内的 `Width*r` 或 `Height*r`，
与 Visio 的写法一致，值按这些限制进行钳制，随后的每个几何、连接点和
文本块缓存都通过实例求值器重新计算（模具实例
写入 `F="Inh"` 缓存，本地形状更新其缓存值）。求值器无法重新计算的公式、被锁定的轴或不是比率的公式
会拒绝该拖动并给出原因，且不写入任何内容。已通过 COM 对照 Visio 16 检查（`scripts/office/visio/record-visio-controls.ps1`，可选
测试 `edit-control-native.test.ts`）：将 Basic Shapes 的 Can、
Parallelogram、Trapezoid、Chevron、Cube 和 Cone 的自由轴拖到 30%，保存出相同的单元格、单位和公式，
以及相同的解析后几何（Cone 的限制是另一个几何单元格）。Cross 和 Drop
在该次运行中没有自由的第一个控点，未做比较。几何在
释放时更新；拖动期间不做实时重新计算。

形状上下文菜单会列出 Actions 行（保留已选中和已禁用状态，按 SortKey 排序，
禁用项的提示为其原因）。当操作的公式是
`SETF(GetRef(cell), value)`（单独出现或相加）并作用于形状自身的某个单元格时，该操作会运行；值
会被求值，作为普通值写入，并重新计算依赖项，且形如
`IF(..., "a", "b")` 的 Menu 文本会被刷新。已对照 Visio 16 检查（`scripts/office/visio/record-visio-actions.ps1`、
`edit-action-native.test.ts`），对象为 Annotations Callout 的 `Show Box` 操作：保存的页面与其逐个
单元格一致（节顺序除外）。其他函数会被禁用，并显示其名称。

制表位按左对齐文本从文本块的左边距起排版：左、居中、
右和小数点制表位，然后是 0.5 in 的步长。无法生成带有显式制表位的 Visio 创作文件
（Visio 的自动化不会添加制表位），因此 Tabs 单元格名称（`Position<n>`、
`Alignment<n>`）遵循文档，0.5 in 的默认值为假定，而居中、
右对齐和两端对齐的行保持旧的单文本段布局。User 和 Scratch 单元格目前没有
编辑器。

## 调整大小提示与主题修饰，2026-10-30 {#resize-hints-and-theme-embellishment-2026-10-30}

调整大小现在会将移动中的手柄点吸附到其他可见形状的边缘和中心
（动态网格）以及显示的参考线，使用移动的阈值；吸附后的拖动
会根据指针重新求解，按住 Alt 可使该次拖动不进行吸附。每个被吸附的轴都会绘制为一条
对齐线，宽度或高度与结果相等的附近形状会被勾勒出轮廓
（`src/core/visio/ui/resize-snap.ts`）。Ctrl 以中心为基准调整大小，对单个形状和对
选区都是如此；Shift 保持比例。手势的细节没有对照 Visio 验证：
COM 无法驱动指针，因此 Ctrl 和 Alt 遵循我们所理解的键盘行为，而
轮廓样式是我们自己的。

“设计 > 变体 > 更多 > 修饰”提供“低”、“中”和“高”。每一项都会写入页面的
`EmbellishmentIndex` 单元格（低 1、中 2、高 3，其值位于
`VISIO_EMBELLISHMENT_INDEX`），并且单独构成一次编辑。Visio 16 接受该单元格，并在
保存后保留它。级别到索引的映射没有与 Visio 的库对照检查，并且
修饰几何没有绘制。

## 图片调整、裁剪与容器选项，2026-10-30 {#picture-adjust-crop-and-container-options-2026-10-30}

“图片格式 > 调整”现在可从 Visio 的 -40% 到 +40% 预设设置亮度和对比度。
Visio 16 将两者都存为普通的形状单元格（`Brightness`、`Contrast`，范围 0 到 1，0.5 为中性），而不是
存在 Image 节中；查看器用 SVG 颜色传递来绘制它们。自 2026-12-27 起，该传递
就是 Visio 16 所用的传递，Gamma 也会被绘制，而 Blur、Sharpen 和 Denoise 会像在 Visio 中一样改变像素
（`src/core/visio/__fixtures__/picture-adjust-native.md`）。这项工作在页面绘制时由 Worker 完成，
每页最多 4,000 万像素；在其完成之前显示原图，若原图一直保留，会有通知说明在何处。
Denoise 对带调色板的不透明 PNG 或 GIF 保持原样，而 Visio 会对其稍作改变。“裁剪为正方形”和“重置
裁剪”会写入 `Width`、`Height`、`PinX/Y`、`ImgOffsetX/Y` 和 `ImgWidth/Height`，并保持
图片的缩放比例，对元文件也是如此。自 2026-12-28 起，后四者是框的比例，与 Visio 为
导入的图片所写的一致，因此裁剪后的图片会随其框一起放大。不提供自由拖动裁剪。
Format Picture 在一个对话框中设置全部七项调整。

对于嵌入的 PNG、JPEG、GIF 或 TIFF，**自动平衡**会测量可见裁剪区域的亮度，并按不透明度
对像素加权。它将第 1 到第 99 百分位的范围拟合到查看器的亮度和对比度
控件，并写入这两个单元格。原始图像仍可用于手动调整。
这种近似没有与 Visio 的自动平衡进行独立测量。

**压缩**以图片完整显示大小提供 330、220、150 和 96 ppi，并考虑
图纸比例。它保留原始格式、PNG 透明度和已裁剪的区域。
它会拒绝共享的媒体部件以及不会减小图像大小的替换。其他图片格式
不在这两个命令的范围内。`edit-picture-raster.test.ts` 检查包的更改，
`e2e/visio/picture-adjustments.spec.ts` 在全部六个演示中检查这两个命令的撤销、重做和重新打开。

容器格式：“边距”写入 `User.msvSDContainerMargin`（英寸），“自动调整大小”写入
`User.msvSDContainerResize`（0 为不自动调整大小，1 为按需扩展，2 为始终适应内容），
“锁定容器”写入 `User.msvSDContainerLocked`（BOOL）。Visio 16 通过 `ContainerProperties`
（`ResizeAsNeeded`、`LockMembership`、`FitToContents`）报告相同的单元格。被锁定的
容器会拒绝成员变更，而移入或移出它的形状则不会对其产生影响。
“适应内容”现在无论调整大小模式如何都取成员的边框，因此它会收缩一个
按需扩展的容器；边距和标题余量与扩展后的适应结果一致。

“大小”组（形状、图片和容器格式）中的宽度和高度框通过
与“大小和位置”相同的核心调整大小来提交。

未对照 Visio 的库验证：预设百分比和“边距”标签（无、
窄、正常、宽）是编辑器自行选择的，图片裁剪仅通过单元格往返检查，
没有通过渲染检查。de/es/fr/zh-CN 的字符串尚未经过审核。

## 组与选区的调整大小，2026-10-30 {#group-and-selection-resize-2026-10-30}

- **组的调整大小** 会缩放嵌套的组（递归地，每个组相对于其自己的新大小）以及
  旋转或翻转的成员。通过 COM 驱动 Visio 16 处理由普通矩形、30 度矩形、
  90 度矩形和 FlipY 矩形组成的组（其中一对位于嵌套组中），它按
  `W' = W(cos^2 sx + sin^2 sy)` 和 `H' = H(sin^2 sx + cos^2 sy)` 计算成员的本地大小，销钉按 `sx` 和 `sy` 缩放；
  它将这些保存为 `Sheet.N!Width*a+Sheet.N!Height*b` 公式。核心写出相同的公式，
  并保留已遵循该姿态的原有公式。`edit-group-resize-native.test.ts` 断言
  Visio 回读的每个成员单元格（`__fixtures__/group-nested-rotated.*`）。
- **选区的调整大小** 支持组、旋转和翻转的形状（在页面轴上采用相同的余弦平方规则，
  依据已保存的变换；角度不变）、带有已粘合连接线的形状（核心
  按每条命令重新布线）以及位于未锁定图层上的分层形状（`edit.ts` 对任何调用方都拒绝
  已锁定的图层）。对自由多选所用的规则，是将 Visio 的组规则类推应用；
  它没有单独测量过。
- **仍被拒绝：** 参见下文“通过组和模具成员粘合，2026-10-31”。

## 平行连接线间距 {#parallel-connector-spacing}

“页面设置”>Layout and Routing 保存 Separate（LineAdjustFrom）以及水平和
垂直的线间距（LineToLineX 和 LineToLineY，以图纸英寸计）。下一次绘制或重新路由会使用它们，
还会读取 Visio 为页面保存的 Overlap（LineAdjustTo）、路由样式、通道大小和块大小；对话框不提供这些设置。

模具中的直角连接线随后位于 Visio 16 放置它们的位置。整形状粘合沿相对的两侧滑动，旋转的形状也是如此。
连到相同连接点的第二条线会绕过另一侧。会重叠的折弯各有自己的通道，
两端自由的线会绕过路径上可放置的形状。已有的线保持不动，而 Visio 会移动其中一些；其余未完成的部分见
[清单](https://github.com/ChristopherVR/ooxml/blob/main/docs/project/parity-checklist.md)。

`connector-lanes.test.ts` 重放在 Visio 16 中记录的 549 个绘图中的 541 个。
`edit-connector-spacing.test.ts` 在绘制平行线后检查保存的路径和粘合，并将拖动预览与移动结果进行比较。
`viewer-page-setup.test.ts` 检查撤销和重做。Layout and Routing 浏览器测试会保存并重新打开这些设置。

## 通过组和模具成员粘合，2026-10-31 {#glue-through-groups-and-stencil-members-2026-10-31}

- **嵌套粘合。** Visio 16（COM）处理由两个矩形组成的组，其中一个动态连接线粘合到
  一个成员：组 PinX +3 使连接线起点位于 (5.5, 4)；Width x1.5 和 Height x2 绕
  中心销钉时位于 (5.0, 4.5)；Angle 0.5 rad 时位于 (5.1836, 3.9204)；自由端保持在 (8, 6.5)。
  核心现在会为任意深度的粘合目标组合组链的变换，用
  现有的路由器重新布线，并给出相同的数值（`edit-group-glue-native.test.ts`、
  `__fixtures__/group-glued-connector.vsdx`）。
- **整组粘合。** Connector 和 AutoConnect 可以以本地组的对齐框为目标。
  粘合到 PinX 或 PinY 的连接线会在移动、锚定调整大小和旋转时跟随该组。
  `edit-group-glue-native.test.ts` 将夹具的连接线重新指向该组，
  并对照框的几何检查预览、保存的端点和重新打开后的 Connect 行。
  这些直接粘合情形没有独立的 Visio 测量。`ui/auto-connect.test.ts`
  涵盖创建指向本地组的新线以及移动该组。
- **本地组上的固定点。** 用 Connection Point 工具单击某个成员，会向顶层组添加一个
  点。该点保持在组宽度和高度的相同比例位置。
  `e2e/visio/connectors.spec.ts` 中的浏览器测试会绘制到该点并检查撤销和
  重做。`edit-group-glue-native.test.ts` 将夹具重新指向新点，并检查移动、调整大小、
  四分之一圈旋转、重新编号和删除后保存的端点。另一个读取同一点的公式
  仍会阻止调整大小。这些情形使用计算得出的预期值。
- **旋转的粘合目标。** 在 1.5 x 2 的框上旋转 0.5 rad，以及在 2 x 0.75 的框上旋转 30 度
  （较早记录的情况）时，COM 显示粘合端位于穿过中心的水平线或垂直线与
  相对一侧的交点，或者当该线从相邻一侧穿出时位于该侧的中点。核心对任何不在页面轴上的形状采用该规则
  （此前它使用旋转后那一侧的中点，只与 30 度的情况相符）。未建模：在 1.2 rad 时，Visio 还会
  沿该侧滑动该端点到另一端的坐标。
- **模具成员和分层的组成员。** Visio 16：由模具 Rectangle 实例和位于图层 L1 上的
  矩形组成的组，经 x1.5 乘 x2 调整大小后，会给出成员销钉、大小和粘合的连接线端点，
  见 `edit-group-stencil-resize-native.test.ts`。核心将模具成员的 PinX、PinY、
  Width 和 Height 写成 `Sheet.N!Width*k` 公式，通过实例写入器刷新继承的几何和连接
  缓存，并对任何成员拒绝已锁定的图层。
- **选区。** 多选可以包含模具实例（每个按
  单实例路径调整大小和移动；所得姿态事后加以验证，并未对照 Visio 测量）以及
  两端都粘合在选区内的连接线（它们随形状重新布线；
  不平移）。
- **组内的连接线。** 连接到两个同级形状的动态连接线会留在
  组内。移动组会保留本地路径。旋转和调整大小时，编辑器在页面上变换后的成员之间
  路由，然后将所有顶点转换到组的坐标系。
  旋转矩形上的浮动端可以在穿过其中心的射线上与相邻边相接。
  `scripts/office/visio/record-visio-group-connector.ps1` 记录用 AutoConnect 绘制的图纸。
  Visio 16 在平移、0.5 弧度旋转以及以中心调整为 7 乘 4 英寸之后重新打开了编辑后的文件。
  三个文件都保留了两处连接。端点、折点和文本固定点与原生
  结果相符，误差在 0.000001 英寸以内。`edit-group-connector.test.ts` 使用捕获的页面和单元格读数。
  其他角度、障碍物布局和连接线样式没有这样的测量。
- **其余限制。** Group 和 Ungroup 无法为连接线更换父级。包含其他
  线、自由端、外部粘合源或组母版实例的组仍可能阻止编辑，
  组大小以外的姿态公式的模具成员也是如此。选区中的连接线
  仍需要两端都粘合在选区内。

## 数据连接、键与图形位置，2026-10-30 {#data-connections-keys-and-graphic-placement-2026-10-30}

- **数据连接。** Visio 16（只读 COM，对 CSV 执行 `DataRecordsets.Add`）会写入
  `visio/data/connections.xml`（`DataConnections`、`DataConnection ID ConnectionString Timeout`），
  由文档以 `.../relationships/connections` 关联，内容类型为
  `application/vnd.ms-visio.connections+xml`，而 `DataRecordSet` 带有 `ConnectionID`、
  `Command` 和 `RowOrder`。导入现在会写出相同的部件（`data-connections.ts`），字符串相同的记录集共用一个
  连接，并在最后一个记录集被删除时一并删除该连接。
  浏览器只知道文件名，因此 `Data Source` 就是该名称（CSV 文件夹则为 `.`），而不是
  路径；必须让 Visio 指向该文件。Visio 是否接受我们的连接，尚未
  验证。
- **主键。** Visio 16 中的 `SetPrimaryKey(2, ["ID"])` 会在 `DataColumns` 之后写入 `<PrimaryKey ColumnNameID="ID"/>`
  并去掉 `RowOrder`。自定义导入会采用一个唯一标识符列，
  并写出相同内容；解析器会读取它。
- **按键刷新。** `matchRefreshedRows` 按键文本（没有键时按
  位置）把每个旧行映射到刷新后的行；已链接的形状跟随其行，更新其值，而
  行已不存在的形状保留其值并取消链接。`visioRefreshReport` 告诉用户
  匹配了多少、哪些形状失去了它们的行，以及有多少新行。缺少
  键列的刷新表会被拒绝。
- **链接数据。** “数据”选项卡命令会打开“外部数据”窗口（通过拖动、通过选中
  行以及通过键列进行链接此前已存在），在没有记录集时先执行导入。
- **位置、配置、自动间距。** 生成的图形会在其标记行（提示和格式）中记住其字段、位置和
  解析后的范围。“位置”会在所有者周围八个位置之一重绘其图形，“配置”会用这些值重新打开“数据图形”对话框，
  而“自动间距”会堆叠共享同一位置的图形。图形仍是单独的带标记形状，而不是
  Visio 数据图形母版，因此其位置是本查看器自己的。
- **仍未完成。** Visio 数据图形母版（参见下文的 Data Visualizer 条目）。

## Data Visualizer、数据图形字段与高级数据图形，2026-10-30 {#data-visualizer-data-graphic-fields-and-advanced-data-graphics-2026-10-30}

- **Data Visualizer。** “数据 > Data Visualizer > 基本流程图或跨职能流程图”读取
  本地 CSV 或工作簿（第一个工作表，标题行），列为 Process Step ID、Description、
  Next Step ID、Connector Label、Shape Type 和 Function（可下载模板 CSV）。
  Next Step ID 和 Connector Label 接受按位置匹配的逗号分隔列表。Shape Type 映射
  到基本流程图母版（Process、Start、End、Decision、Subprocess、Data、Document 等）；
  未知类型按 Process 绘制并给出报告。各步骤是带有已粘合
  连接线的模具实例，每一列都作为形状数据；跨职能的变体根据
  Function 构建泳道。“刷新图表”会根据编辑后的表重绘生成的形状（保留的步骤
  保持其位置；新步骤放在其前驱之下）；用户添加的形状会保留。
  未对照 Visio 自己的 Data Visualizer 输出验证，后者是在线服务。连接线
  标签是文本框（此处连接线没有文本块），并不跟随连接线。
  生成的形状以隐藏的 `_ooxmlVisualizer` 行标记。没有显式大小的页面
  不会因宽图表而被放大。
- **数据图形字段。** 一个窗格列出所选形状可见的形状数据字段；勾选
  则将该字段显示为文本标注，清除则移除该标注。
- **高级数据图形。** “编辑数据图形”列出形状的项目（文本标注、数据条、
  图标集、按值着色，各自带有字段和位置），并可添加、编辑或删除它们。形状
  现在可以为不同字段持有同一类型的多个项目；共享同一位置的项目会堆叠。
- **未完成。** 写出真正的 Visio 数据图形母版：未尝试（未运行 Visio 来
  捕获其输出），因此图形仍是单独的带标记形状。

## PDF 导出选项与嵌入字体，2026-10-30 {#pdf-export-options-and-embedded-fonts-2026-10-30}

- **发布选项。** “文件 > 导出 > PDF”有“页面”（全部、当前页、前景页面的页面范围），
  并在之后保持“导出”页打开，附带逐页报告：矢量或
  图片（及原因）、每页丢失了什么、已嵌入的字体和被拒绝的字体。
- **渐变、阴影、发光。** 线性和径向渐变是 PDF 的轴向和径向着色
  （拼接指数函数，遵循边界框单位和 `gradientTransform`，在
  填充的剪裁内用 `sh` 绘制）。亮度蒙版中匹配的灰度着色
  会保留逐色标透明度，包括渐变变换（`viewer-pdf.test.ts`）。
  受支持的模糊阴影是带软蒙版的图像。
  自 2026-12-22 起（`pdf-svg-effects.test.ts`），
  渐变轮廓是沿描边的着色图案，当其色标不透明度不同时透过蒙版显示；发光是
  加宽形状的模糊图像；倒影通过亮度蒙版淡出（其模糊是
  一张图片）；柔化边缘是覆盖在矢量形状上的模糊蒙版。组的发光也是
  一张图像（`pdf-copies.ts`）。写入器没有其轮廓的内容（图片周围的发光、标准字体文本周围的发光、
  它们的模糊倒影，以及带柔化边缘的自定义图案），由浏览器
  绘制成同等细节的图像（图案为每英寸 200 像素），每页最多 200 个效果（`pdf-effect-pictures.ts`）。超出该数量、图片与所提供字体的文本相邻，
  以及浏览器什么也没绘制时，会简化处理并在报告中说明。
- **图案填充。** PDF 以每次重复六个点重复 Visio 的 8 × 8 PNG 图块，包括
  其透明度和与页面对齐的轴。周围的路径保持矢量，文本保持
  可选择（`render-fill-pattern.test.ts`）。由多个三角形构成的区域渐变
  以及导出器无法解码的图案仍需要图片页。
- **嵌入字体。** `fonts` 选项（每个绑定，以及 `visio-viewer.fonts`）接受宿主提供的字体
  文件；字节条目（以及 `data:`/`blob:` URL 条目）在此处嵌入，
  同样的字体会在已加载图纸的文本首次排版之前注册用于显示，也会注册
  到“文件 > 打印”框架中，使屏幕、打印输出和 PDF 使用同一种字体。较旧的
  `visio-viewer.pdfFonts`（已弃用，仅用于 PDF）仍会在它们之后添加 TrueType 文件。匹配
  字体族中的文本（以及任何超出 WinAnsi 但由所提供字体覆盖的文本）会写成
  子集 Type0/CIDFontType2 字体，使用顺序 CID、来自字体的 `/W` 宽度以及 ToUnicode
  CMap，因此仍可选中。子集化器（`core/text/truetype`）会重新编号字形、重写
  复合组件并丢弃 hinting；`fsType` 受限或
  禁止子集化许可的 TrueType 字体会被拒绝并给出报告。带有 CFF 轮廓的 OpenType 字体会整体嵌入；
  以 CID 寻址的字体（许多东亚字体如此）只嵌入用到的字形。已用 `pypdf` 文本提取和
  `pymupdf` 渲染 Arial 子集进行检查（拉丁文、减号、希腊文、西里尔文）。不捆绑任何内容。
  仍未完成：XPS、发光模糊、柔化边缘和倒影。
- **压缩流，2026-10-30。** 写入器生成的每个流都是 Flate（`/FlateDecode`）：
  字体文件（`/Length1` 仍为未压缩大小）、ToUnicode、页面内容和原始
  图片。已带有过滤器（Flate 或 JPEG）的图片按原样写入。
  deflate 是 `ooxml-core/opc` 中的 `zlibCompress`（核心已经随附的 `fflate`）。
- **文件后台视图使用显示语言，2026-10-30。** 各页面、磁贴、PDF 选项
  面板、导出报告和后台视图的状态消息与功能区使用相同的字典
  （`locales/*-backstage.ts`）。仍为英文：导航中通过 shadow 渲染的 Lit 元素
  （账户、在线状态、打印预览控件）以及核心写出的逐页降级说明。

## Visio 创建的图表上的泳道编辑，2026-10-30 {#lane-edits-on-visio-built-charts-2026-10-30}

- **Visio 创建的图表支持泳道编辑。** 框架、Swimlane List、Phase List、泳道和
  分隔符通过其母版识别（CFF Container、Swimlane List、Phase List、Swimlane、
  Separator）。“插入泳道”会复制相邻的泳道（新的 ID 和 GUID，相同的母版），“删除
  泳道”会移除它及其连接，“调整大小”会重新堆叠。`cff-recalc.ts` 用编辑器的解释器
  根据母版的公式重新计算母版实例的缓存值；在
  原生固定样例上，它重现了 Visio 写出的每个缓存（零差异），并且对
  任何无法求值的单元格（主题、颜色、文本度量）保留其缓存。Visio 的框架
  在泳道上方保留的标题区域会被保留。Visio 16 打开了编辑后的文件，并按 Swimlane List 的顺序报告了容器、
  两个列表和新泳道。
- **竖向起点。** “文件 > 新建”提供“跨职能流程图（竖向）”。
- **加载。** 中心位于某泳道内的形状会在模型中加入该泳道的成员；列表顺序
  不受影响。已保存的部件不变。
- **仍未完成。** 编辑器创建的图表不是 Visio 隐藏母版的实例；Visio 创建的图表的阶段、
  选项和方向会被拒绝；母版标题弧线
  （`_ELLIPSE_*`）和页面级 `DEPENDSON` 公式不会被求值，因此它们的缓存保持不变。
  通过 COM 在固定样例上设置泳道高度会使 Visio 的 CFF 加载项挂起，因此除已保存的缓存之外，
  没有使用实时重新计算的参照。

## 原生跨职能流程图，2026-10-30 {#native-cross-functional-flowcharts-2026-10-30}

- **Visio 的结构。** `create-swimlanes` 现在写出 Visio 16 根据其自己的
  跨职能模板构建的内容（通过 COM 读取）：一个 CFF Container 框架，其中包含一个 Phase List 和
  一个 Swimlane List（`msvStructureType` List、`msvSDListDirection`、类别），泳道作为列表
  成员，分隔符作为 Phase List 成员，全部通过 `Relationships` 公式相互关联。
  对于我们的文件，Visio 的 `ContainerProperties` 和 `GetListMembers` 会报告容器、两个列表、泳道
  顺序和分隔符。列表、泳道和框架是普通形状，
  其行为直接单元格：不写入 Visio 的隐藏 CFF 母版（因此也不写入它的加载项，该加载项负责插入泳道并
  处理放置），而 Visio 创建的图表的母版组泳道会被读取并
  纳入规划，但会被泳道编辑拒绝。
- **更正了关系编号。** 容器到成员的类型为 1，成员到容器
  为 4（列表成员 2 和 5，同级列表 11）；编辑器此前把它们弄反了。更早保存的文件
  仍可读取。
- **方向、阶段标签、页面扩展、一个撤销步骤。** “方向 > 横向或竖向”
  会使图表转向（泳道保持其大小，形状被带到镜像的位置，条形随之转向）；
  分隔符带有阶段名称，Phase List 保持其顺序；页面随框架在同一批次中向右
  和向上扩展；删除带有模具形状的泳道是一个批次。
  普通容器流程图在首次编辑时会被转换为列表。
- **观察所得。** 加载时 Visio 会把列表之下的形状加入该列表的成员；对
  列表顺序无害，但并非 Visio 自己保存的样子。

## 组织结构图类型、连接点粘合与 Belt 调整大小，2026-10-31 {#org-chart-types-connection-point-glue-and-belt-resize-2026-10-31}

- **类型更改。** 对没有下属的 Position Belt 执行“组织结构图 > 下属”，现在会
  将其替换为 Manager Belt 母版的实例（`ui/org-chart-belt.ts`）：新
  实例放在旧实例所在位置，沿用其文本和五个组织结构形状数据行，
  粘合到旧形状的每条连接线都改为粘合到新形状（保留其连接
  点），树以新的 id 重新布局，旧形状最后删除，全部在
  一个撤销步骤中完成。该职位的形状 id 会改变。同事总是 Position Belt（助理的同事则是
  Assistant Belt），助理绝不会使其经理晋升。
- **通过 COM 读取。** 从 ORGCH_M.VSTX 放置的 Executive Belt 经
  `Shape.CellsSRC(7, row, 0)` 粘合到 Position Belt 后，两者名称保持不变，并将粘合记录为 FromCell BeginX ToCell
  `Connections.Bottom.X` 以及 FromCell EndX ToCell `Connections.Top.X`（ShapeRouteStyle 3）。
- **粘合。** 汇报线现在粘合到经理的 Bottom（Connection 行 3）和
  下属的 Top（行 0），写成 `PAR(PNT(Sheet.N!Connections.X4,...))`，
  ToCell 为 `Connections.X4` / `Connections.X1`，Visio 将这些行命名为
  （`Connections.Bottom.X`）。Belt 母版为其 Connection 行命名（Top、Left、Right、
  Bottom、Float）并且不给它们 IX；引擎现在按位置为这类行编号
  （`edit-stencil-connector.ts`），粘合到这些行需要这样做。被移动的职位使其
  线条保持在相同的点上（现有的跟随并重新布线，由测试覆盖）。
- **在 Visio 中的观察（2026-12-29）。** 在 Visio 组织结构图向导生成、加载项正在运行的图表中，失去最后一名下属的
  Manager Belt 保持不变，通过粘合线条获得下属的 Position Belt 也保持不变，与此处一致。助理的线条连接到其
  Left 点；当助理位于经理左侧时连接到 Right 点。
- **调整大小。** Belt 母版实例可以调整大小。实例重新计算会保留度量形状自身文本的单元格（`TEXTHEIGHT(TheText,TxtWidth)`）的
  已保存值，并且编辑之后的文本大小处理会像其他按文本调整大小的形状一样对其进行度量；由
  此类值得出的数据单元格会保留其缓存。需要三条单位规则：LineWeight 和
  Img* 单元格是长度，而公式以长度字面量开头
  （`5MM*DropOnPageScale`）的无标记 User 单元格也是长度。通过 COM 读取：调整大小后的 Position Belt
  （2 x 1.2 in）与 Visio 16 以同样方式调整大小的 Position Belt 在 80 个单元格中有 76 个匹配（
  其余三个是位置和文本高度，Visio 是对空形状度量的）；
  第四个，即照片框的 PinY，相差 0.0035 in，因为样式继承的
  线条粗细是从已保存的缓存读取的。职位的字体是主题的字体，编辑器
  不对其进行度量，因此文本高度保留其已保存的值（诊断
  `edit-text-size-kept`）。

## 组织结构图母版、导入与数据文本，2026-10-30 {#org-chart-masters-import-and-data-text-2026-10-30}

- **母版。** 职位是 Visio 的 Executive Belt、Manager Belt、Position Belt 或
  Assistant Belt 母版的实例，汇报线是 Organization Chart 模具的 Dynamic
  connector 的实例。这五个母版（连同其样式和照片占位符）从
  ORGCH_M.VSTX 复制到 `org-chart-stencil-data.ts`（`scripts/office/visio/gen-visio-org-stencil.mjs`），并在首次放置时
  加入图纸的母版，保留每个 UniqueID 和 BaseID，因此文档模具
  会像 Visio 那样列出它们。通过 COM 读取：Visio 16 打开了模板、添加了
  助理和下属的图表、删除了一个职位的图表以及十二人导入的图表，
  列出了所有母版及 Visio 的 UniqueID，读取了每个职位的 Name、Title 和 ShapeType（0、1、2、5），
  每个职位上的文本，以及每条连接线的两端都已粘合（`Connects.Count` 2）。带有图片的母版
  会连同图片一起复制（共用一个 `visio/media/image1.jpeg`）。对母版的唯一改动：
  根组上的 `DisplayMode` 2，即 Visio 的 Normal 样式给它的值，这样在 Normal 样式是我们自己的图纸中，
  职位的文本会绘制在其照片和 belt 之前。
- **助理。** 位于经理汇报线旁，在经理所在行与其下属所在行之间的专属带中（
  下面各行腾出空间）；线从经理处落下并从助理的一侧进入。
  布局现在是整齐的树（每位经理位于其下属之上，每层一行，
  同级保持其顺序）。
- **导入。** “组织结构图 > 导入组织结构图”（也位于“数据”选项卡）通过
  “数据”选项卡的读取器读取 CSV 或 Excel 工作表：Name、Title 和 Reports To 列（经理的姓名，
  有 ID 列时则为 ID），可选的 Department、Telephone、E-Mail 和 Type（Assistant）。最高层是 Executive
  Belt，有下属的人是 Manager Belt，其余是 Position Belt；图表放在
  页面现有内容的右侧，没有任何粘合内容时页面会扩展，一个撤销步骤。
- **文本与数据。** 职位的文本是其 Name，然后是其 Title；“定义形状数据”
  对话框会在任一行更改时重写它。
- **删除。** 对单个职位按 Delete 键即为“删除职位”：一个批次，一个撤销步骤
  （先放置并粘合新连接线，最后删除旧连接线和职位）。
- **为此所需的引擎改动。** 组实例注册为粘合目标；Org Chart
  连接线（没有 TextPosition 控点，路由样式 3）是由编辑器布局的动态连接线，
  将经理的底部连接到下属的顶部；组母版的照片不再
  阻止移动该组；带图片的母版会被导入；放置批次中的页面编辑先运行。
- **未完成。** 调整职位大小（母版的文本高度公式不会被求值）、当职位获得下属时的类型
  更改、目录导入、向导的选项；Visio 自己的
  重新布线未运行：它的连接线粘合到 Top 和 Bottom 连接点，而我们的粘合到
  整个形状，因此职位移动时 Visio 会重新为它们布线。

## 组织结构图与模板缩略图，2026-10-30 {#org-chart-and-template-thumbnails-2026-10-30}

- **职位数据。** Organization Chart 的职位带有 Visio 组织结构图的形状数据行
  （Department、Telephone、Name、Title、Email，标签为 E-Mail），其行名称和顺序取自
  Executive、Manager、Position 和 Assistant Belt 母版，通过 COM 从 ORGCH_M.VSTX 读取。
  Visio 16 打开了添加了下属的生成图表，读取到每个
  职位上的全部 5 行，并且每条连接线的两端都粘合到了正确的职位（只读）。
- **“组织结构图”选项卡。** 上下文选项卡，在选中职位时位于格式选项卡旁：下属、
  同事和助理（一条已粘合的连接线、形状数据行和一次树的重新布局，同属一个撤销
  步骤）、删除职位（其连接线一并删除，其下属加入其经理）以及布局（几何区域的
  层次布局）。当时职位是普通矩形；上一节已将其取代。
- **模板缩略图。** 每个“新建”磁贴显示由查看器的页面渲染器绘制的模板
  （模板经构建、解析并导出为静态 SVG），而不是存储的图片。

## 对等第二波，2026-10-30 {#parity-wave-two-2026-10-30}

目标现在是当前的 Microsoft 365 Visio。尚未完成的部分见 `docs/project/parity-checklist.md`。

- **跨职能流程图。** 六个泳道编辑（`create-swimlanes`、`insert-swimlane`、
  `delete-swimlane`、`resize-swimlane`、`insert-separator`、`set-swimlane-options`）建立在一个纯
  堆叠函数（`swimlane-stack.ts`）之上，该函数由核心和 UI 规划器共享，另有位于格式选项卡旁的上下文
  “跨职能流程图”选项卡。Visio 16 通过 COM 以只读方式打开了生成的模板和
  一个编辑后的文件，无需修复，并将框架和泳道报告为
  容器。Visio 自己的 CFF 模板（只读）使用隐藏的 CFF Container、Swimlane List 和
  Phase List 母版，并带有 `DEPENDSON` 列表关系；我们写出的是普通容器，因此 Visio 的
  泳道命令不识别我们的容器。移动模具容器成员不再触发
  页面依赖保护：`SUM(DEPENDSON(...))` Relationships 公式不读取任何成员单元格。
- **Visio 保存的连接线。** 通过 COM 在 Visio 中绘制的图纸（粘合、AutoConnect、交叉、
  自由端）是固定样例；在移动形状、重新粘合和拖动端点之后，核心的连接线
  端点位置与 Visio 自己的一致（`edit-connector-visio-native.test.ts`）。AutoConnect 的
  `ToCell="PinY"` 整个形状粘合现在被接受。
- **上下文选项卡。** “图片格式”、“容器格式”（适应内容、选择内容、解散）
  和“图表设计”（编辑图表、编辑数据、设置图表格式）与“形状格式”共用一套机制。
- **主题方案。** 字体、效果和连接线可单独应用，并且每个子菜单都会标出
  当前方案。带主题的文本使用主题的次要字体，与 Visio 16 通过 COM 对内置主题的做法一致。
  内置主题在 Visio 自己的扩展中携带字体方案 ID，并且现在每个都
  定义了一个主题效果，因此带主题页面上的快速样式形状可以显示它。
- **矢量 PDF。** 页面由静态 SVG 导出转换而来：路径、虚线、箭头、
  矩形剪裁、图片和标准字体文本，可被 `pypdf`（严格模式）解析，并可被
  `pdftotext` 提取。降级的效果和图片回退会逐页报告。

## 对等波，2026-10-30 {#parity-wave-2026-10-30}

六项增量一起落地；每项尚未完成的部分见
`docs/project/parity-checklist.md`。

- **包类型。** `.vsdm`、`.vstx` 和 `.vstm` 作为图纸打开，`.vssm` 用于其母版。编辑
  会逐字节保留已声明的 VBA 项目、其关系和内容类型，并且从不
  运行它；模板会保存为同类型的图纸（`TEMPLATE_SAVED_AS_DRAWING`）；
  标准签名（`_xmlsignatures/`，根源关系）会连同
  `SIGNATURE_REMOVED` 一起移除。移除通过有界的包读取器读取部件，因此先适用输入
  限制。其他位置的签名关系，或未声明的 VBA 项目，仍会拒绝
  编辑。未对编辑后的 `.vsdm` 做原生检查。
- **新模板。** 空白绘图、基本流程图、跨职能流程图和基本
  组织结构图使用现有的写入器和内置母版生成。Visio 16
  通过 COM 打开了这三个文件，没有出现修复提示，形状数量符合预期（9、14、
  11）。泳道是容器内的普通形状，而不是 Visio 的泳道母版。
- **主题颜色。** “设计 > 变体 > 更多 > 颜色”会写入 `ColorSchemeIndex`（以及
  变体和颜色缓存），并保留效果、连接线和字体的选择。Visio 16
  打开了应用 Ember 颜色的 Harbor 图纸，并保留 1004/1002/1002/1002；Visio 随后是否
  在快速样式形状上绘制 Ember 未被观察到（该样本使用显式填充）。
- **“形状格式”选项卡。** 上下文选项卡，在选中形状时显示，包含形状样式、艺术字
  样式（禁用并给出原因）、排列和大小。其控件是复用的“开始”构建器，
  其状态镜像自“开始”（`viewer-contextual-tabs.ts`）。只引用某条命令一次的浏览器规格
  现在限定在非上下文选项卡内。
- **页面选项卡拖动。** 带阈值的指针拖动、插入标记和 Escape，通过
  现有的 `reorder-page` 编辑（一个撤销步骤）；背景页面只能在彼此之间移动。该
  拖动与 Excel 的工作表选项卡共享（`src/ui/src/chrome/tab-drag.ts`）。
- **InfiniteLine。** 绘制为开放描边，并经过每个祖先
  变换剪裁到页面。模具预览使用母版自己的页面边界，页面
  尺寸缺失时使用本地形状框。一个合成的 Visio 16 固定样例涵盖斜线、水平线和垂直
  线；核心测试还涵盖变换后的组和独立的母版边界，并且全部六个
  浏览器绑定都检查所绘制的预览（`stencil-infinite-line.spec.ts`）。

## 按比例调整大小，2026-10-30 {#proportional-resizing-2026-10-30}

现在拖动角点手柄会保持形状的比例，按住 Shift 则在每个手柄上
保持比例，这与 Microsoft 的
[调整大小指南](https://support.microsoft.com/en-us/visio/resize-a-shape)中针对
Visio 的描述一致。变化更大的那个轴决定缩放；按住 Shift 拖动边手柄时，会围绕其中心（锚点 0.5）
放大另一个轴。同一规则适用于多选的外围
矩形以及扁平的本地组。该比例在 1/16 英寸
最小值下仍然保持。
不按 Shift 的边手柄仍然只改变一个维度。该规则位于核心
（`src/core/visio/ui/shape-resize.ts` 中的 `visioResizeKeepsProportions`、`visioProportionalSize`），
因此每个绑定都从共享的查看器元素获得它。

未确立：对该手势本身的原生比较（COM 无法驱动手柄
拖动，并且这里不允许向可见的 Visio 发送按键）、调整大小期间的 Ctrl 和
Alt，以及调整大小的对齐或大小匹配提示。

验证：Visio 核心 UI 测试（270 项）和 Visio UI 测试（1,329 项）通过，并且
调整大小、选区调整大小、组调整大小、模具和移动端的浏览器规格在
全部六个演示中通过（26 项测试）。

## 扁平本地组的调整大小，2026-10-28 {#flat-local-group-resizing-2026-10-28}

选中的扁平本地组现在有八个调整大小手柄。其普通的、
与轴对齐的成员可以随组一起缩放，也可以在其
位置缩放的同时保持大小，依据恒定的本地 ResizeMode 值（0 继承、1
重新定位、2 缩放）。父级可以被旋转或镜像；偏离中心的本地
销钉、镜像的成员和绘图比例都会保留。手势会预览一个
框架而不改变源，然后提交一个可撤销的事务。

写入器复用现有的锚定调整大小几何和公式求值器。
字面量的成员变换会获得按比例的父级公式。仅当求值证明了所请求的最终
姿态时，才保留已编写和受保护的公式。同样的证明会检查大小、位置和纵横比
锁定以及受影响的缓存。包和样式依赖检查包括子项写入，即使缩放
公式尚不存在，也包括在同一事务早些时候创建的组。

该子集不包括嵌套组、旋转的成员、模具成员、粘合、
图层成员关系、不受支持的公式以及非默认的页面级 ResizeMode。
无锚点的组调整大小、组翻转以及多选中的组调整大小
仍不受支持。通用的 Visio 组语义和原生桌面验收
仍未完成；生成的固定样例和浏览器工作流不是对等性证据。

Microsoft 的 [ResizeMode 参考](https://learn.microsoft.com/en-us/office/client-developer/visio/resizemode-cell-shape-transform-section)
定义了此实现所用的模式值。

验证：4,256 项核心 Visio 测试通过（200 项可选跳过），1,323 项 Visio
UI 测试通过（八项可选跳过）。严格的核心、UI 和查看器类型检查、
核心/UI 构建以及改动源码的 lint/格式检查均通过。在 vanilla、React、Vue、Angular、Svelte 和 Solid 上通过了
十二个浏览器工作流，涵盖
组和多选的调整大小、取消、历史记录、保存/重新打开和
取消组合。组测试通过键盘目标选中重新打开的组，
因为边界框的中心可能是空的 SVG 空间。此次增量没有运行原生 Visio 验收、
打包使用方重跑或 `verify` 脚本。

## 多选调整大小，2026-10-28 {#multi-selection-resize-2026-10-28}

两个或更多被选中的普通的、与轴对齐的本地形状现在共享八个调整大小
手柄。拖动会将它们的大小和间距一起缩放，同时固定
对侧的选区边缘或角点。支持镜像、偏离中心的本地销钉和绘图
比例。越过对侧手柄时，公共缩放会被钳制，
以保持每个成员的最小大小，而不会引入翻转。一次拖动产生一个
源事务和一个撤销步骤；选区在撤销和重做中保持。

在框架预览期间，已保存的内容保持不变。已取消或过期的
手势会丢弃预览。受保护的成员会拒绝整个批次，并且
核心在历史记录接受结果之前检查每个承诺的最终姿态：
跨形状的公式不得在命令之后悄悄改变先前的成员。

规划和几何验证位于核心。共享 UI 绘制框架并
为全部六个绑定提交该批次。这复用了 PowerPoint 现有的共享
调整大小几何，并带有独立的逐轴最小值；没有任何算法被复制到
查看器或绑定中。

这是一个有界的编辑子集，而不是原生 Visio 对等。含有
旋转形状、本地组、模具实例、图层或已连接连接线的混合选区
不会获得多选手柄。单选行为仍按其现有的准入规则提供。
通用的组调整大小、调整大小修饰键和吸附，
以及原生多选比较仍未完成。用于此次增量的机器上
未注册 Microsoft Visio，因此生成的往返和
浏览器固定样例不能确立与桌面版的等价性。

验证：6,873 项 Visio/共享几何测试通过（200 项可选跳过），
1,343 项 Visio UI/共享交互测试通过（八项可选跳过）。核心和 UI
类型检查/构建、查看器的完整 `check`，以及包含
浏览器规格的最终类型检查均通过。主浏览器套件通过了 227 项测试（715 个可选
固定样例用例被跳过），包括全部六个演示中的新工作流；全部 36 项
框架组件浏览器测试也通过了。新的浏览器测试经过修正，
允许指针坐标取整、将保存结果与测得的预览进行比较，
并在导出源以供检查之前等待编辑工作线程。
全部九个工作区 tarball 通过了干净使用方的安装、声明和
工作线程检查，并且它们的打包浏览器使用方在全部六个
框架中通过。最后一个阶段通过 `test:packages:workspace` 运行，是在重新生成
被较早的注册表包检查移除的使用方固定样例之后进行的。

## 精确的形状拖动与共享几何，2026-10-28 {#precise-shape-dragging-and-shared-geometry-2026-10-28}

移动形状现在支持按住 Alt 绕过吸附、按住 Shift 将移动约束到
一个页面轴，以及 Alt+Shift 同时按住。修饰键在每次预览时读取，
并在释放时再次读取。受约束的拖动只在其移动轴上显示提示，
并且不会被网格或形状吸附拉离该轴。网格吸附遵循“吸附和
粘合”，与“视图 > 网格”是否可见无关。这取代了下方 2026-10-10 条目中
隐藏网格的限制。

现有的基于源的批次处理一个或多个被选中的形状、历史记录、
选区保留和保护失败。此次增量改变了形状主体的
移动；连接线端点、调整大小和旋转的修饰键保持其之前的
行为。动态网格的大小匹配、完整的吸附目标覆盖以及原生
交互等价性仍未完成。

PowerPoint 的纵横比约束辅助函数及其测试现在位于共享核心
几何中，并带有兼容的 UI 再导出。此次提取不声称
新增任何 Visio 调整大小能力。各产品当前尚未完成的差距见仓库根目录的
`docs/project/parity-checklist.md`。

验证：4,209 项 Visio/核心几何测试通过（200 项可选跳过），1,359 项共享 Visio UI/PowerPoint
交互测试通过（八项可选跳过）。
最后一次代码改动之后，最终的坐标验证和修饰键回归测试也通过了。严格的核心及两个 UI 类型检查、核心/UI 构建、改动文件的
lint/格式检查以及完整的查看器 `check` 命令均通过。主浏览器
套件通过了 221 项测试（715 个可选用例被跳过），包括全部六个演示中
更新后的工作流。36 项原生组件浏览器测试在最后一次串行
运行中通过；较早的并发运行出现过间歇性的加载、历史记录和主题失败。
这些浏览器组件是框架原生控件，而不是 Microsoft Visio 本身。
九个工作区 tarball 通过了干净使用方的安装、声明和
工作线程检查；它们的打包浏览器使用方挂载了全部六个框架，并
验证了选择、复制、剪贴板事务和已保存的工作线程编辑。
此次增量没有运行新的 Microsoft Visio 桌面参照。

## 连接线跳线格式与打印保留，2026-10-12 {#connector-jump-formatting-and-print-preservation-2026-10-12}

“页面设置”现在包含用于跳线位置、样式以及
水平/垂直方向的“布局和路由”控件。更改会作为一个可撤销的事务保存。
已保存的连接线样式和方向覆盖遵循母版继承，并在画布和 SVG 输出中
覆盖页面设置。打印快照现在保留
保持这些跳线所需的路由、粘合和页面布局信息。

原生页面样式枚举已更正：0 和 1 是弧形，2 是缺口，3 是方形，
4 到 9 是两边到七边。之前的代码将它们解释为
从零开始的样式列表，并拒绝了 9。这些映射遵循 Microsoft 的
[LineJumpStyle 参考](https://learn.microsoft.com/en-us/office/client-developer/visio/linejumpstyle-cell-page-layout-section)。

核心测试涵盖缓存/继承的覆盖、页面方向的保存/重新打开、
原生样式值，以及镜像/反转几何下的方向。UI 测试
涵盖对话框、撤销/重做和打印快照，包括没有
显式路由元数据的已粘合连接线。一项真实的 Chromium 测试涵盖新选项卡、
原生缺口值、已保存的方向、历史记录和匹配的打印几何。

连接线跳线的策略、样式和方向现在可以在“设置形状格式”中编辑。
策略渲染器与 125 个实测的 Visio 16 SVG 用例相符，包括连接线覆盖之间的
冲突。原生 Visio 重新打开了全部四个已编辑的设置。

跳线宽度现在使用已保存的水平/垂直系数、路由间距和
绘图比例，与 68 项原生 Visio 16 测量相符。“页面设置”还提供
大小百分比。另有 160 项原生观察确立了倾斜直线的
主轴大小/策略，并确认曲线连接线不带跳线。恰好 45 度的并列情形和路由时间顺序
仍然有限。

已保存的原生直线连接线在 Geometry 行中缓存跳线。受支持的普通
行现在在保存时也会刷新，而不仅是在显示时；原生重新打开/SVG 验收涵盖
已禁用的跳线、缺口、较大的弧形和反向方向。y 轴向上的 ArcTo 扫掠
映射已更正。未知的行元数据和几何公式引用会
保留其缓存并给出诊断，并且未改变的跳线设置不会重写它。
参见 `scripts/office/visio/visio-line-jump-acceptance.ps1` 以及 `src/core/visio/__fixtures__/native-line-jumps.md`
下的证据。

这些改动并未确立与原生 Visio 在视觉上的对等。下面的条目记录较早的
2026-10-10 状态；其缺失的方向/样式控件已在此处被取代。

## 线条跳线、标尺和网格、吸附和粘合以及水平图例，2026-10-10 {#line-jumps-ruler-grid-snap-glue-and-a-horizontal-legend-2026-10-10}

四条此前显示为禁用的命令现在可以使用，每条都是对图纸的一次
可撤销编辑：

- 设计 > 连接线 > 显示线条跳线。交叉的连接线会绘制
  跳线，依据页面的 LineJumpCode（无、水平线、垂直线、
  最后或最先显示）和 LineJumpStyle（弧形、缺口、方形、两边到七
  边），在屏幕上和 SVG 导出中均如此。该开关写入 LineJumpCode 1 或 0。
  没有这些单元格的页面按从 Visio 16 记录的方式，在水平线上以弧形
  跳线。
- 视图 > 显示 > 标尺和网格（该组的启动器）。标尺细分和
  零点，以及网格的间距（精细、正常、粗略、固定）、最小
  间距和原点，分别针对每个轴，保存为 PageSheet 单元格。画布网格、吸附
  到网格和标尺都遵循它们。
- 视图 > 视觉帮助 > 吸附和粘合（该组的启动器）。吸附和
  粘合是否启用，以及“吸附到”和“粘合到”列表，保存为图纸的
  DocumentSettings。
- 数据 > 插入图例 > 水平。

用这些编辑写出的图纸在 Visio 16 中打开，Visio 读回了每个
单元格和设置的保存值，并再次保存了该文件。

未匹配或近似：

- 只有可路由或已粘合的直线段连接线才会跳线或被跳过；
  曲线连接线和用线条工具绘制的线不会。跳线宽度
  是估计值（Visio 的基准大小没有文档记载），并且“最后路由的线”
  被视为最后显示的线。每条连接线的跳线单元格（ConLineJumpCode、
  ConLineJumpStyle、ConLineJumpDirX/Y）不会被读取，并且“布局和路由”
  对话框仍然没有线条跳线页。
- 可变网格在 100% 时的步长（精细、正常和粗略分别为 1/4、1/2 和 1 英寸）
  取自 Visio 的窗口。正常和粗略标尺显示细分的一半
  和四分之一，这是本编辑器的规则。
- 吸附和粘合作用于“吸附”（网格和参考线）、“粘合”以及“粘合到连接
  点”。其他选项仅为 Visio 保存，对话框中也会这样说明。
  这些位的含义遵循 Visio 的 VisSnapSettings 和 VisGlueSettings
  枚举，未逐框对照 Visio 的对话框检查。“吸附到
  网格”仍需要开启“视图 > 网格”，而 Visio 对隐藏的网格也会吸附。“视图
  > 动态网格”仍是每个查看器各自的开关，不会写入
  > DynamicGridEnabled；“高级”选项卡（吸附强度、延长线、角度）
  > 尚未构建。

仍被禁用，每项附一句简明的说明：

- 尚未构建：“审阅 > 检查辅助功能”（Visio 如何存储形状的替代
  文字没有被记录，因此没有可与之配套的真实替代文字编辑），
  “文本”对话框的“制表位”选项卡、数据图形的“位置”、“配置”和“自动间距”，
  数据图形字段、高级数据图形以及链接数据。
- 没有捆绑的数据或编解码器：“审阅 > 同义词库”和“CAD 绘图”，
  “导入规则自”。
- 在浏览器编辑器中不可能实现：SharePoint 工作流、新建窗口、全部
  重排、层叠、切换窗口、宏、加载项和墨迹。

## 模具组及其组成部分，2026-10-10 {#stencil-groups-and-their-parts-2026-10-10}

属于组的模具形状（Visio 的 Can、Cube 和 Pyramid，大多数网络和人物形状）
的编辑方式与单个模具形状相同。保存的内容是从 Visio 16 录制的
（`scripts/office/visio/record-visio-group-instance.ps1`），对 Can、Cube 和嵌套的 Pyramid
逐单元格与之一致；在此保存的文件在 Visio 中重新打开后，
每个部分仍然绑定到其母版。

- 调整大小手柄、“大小和位置”、拖动、微移、旋转和翻转都适用于
  模具组；其组成部分通过母版的公式随之变化。
- 组的填充、线条和文本格式会到达每个组成部分，与 Visio 的
  功能区一致。自行通过母版计算颜色的部分（Cube 的
  阴影面）保持其颜色。
- 在已选中的组内再次单击会选中其中一个部分：它可以接受填充、
  线条和文本格式以及自己的文本。其大小和位置仍由
  组决定。
- 带有多个顶层形状的母版从文档模具中拖放时会作为一个
  组放置，与 Visio 一致。

仍被拒绝的情形，每种都有一句简明的说明：

- 调整某个组的大小，而该组中有一个部分保留着自己的尺寸（Visio 会缩放
  这样的部分；此缩放未予复现）。该组仍可移动和旋转。
- 包含图片的组，或在页面上添加到组中的形状。
- 单独移动或调整某个部分的大小；填充其母版保护了填充的部分。
- 顶层形状被旋转或翻转的母版不会被放置。
- 文本格式只会到达已有文本的部分；Visio 还会在
  没有文本的部分上存储样式。
- 在页面上绘制的组（并非来自模具）仍可移动，但不能调整大小。

## 根据文本自动调整大小的形状，2026-10-10 {#shapes-that-size-themselves-from-their-text-2026-10-10}

大小随文本变化的形状，现在在此也会随之变化：高度为
`TEXTHEIGHT(TheText, Width)` 的文本框、宽度为 `TEXTWIDTH(TheText)` 的标签，
以及流程图形状的“随文本调整大小”。在文本编辑、字体、字号或
粗细更改、文本块更改或调整大小之后，大小及其引起的一切
（销钉、文本块、几何、连接点、
显示或隐藏“随文本调整大小”的菜单单元格）都会重新计算，
粘合到该形状的连接线也会重新布局。对于模具形状，新值会作为
母版公式的缓存保存，公式仍然有效。

从 Visio 16 录制的结果：TEXTWIDTH 是按字体自身的
前进宽度（不含 hinting 和字距调整）得出的最宽一行，加上一个空格的前进宽度
以及左右边距。TEXTHEIGHT 是每行字号的 120%
（或段落自身的行距），加上上下边距，并按给定宽度减去左右
边距折行。

针对 192 个录制字符串（Calibri、Arial 和 Segoe UI，常规和
粗体，8 到 24 pt，有边距和无边距）进行测量：每个宽度与
Visio 的相差都在 0.011 pt 以内。在 960 个折行后的高度中，948 个相等，12 个
未能确定。对于 Visio 因长标签而增大的
流程图“流程”形状，将其缩小并
重新输入标签，写入的缓存值与 Visio 写入的相同，
逐单元格一致。在此保存的四个绘图（11 pt，常规和粗体）在 Visio 中重新打开后，
高度与 Visio 自己计算的一致。

下列情形会保持保存的大小，并在编辑的诊断信息中附上说明，而不是
写入可疑的大小：

- 测量未涵盖的字体。内置：Calibri、Calibri Light、
  Arial、Segoe UI 和 Times New Roman，常规和粗体，可打印 ASCII 字符。在
  浏览器中，其他已安装的字体、斜体和其他字符使用
  浏览器的字体以 1% 的容差测量；未安装的字体
  永远不会被测量。该浏览器路径未与 Visio 比较。
- 无法确定的字体：缺失的字体单元格，或取自
  主题字体方案的字体。在未选择字体主题时使用主题字体，会解析
  为“无样式”根字体，与 Visio 一致。
- 容差（使用内置表时为 0.05%）以内的某一行恰好容纳或溢出。
- 带项目符号的段落，以及上标和下标，它们的大小由 Visio 取自字体。小型大写字母、全部大写和
  首字母大写按绘制的样子测量。
- 需要在两个文本函数之外进行更多运算的大小公式、公式读取了被调整大小的形状
  的其他形状，以及无法重新布局的粘合
  连接线。

这些行就是绘制图纸时使用的行（`layoutVisioText`），因此段落间距、缩进、制表位和换行
遵循 `scripts/office/visio/record-visio-text-lines.ps1` 的 Visio 16 录制结果
（`text-lines-native.test.ts`）。输入时，只有编辑框会增长（围绕
形状中心，或远离文本对齐的那一侧边缘）；形状在文本保存时
才采用新的大小。

## Visio 的动态连接线，2026-10-10 {#visios-dynamic-connector-2026-10-10}

Visio 自己的连接线是一个模具形状（母版实例）。此前对它或
粘合到它的形状所做的每次编辑都会被拒绝。现在它会按
Visio 保存的方式重新布局，这是用
`scripts/office/visio/record-visio-instance-connector.ps1` 从 Visio 16 录制并逐单元格比较的：

- 粘合到动态连接线的形状可以移动、调整大小和旋转，
  无论是绘制的还是来自模具的；连接线随之变化。对于
  录制的情形（水平直线段、一个折弯、垂直直线段、调整过大小和旋转过的
  形状、位于连接点上的端点），保存的连接线与 Visio 的相同。
- 连接线可以使用“设计 > 连接线”（直角、直线、曲线），
  可以移动，并显示其两个端点手柄：将端点拖离会像 Visio 那样
  取消粘合，将其放到形状或连接点上则会粘合。
- 连接线工具和自动连接会粘合到模具形状，由一个形状构成的
  模具形状会成为直角连接线绕行的障碍。
- 拖动时，使用 `PinY` 的 AutoConnect 链接会像使用 `PinX` 的链接一样
  跟随形状。两个形状都没有连接点时，浮动
  端可以沿两个相对边的共同高度对齐。
  `edit-connector-visio-native.test.ts` 对照录制的 AutoConnect 端点检查预览，
  `edit-stencil-connector.test.ts` 涵盖浮动端。
- 在 Order to delivery 示例中，移动 Pick and pack、其 Warehouse 泳道或
  整个框架后，保存并重新打开，全部 36 个连接线端点仍保持连接。
  移动框架会带上两个列表、全部五条泳道、两个分隔符和
  各步骤，图例留在原处。背景页上的标题块
  在复制标题时，也可以重用前景页所引用的形状 ID。
  这些是 `edit-master-sample.test.ts` 中的包往返测试。
- 文档模具中的动态连接线可以放置到页面上：这是
  一条两端自由的连接线，其保存方式与 Visio 保存放置的连接线相同。
- 对于录制的位置，每个端点所取的一侧与 Visio 一致：
  在相对的侧面之间直接穿过（在两个形状不水平时，
  靠近第一个形状处有一次错位），在形状重叠或
  高度几乎相接时先横向再向上或向下，否则先向上或向下再从侧面进入。
- 直线动态连接线终止于其所粘合对象的轮廓上（2026-12-29 更新）：即穿过
  形状或组中心的直线最先遇到的轮廓，若一个也遇不到则终止于中心。
  已在 Visio 16 中对 31 种形状和组做了录制（`edit-straight-glue-native.test.ts`）。曲线旁的
  圆角，或带 `PolylineTo` 的轮廓上的圆角，按直角计，因为这里不会
  把它画成圆角。
- 在端点粘合到模具形状的连接点的绘图，或带有自由端点的连接线的绘图中，
  所绘制的形状可以再次编辑；保护已保存值的
  检查不再因这两种公式而停止。

以这种方式写入的文件已在 Visio 16 中重新打开：每条连接线都保留了
其母版、粘合和路径。

仍然不同或被拒绝的情形：

- 当简单路径被阻挡时，共享的路由器会找到绕行路径。Visio
  可能会在形状的另一侧结束（在录制的绕行中，它在
  第二个形状的顶部结束，而此编辑器在其左侧结束）。
- 连接点上的端点按自由点的方式接近；Visio 会考虑
  该点所在的一侧。
- 轴对齐的动态连接线使用原生的相对侧端点以及五个控制点、
  两段的拐角曲线。十七个原生捕获涵盖了端点，十个编辑后的
  绘图可在 Visio 中重新打开。六个拐角情形的控制点和节点也一致；
  文本位置的差异在 0.0002 英寸以内。一个浏览器回归测试涵盖了两段
  拖动预览、保存以及撤销/重做。旋转的/固定的端点和其他路径保留
  通用的单三次曲线近似；不受支持的短曲线可能变为直线段。
- 自定义动态连接线可以用和、差、加倍或减半来书写相同的中点、带符号范围和本地
  固定点公式。文档模具和编辑器使用 `connector-transform.ts`
  检查 ShapeSheet 表达式。本地的中性角度
  或翻转可以保留。`edit-stencil-connector.test.ts` 将粘合的形状移过
  一个折弯和一段垂直走线，检查母版未变化，然后放下另一个实例。
  该测试使用生成的图纸。其他变换、多路径、跨越
  不同组的连接线以及不受支持的路由样式仍可能阻止重新路由。
- 可放置的形状（ObjType 1：模具形状，或任何连接线所粘合的形状）
  被移动、调整大小或旋转到直角连接线已保存的路径上时，现在
  会在同一次编辑和同一个撤销步骤中让该连接线绕过它，
  对绘制的连接线和 Visio 的动态连接线实例都是如此（2026-10-15）。
  无法重新布局的连接线（受保护的端点、依赖的
  公式）保持原样。拖动预览仍然只重绘
  粘合到被拖动形状的连接线，因此绕行在放下时才出现。
  迫使绕行的形状移开后，连接线不会重新拉直。交叉处的线条跳跃见
  上文第一节。
- 放置的连接线不会被放入 Visio 添加的“连接线”图层。
- 复制或拷贝模具连接线仍被拒绝。

## 模具形状上的整体形状命令，2026-10-10 {#whole-shape-commands-on-stencil-shapes-2026-10-10}

从模具放置的形状（母版实例）现在可以使用作用于整个形状的命令，
并且在每个命令之后仍是其母版的实例。
保存的内容是从 Visio 16 录制的（核心中的 `scripts/office/visio/record-visio-instance-shape.ps1`）；
删除、复制、置于顶层、图层分配和母版
替换都与这些录制逐单元格比较，并且检查中写入的每个文件
在 Visio 16 中重新打开后，母版、大小和
粘合都符合预期。

- 删除会移除形状，并将其母版保留在文档模具中。粘合到它的
  模具连接线（Visio 的动态连接线）
  会保持其端点位置并失去粘合，与 Visio 一致。删除这样的
  连接线同样可行。
- 复制（Ctrl+D）、拷贝、剪切和粘贴会将形状作为同一母版的
  实例复制。粘合到原形状的连接线仍留在原形状上。
- 置于顶层、置于底层以及逐层的形式适用于模具形状，
  也适用于位于模具形状、组或图片之间的绘制形状。
- 分配到图层会在模具形状上写入成员关系。
- 组合接受没有连接线粘合的模具形状。该组
  可以移动、旋转和取消组合；Visio 创建的组同样可以取消组合。
- 模具形状上的“更改形状”会列出文档模具中的其他形状，
  并使该形状成为所选形状的实例。它保留其
  位置、自有的大小（如果有）、文本、格式和图层。
- 核心会拒绝移动、调整大小或旋转锁定图层上的模具形状，
  同时该操作也会显示为灰色。

在此之前，任何在 Visio 中制作的绘图都会直接拒绝复制、拷贝、排序、
组合和新建文本框，因为每个模具母版都带有
编辑器视为不安全的公式（`SETATREF`、`SHAPETEXT`、容器
查找）。现在只会因它们可能干扰的内容而被拒绝：编辑器
不认识的函数、由文本构建的引用，或者在相关形状本身是容器时的
容器查找。

仍被拒绝的情形，并附有简明的原因：

- 组合这样的模具线条：其母版不根据线条两端计算该线条。（2026-12-28 更新：粘合到另一个组内形状的
  连接线会被组合并保留其粘合；取消组合会像 Visio 一样松开粘合到组本身的
  连接线。）（2026-12-27 更新：模具的其他线条可以组合。它们的端点成为组的点，
  其余部分由母版自己的公式重新计算；会比较前后绘制的路径，会移动的线条
  会被拒绝。Visio 保存的、将此类线条的自由端与组大小绑定的组，也可以编辑
  和取消组合。）
- 将模具形状粘贴到另一个绘图或另一个页面：剪贴板
  需要相同的母版和相同的页面设置。
- 取消组合粘合了连接线的组。（2026-12-27 更新：含有连接线的已旋转或翻转的组
  按 Visio 16 的方式取消组合，使用 `scripts/office/visio/record-visio-group-lines.ps1`
  测量：直角或曲线连接线保留其路由，其标签在路径中间保持正立，
  模具线条则由其母版公式在两端之间绘制。此类组中仍被拒绝的有：带跳线的连接线、
  折弯与页面成角度的连接线，以及本编辑器不绘制的曲线。）
- 当连接线粘合到形状的连接点、
  当粘合的连接线需要随另一种大小变化，或当形状
  手动更改了其母版的轮廓时使用“更改形状”。绘制的形状仍可更改为“基本形状”
  轮廓，而不是母版；模具形状更改为母版，而不是
  轮廓。
- 复制粘合了连接线的绘制形状。

与 Visio 的不同之处：“更改形状”保留形状的工作表 ID，而 Visio
会分配新的 ID；分组的模具形状在组中获得普通位置，
而 Visio 写入的是随组缩放它的公式；释放的
连接线保留其路由代码。

## 主题颜色公式、完整的“设置形状格式”窗格和“自定义”颜色选项卡，2026-10-10 {#theme-colour-formulas-the-full-format-shape-pane-and-the-custom-colour-tab-2026-10-10}

Visio 16 的“填充”、“线条”和“字体颜色”库中每个色板所写入的内容
均通过 UI Automation 录制，选取器现在也这样做：

- “主题颜色”色板会保存为 Visio 对已解析颜色的公式：
  基本色板为 `THEMEGUARD(THEMEVAL("AccentColor"))`，
  较浅的为 `THEMEGUARD(MSOTINT(THEMEVAL("AccentColor"),80))`，
  较深的则使用负百分比。应用主题、更改其变体或
  清除它都会像 Visio 那样重新计算页面上的这些颜色。以这种方式
  写入的文件在 Visio 16 中打开时，公式完好无损，颜色与
  Visio 计算的相同。
- 网格具有 Visio 的列（白色、黑色、浅色、深色、强调色 1 到 6）及其
  七个变体颜色的行，并带有页面主题自己的浅色和深色。没有主题的
  绘图显示 Visio 在该处显示的颜色。
- 其他颜色是 Office 的“自定义”选项卡（共享的 `office-ui-color-custom`）：
  色相和饱和度方块、亮度滑块、十六进制、红/绿/蓝以及
  色相/饱和度/亮度字段。
- “设置形状格式”任务窗格包含填充（无或纯色、颜色、透明度、
  图案和图案背景）、线条（颜色、透明度、宽度、虚线、
  线端、圆角、起始和结束箭头类型与大小）以及效果（阴影、发光、
  柔化边缘、映像）。线端、线帽和圆角是新的 `format-shape`
  属性，其保存方式与 Visio 相同。“填充和线条”以及“设置形状格式”
  对话框已移除：菜单中的“更多选项”和“选项”命令以及形状
  菜单中的“设置形状格式”会在对应的部分打开该窗格。

与 Visio 仍有不同：

- 渐变填充在窗格中列出但已禁用：渐变会被绘制，但
  没有对渐变光圈、角度或类型的编辑。复合线会被绘制，但与连接类型、棱台
  和三维旋转一样，也未提供。
- 箭头类型以编号表示（箭头 1 到箭头 45）而没有预览，填充
  图案以编号表示而没有色板。
- 选取填充颜色时，Visio 还会用 `SHADE` 公式重写 `FillBkgnd`；此编辑器
  则保持背景不变。
- “标准色”行是 Office 的，而不是 Visio 略有不同的那十种。
- 最近使用的颜色在一个查看器的会话期间保留；不会随
  绘图一起保存。
- 格式刷仍然不复制箭头和圆角。
- Excel（功能区和“设置单元格格式”）和 Word 现在使用同一个共享的颜色
  网格。PowerPoint 尚未如此：其五个框架绑定各自有
  自己的色板网格组件。

证据：`src/core/visio/theme-color-ref.test.ts`（录制的公式和
颜色、主题更改）、`edit-formatting-line-ends.test.ts`、
`src/ui/src/form/color-custom.test.ts`、`color-grid.test.ts`、
`viewer-color-menus.test.ts`、`viewer-format-pane.test.ts`，以及浏览器
工作流 `color-picker.spec.ts`、`paint-properties.spec.ts` 和
`themes-effects.spec.ts`。

## 包中的母版，2026-10-10 {#masters-in-the-package-2026-10-10}

从内置模具拖出的形状现在与它在 Visio 中一样：是绘图在自己的文档模具中
所携带母版的一个实例。

- 首次放置内置母版（基本形状、基本流程图形状、
  杂项流程图形状、箭头形状）时，会将该母版复制到
  绘图中（`masters.xml`、一个母版部件、关系和内容类型，
  在绘图没有这些时创建）；之后的放置会重用它。如果绘图
  已有同名母版，例如 Visio 自己的“流程”，则会得到
  自己母版的实例，而不是第二个母版。
- “形状”窗口中的放置和激活、快速形状、自动连接以及示例
  绘图都会添加实例。模具形状上的“更改形状”会交换其母版，
  并且如同从 Visio 录制的那样，保留位置、大小、文本、格式和
  整个形状的粘合，并按新母版重命名该形状。
- 放置的实例按 Visio 的方式命名（`Process`，然后是 `Process.7`），
  加入母版的图层（对于流程图母版，会将“流程图”图层添加到页面），
  并使页面自动调整大小。
- 连接线会粘合到放置的实例，并在其移动或调整大小时随之变化。放置的单形状
  实例在其销钉旁保留其母版的大小，作为继承的缓存，这是 Visio 为继承的单元格保存的形式；
  只有销钉的实例（如同新放置的 Visio 形状）则通过其母版读取。
- 快速形状首先列出绘图自己的母版。绘图停靠的、没有内置替代品的模具文件
  会按其文件名列出，并标为
  不可用。绘图停靠的模具是正在显示的那个；其文档
  模具折叠列出。

通过 COM（隐藏）对照 Visio 16 检查：示例以及包含
放置、调整大小、重新设置样式、连接和更改过的实例的绘图，打开时无需
修复，每个实例都绑定到其母版，文档
模具中列出的母版、名称、图层和大小均与写入的一致；Visio 再次保存的文件
可在此继续编辑，下一次放置会重用 Visio 保留的母版。Visio
会重写母版 `UniqueID` 的末尾，因此我们按该形式写入。

限制：

- 母版是此编辑器在绘图默认样式中的轮廓：没有
  图标（Visio 会绘制一个）、连接点、形状数据或控制手柄。
  放置形状的主题外观保存在实例上，而不是母版中。
- “更改形状”保留形状的 ID（Visio 会为更改后的形状赋予新的
  ID）。它提供内置形状和文档模具中的其他单形状母版，
  通过一次核心编辑完成。当连接线粘合到该形状的某个连接点时会被拒绝，
  组也会被拒绝。粘合了连接线的形状保持其显示的大小。
- 连接线不能粘合到组实例；拒绝时的提示会说明这一点。
- 示例中的方框以及从“形状”窗口添加的形状都是实例。
  它们可以像绘制的形状一样被删除、复制、拷贝、排序、组合、调整大小、设置格式
  和连接（`sample-drawing-edits.test.ts`）；这些命令在模具形状上的
  限制见下面的各节。
- 图层不会分配给组母版的子形状，锁定的
  页面图层会使放置的形状保持母版继承的成员关系。

## 内联快速样式、主题和变体，2026-10-10 {#inline-quick-styles-themes-and-variants-2026-10-10}

“开始 > 形状样式 > 快速样式”、“设计 > 主题”和“设计 > 变体”是
功能区中的一行行图块，带有打开完整库的“更多”按钮，与
Visio 一致。它们是处于内联模式的共享 `office-ui-gallery`。行中的图块
会立即应用；当页面的主题位于前几个图块之外时，“主题”行
从该主题开始，没有主题的页面则显示四个空的、
已禁用的“变体”图块。

功能区不会折叠其组，因此查看器的宽度决定图块的数量：
在 1860 px 及更宽时分别为七个、六个和四个，逐步减少到各两个，
在 760 px 及更窄时又改回带标签的下拉按钮。未能匹配的是：Visio 的
行可通过“更多”按钮上方的向上和向下箭头滚动，其“快速样式”
行显示主题的“变体样式”；此行则是第一行“主题样式”。

## 折叠功能区组和“外部数据”窗口，2026-10-10 {#collapsing-ribbon-groups-and-the-external-data-window-2026-10-10}

窗口对功能区来说太窄时，不再在滚动条下横向滚动功能区。
各组从右侧开始各自折叠为一个按钮（在“开始”上：
先折叠“编辑”，最后折叠“剪贴板”），该按钮会在弹出窗口中打开该组的命令；
按 Escape、单击其他位置或选择某个命令会将其关闭。宿主加载项
选项卡以同样的方式折叠。在 761 px 以下，改用手机布局（“工具”
展开区），不再折叠任何内容。“外部数据”窗口现在
是共享的任务窗格（带标题和关闭按钮），记录集选取器
和链接命令位于网格上方的栏中。

与 Visio 仍有不同：

- 在折叠整个组之前，Visio 会先把大命令缩小为小命令，并减少库的
  列数；此处一个组要么完整，要么是一个
  按钮。
- “开始”选项卡比 Visio 的更宽（约 1620 px，而 Visio 约为 1180 px），因此
  在 1600 px 的窗口上“编辑”已经折叠，而 Visio 仍然显示它。
- 键提示无法到达折叠组内的命令。
- “外部数据”窗口停靠在绘图下方，不能浮动、
  调整大小或停靠到其他位置。

## Office 颜色选取器和“设置形状格式”任务窗格，2026-10-10 {#office-colour-picker-and-format-shape-task-pane-2026-10-10}

“开始 > 填充”、“线条”和“字体颜色”会打开 Office 的颜色选取器（共享的
`office-ui-color-grid`），而不是简短的固定列表：主题颜色（十
列，每列是一个基本色加五个更浅和更深的变体，按 Office 的
亮度规则）、标准色、无填充或无线条、最近使用的颜色以及
其他颜色。“其他颜色”是一个带有十六进制字段以及红、绿、蓝的对话框；
自定义颜色随后会在会话期间列于每个选取器的“最近使用的颜色”下。
所选内容的当前颜色会被标出。

“形状样式”启动器会打开“设置形状格式”任务窗格，而不是对话框：
填充（无填充或纯色填充、颜色、透明度）和线条（无线条或纯色
线条、颜色、透明度、宽度、虚线类型）。它跟随所选内容，
每项更改都会立即应用，对每个选中的形状作为一次可撤销的 `format-shape` 编辑。

限制，直说如下：

- 已被顶部的一节取代：主题色板现在保存为主题
  公式，网格具有 Visio 的列，“其他颜色”有“自定义”选项卡，
  窗格具有图案、线端、线帽、圆角和效果。
- 最近使用的颜色不会随绘图保存，也不会在会话之间保留，
  并且没有“自动”字体颜色。
- 未与 Visio 逐像素比较；窗格的布局未
  对照 Visio 测量。

证据：`src/core/color/theme-palette.test.ts`（变体规则和颜色
与 Office 色板的对照）、`src/ui/src/form/color-grid.test.ts`、
`viewer-color-menus.test.ts`、`viewer-format-pane.test.ts`，以及浏览器
工作流 `e2e/visio/color-picker.spec.ts`。

## 自动连接，2026-10-10 {#autoconnect-2026-10-10}

“视图 > 视觉帮助 > 自动连接”可用，并且与 Visio 一样默认开启。使用
指针工具时，将鼠标或笔停留在顶层二维形状上
会在每一侧外显示一个箭头。停留在箭头上会打开一个迷你工具栏，其中是
当前模具的前四个快速形状（“形状”窗口中最近打开的模具，
否则为基本形状）。选择其中一个会向该方向添加它，
并从源形状到它粘合一条直角连接线；形状、其主题
样式和连接线是同一个撤销步骤。单击箭头本身会连接
到它所指向的相邻形状，没有
形状时则添加第一个快速形状。

间距是通过 `Shape.AutoConnect` 从 Visio 16 录制的：两个相对
侧面之间的间隙是页面的“形状间距”（新绘图上为 0.375 英寸），
已被占用的位置会再移动一个形状加一个间隙（对于向上和向下，
是向右移动）。核心的直角路由器现在会共享两个靠近的相对侧面
之间的空间，因此跨越间隙的连接线是一条线段。

与 Visio 的不同之处：

- 间隙始终为 0.375 英寸；页面自己的 AvenueSizeX/Y 不会被读取。
- 相邻形状是该侧 2 英寸以内、在该方向上与源形状
  重叠的最近的可连接形状。Visio 的规则没有文档，
  也未测量。
- 箭头显示时没有 Visio 的短暂悬停延迟，并且添加之前
  没有形状的实时预览。
- 模具实例（与母版链接的形状）、组和连接线没有
  箭头，因为核心尚不能粘合到它们。
- 箭头是鼠标和笔的辅助功能。触摸和键盘不显示它们；
  连接线工具涵盖了这两者。
- 添加之后，新形状及其连接线都会被选中；Visio
  只选中新形状。

证据：`src/core/visio/ui/auto-connect.test.ts`、
`src/ui/src/visio/viewer-auto-connect.test.ts` 以及 `e2e/visio/auto-connect.spec.ts`，
覆盖全部六个框架演示。

## 文档模具与绘图自己的模具，2026-10-10 {#document-stencil-and-the-drawings-own-stencils-2026-10-10}

“形状”窗口现在会跟随打开的绘图，与 Visio 的相同：

- 带有母版的绘图会首先将它们列为其文档模具，每个
  都按自己的母版几何绘制（不含文本），并按其 Name 或 NameU 命名。
  将其中一个拖到页面上或激活它，会添加一个真正的母版实例：
  一个指明母版且只带有其销钉的形状，这正是 Visio
  为放置所写入的内容。组母版的每个母版子形状对应一个
  子形状。页面在没有与母版部件的关系时会获得该关系。
- 绘图停靠的模具（`visio/windows.xml` 的模具窗口）
  会随它一起打开：基本形状、基本流程图形状和箭头形状分别代替
  Visio 的 `BASIC`、`BASFLO` 和 `ARROWS` 模具文件。绘图停靠的
  第一个模具是正在显示的那个（如果它一个也没有停靠，则是其文档模具）；
  其他的开始时折叠。示例流程图停靠“基本
  流程图形状”。
- “基本流程图形状”具有 Visio 的十四个母版、名称、顺序和放置
  大小（流程、判定、子流程、开始/结束、文档、数据、数据库、
  外部数据、自定义 1 至 4、页面内引用、页面外引用）。
  其他流程图轮廓已移到“杂项流程图形状”。

通过 COM（隐藏）对照 Visio 16 检查：模具的母版名称和
大小；由此编辑器放置实例（单形状
母版和组母版）的绘图重新打开后，每个实例都绑定到其母版；
以及示例重新打开时停靠了 `BASFLO_U.vssx`。

限制：

- 单根连接线母版（包括分组的连接线）可以从
  文档模具或已打开的模具中放置。直线、折线、曲线、
  直角和分组母版的 Visio 16 捕获位于 `src/core/visio/__fixtures__/native-connector-copy-drop.json`。图片母版和
  多根旋转母版仍然会在放置时被拒绝。
- 放置的实例不会放入母版的图层，也没有名称
  （Visio 将其命名为 `Process.5`），并且页面不会为容纳它而扩大。

- 内置模具使用原创的 ShapeSheet，带有相对调整大小的几何、
  四个轮廓连接点、一个形状数据类型行以及明确的保护。
  正方形和圆保持其纵横比。没有内置替代品的停靠模具
  会按文件名列出，并标为不可用。
- 绘图文档模具中的母版可以复制到“我的形状”。“编辑
  模具”适用于下文所述的单独模具文件。
- 预览使用前 200 个母版，不使用页面主题。

## 打开模具与“我的形状”，2026-10-15 {#open-stencil-and-my-shapes-2026-10-15}

“更多形状 > 打开模具...”可从文件选取器打开 `.vssx` 和 `.vssm` 模具（以及
`.vstx`、`.vstm`、`.vsdx` 和 `.vsdm` 文件，读取其中的母版）。每个都作为“形状”窗格的
一节打开，母版图标根据母版的形状绘制。放置
或激活某个母版时，会在首次将其及其样式表（按名称重用，否则
复制）复制到绘图的母版部件中（通过
UniqueID 再次找到），并保存引用它的实例，因此其连接点
和形状数据来自母版。这是一个撤销步骤；保存的绘图
重新打开时，实例会解析到其母版。右键单击母版 >
“添加到我的形状”会将其收集到会话的“我的形状”一节中。

- 打开的模具和“我的形状”只在会话期间保留（字节保存在
  内存中）；它们不会在两次访问之间被记住。
- 旧版 `.vss` 和 `.vst` 以及损坏的文件会被拒绝。`.vssm` 中的 VBA
  会保留在保存的副本中，查看器从不执行它。
- 拥有图片或其他部件的母版在放置时会被拒绝；模具文件中的线条
  和连接线母版列为已禁用（请使用
  连接线工具）；现有的文档模具拒绝情形（旋转的组、
  图片）同样适用。
- “形状”窗格的字符串跟随查看器的 `locale`（en、de、es、fr、zh-CN）。

## 模具创作 {#stencil-authoring}

“更多形状 > 新建模具”会创建可编辑的模具。模具一节的
操作菜单提供“编辑模具”和“保存模具”。“添加所选形状”会复制
受支持的独立二维形状，或在所选内容是实例时复制
原始母版。母版的上下文菜单（也可通过 Shift+F10 访问）提供
“重命名母版”、“删除母版”和默认的纯文本编辑。“添加到我的形状”
会将内置、已打开或文档母版复制到会话模具中，该模具
也可以编辑和下载。

写入器使用已发布的 [Masters] 和 [Master Contents] 部件以及
模具的文档设置。新母版会获得 32 像素的图标，现有的
图标会被保留。Visio 16.0 通过
`Documents.OpenEx` 以只读模式打开了生成的“矩形”模具。COM 返回了一个母版、宽度 1 英寸、
四个连接点行、零个内部 Connects 和一个形状数据行
（`src/core/scripts/visio-stencil-acceptance.ps1`）。包往返测试
涵盖添加、重命名、编辑和删除母版，保留不透明的 VBA 字节，
以及拒绝无效或过大的模具输入。

母版编辑器更改的是默认纯文本。富文本和可视化 ShapeSheet
编辑、完整的原生母版行为以及“我的形状”的自动持久化
仍未完成。有些曲线使用折线。复制的实例提供的是其
原始母版，不含实例覆盖。依赖
其他母版的母版需要其原始模具。

[Masters]: https://learn.microsoft.com/en-us/openspecs/sharepoint_protocols/ms-vsdx/ac2cee21-ca0e-459b-85e3-35908a476f70
[Master Contents]: https://learn.microsoft.com/en-us/openspecs/sharepoint_protocols/ms-vsdx/10b28d2f-d32d-4b8c-96f5-dad13d32dd11

## 编辑时求值的 ShapeSheet 函数，2026-10-15 {#shapesheet-functions-evaluated-on-edit-2026-10-15}

调整大小或移动现在会重新计算公式中使用 `ROUND`（以位数作为
小数位数，远离零舍入）、`INT`（向下取整）、`TRUNC`、`POW`、`EXP`、
`LN`、`LOG10`、`ASIN`、`ACOS`、`ATAN` 以及常量 `TRUE` 和 `FALSE`
的单元格，此外还包括之前已处理的算术、`IF`、`AND`/`OR`/`NOT`、`MIN`/`MAX`、`ABS`、
`SQRT`、三角函数、`BOUND`、`MODULUS`、`CEILING` 和 `FLOOR`。在此之前，任何使用
其中之一的受影响单元格都会拒绝编辑
（`EDIT_UNSUPPORTED_FORMULA`）。单位跟随参数（取整后的长度仍
是长度；`ASIN`/`ACOS`/`ATAN` 返回角度）。2026-10-30 更新：重新计算不再
拒绝它无法跟随的内容。计算得出的 `INDIRECT` 和 `EVALCELL` 在求值时解析
（有循环保护），`DEPENDSON` 会指明其依赖项，无法运行的函数（`SETATREF`、字段和
文档属性函数、`FONT`、未知函数）会保留其缓存值，并作为
`FORMULA_STALE` 诊断报告（Visio 会重新计算它，因此在其计算之前可能已过期），并且在编辑未触及时，
组合形状、实例形状或已连接形状的单元格会被作为输入读取。仍然
拒绝的有：无法解析的公式、`Polyline`/`NURBS` 数据、本身触及组合或
继承单元格的编辑、仅由母版定义的单元格，以及针对动态单元格编辑的静态准入防护。`ROUND` 位数的含义来自该函数的
文档，尚未对照 Visio 检查。

### 普通编辑像 Visio 一样替换公式，2026-12-19 {#plain-edits-replace-formulas-as-visio-does-2026-12-19}

移动普通页面形状，或用手柄或按大小调整它，会把新的销钉或大小写入，
取代单元格原有的公式，即使该公式读取其他工作表、调用编辑器无法运行的函数，
或在更大的表达式中含有 `GUARD`，并会重新计算读取它的单元格，包括其他页面上的单元格。
包住整个公式的 `GUARD` 仍会拒绝编辑。包住整个公式的 `BOUND` 之下的值被限制在其界限内并保留在公式中，
对 `SETATREF` 单元格的编辑会写入它所指名的单元格（`edit-formula-writer.ts` 列出了这些形式，
`edit-replaced-formulas.test.ts` 检查它们）。Visio 16（版本 20625）使用
`Shape.SetCenter` 和 `Shape.Resize` 时行为相同，保存的值与之一致
（`scripts/office/visio/record-visio-replaced-formulas.ps1`）。位置未改变的坐标轴在这里保留其公式，
与 Visio 中的 `Selection.Move` 一样；`SetCenter` 则会丢弃它。

2026-12-28 更新：`BOUND` 和 `SETATREF` 在线条、组和模具形状上、在翻转时、在线条端点上，
以及在格式单元格和页面设置中也会接收该值。`SETATREF` 会将其沿单元格链传递、传给多个单元格、
传给页面以及传给另一个形状的值单元格。手柄调整大小会让受限的销钉停在其限值处。当限值固定住大小时，
侧边手柄保持对边不动，而角手柄不会：销钉移到完整大小本应放置它的位置，与 Visio 一致
（已在全部八个方向上录制，`edit-limits-native.test.ts`）。已对照在 Visio 16 中录制的另外 63 个操作进行检查
（`scripts/office/visio/record-visio-redirected-values.ps1`、`edit-redirected-values.test.ts`）。仍
被拒绝的有：受保护的目标、以另一个形状的位置或格式为目标、在本地销钉或模具形状的格式上使用
这两个函数中的任一个，以及限值会缩短的线条移动。

## 直角连接线绕开可放置形状，2026-10-10 {#right-angle-connectors-route-around-placeable-shapes-2026-10-10}

这里绘制的直角连接线现在会像 Visio 的连接线那样避开其他形状。
记录自 Visio 16（`scripts/office/visio/record-visio-connector-route.ps1`）：

- Visio 只会让动态连接线绕开可放置形状（`ObjType` 为 1）。
  `ObjType` 保持为 0 的形状会留在连接线的路径上；当动态连接线粘合到两个形状时，Visio 会把这两个形状的
  `ObjType` 设为 1。
- 它的绕行在形状前 3/16 英寸处转弯，并在形状上方 3/16 英寸处通过。

按此实现：粘合连接线会把其目标标记为可放置（已设置或由公式计算的 `ObjType` 保持不变）；当直角连接线被绘制、
重新粘合，或因粘合的形状被移动或调整大小而重新布局时，路径会以相同的 3/16 英寸间隙绕开页面上其他本地可放置形状，
拖动预览显示的也是同一条路径。对于记录的场景（两个形状之间有一个三英寸高的可放置形状），第一个转弯点和绕行高度
与 Visio 相同。以这种方式保存的文件在 Visio 中无需修复即可打开，路径和两条粘合记录都完好无损。

搜索采用 PowerPoint 的正交连接线路由器，已移至 `ooxml-core/geometry`，由两个产品共用。

这不是 Visio 的路由器，仍有差异：

- Visio 会连同路径一起挑选被粘合的边；这里的边是先选定的最近一对。在记录的场景中，Visio 终止于第二个形状的顶部，
  而这里的路径终止于它的左侧。
- 只有正在布局的连接线才会被路由。把无关形状放到或移动到已有连接线上不会使其重新路由（Visio 会）。
- 母版实例不作为障碍物，因为它们的大小和 `ObjType` 可能存在于母版中。最多只考虑最近的 24 个障碍物。
- 没有平行连接线之间的间距，没有 Re-Layout。（线跳现已绘制；见上文相关章节。）
- Visio 自带的 Dynamic connector（母版实例）在这里仍无法重新路由或重新粘合。记录的实例把 `PinX`、`PinY`、
  `LocPinX`、`LocPinY`、`TxtPinX`、`TxtPinY` 和 TextPosition 控制点保留为带本地缓存的继承公式，把 `Width` 和
  `Height` 保留为形式随路径变化的 `GUARD` 公式（直线段为 `GUARD(0.25 in)`），其 Geometry 则是对母版行的部分覆盖。
  写出这种形式需要母版的行、文本位置规则以及更多记录的案例；这些尚未完成，此类连接线会被拒绝并给出提示，而不会被改写。

- 没有线跳，没有平行连接线之间的间距，没有 Re-Layout。
- Visio 自带的 Dynamic connector 现已可重新布局（见上文章节）。

## 模具形状：移动、调整大小、旋转与格式设置，2026-10-10 {#stencil-shapes-move-resize-rotate-and-format-2026-10-10}

由单个普通形状构成、从模具拖放而来的形状（母版实例）现在支持调整大小手柄、Size & Position、Rotate and Flip、旋转手柄、
拖动与微调，以及填充、线条和文本格式设置（功能区、Format Shape、Text 对话框、Format Painter、Rotate Text）。
此前只有它们的文本可以更改。

- 保存方式与 Visio 相同，记录自 Visio 16：更改后的大小、销钉、角度或格式单元格成为形状上的本地值，凡由新的大小或位置
  推出的每个继承单元格（销钉、文本块、几何、连接点）都会得到保留母版公式的刷新值。对于 Visio 的 Process、Decision、
  Document 和 Data 流程图形状，写出的绘制单元格与 Visio 相等；以这种方式写出的文件已在 Visio 16 中重新打开，
  显示出新的大小、位置、角度和格式，母版公式仍然保留。
- 模具形状位于其模具的图层上。这不再阻止对它们的操作；锁定的图层仍然会。分配到图层的绘制形状保持原有行为。
- 同时包含模具形状的绘图中的绘制形状又可以移动和设置格式了：保护已保存值的检查不再在每个 Visio 模具形状都带有的
  菜单、加载项和容器公式处停止。

未完成的部分，各自以提示拒绝，而不会给出错误结果：

- 粘合了结构与 Visio 的 Dynamic connector 不同的模具连接线的模具形状，无法移动、调整大小或旋转。Dynamic connector
  本身现在会跟随（见上文章节）。
- 由多个形状构成的模具形状（组）、模具线条和连接线，以及组实例内的形状。
- 当某个绘制单元格依赖于母版公式时，超出形状自身单元格普通算术运算的母版公式。
- 由母版根据其文本确定大小的模具形状，只有在文本可以测量时才会跟随文本（见关于根据文本确定自身大小的形状的章节）；
  否则保持其已保存的大小。

## 对照 Visio 检查的功能区选项卡，加载项选项卡，2026-10-10 {#ribbon-tabs-checked-against-visio-add-in-tabs-2026-10-10}

每个选项卡的组和命令都通过 UI Automation 从 Visio 16 读取，并与此功能区比较。为匹配而更改的内容：

- Home > Paragraph 有 Rotate Text。按照从 Visio 记录的结果，每次使用会给 `TxtAngle` 增加 90 度，且不改变文本块的大小和销钉；
  它需要顶层二维形状。
- Insert > Pages 是 New Page（原为 Blank Page）；Online Pictures 已移除，因为 Visio 没有这样的按钮。
- Data 具有 Visio 的五个组：External Data、Data Graphics（含 Position、Configure 和 Auto Space）、Display Data、
  Show/Hide（含 Data Graphic Fields）和 Advanced Data Linking。
- Process 有 SharePoint Workflow；Review 有 Accessibility 和 Ink；View > Show 有 Ruler & Grid 启动器以及 Visio 的复选框顺序。
- 标题栏将绘图名称居中，并将账户保留在右侧。

仅为匹配而添加的命令处于禁用状态，并在工具提示中说明原因：Position、Configure、Auto Space、Data Graphic Fields、
Link Data、Advanced Data Graphics、四个 SharePoint Workflow 命令、Check Accessibility、Ink 以及 Ruler & Grid 启动器。

与 Visio 仍有差异：

- 图标是共享的单色线条图标，而不是 Visio 的彩色图标。
- View > Views 保留了 Full Screen，Visio 没有它。
- 窄功能区会滚动；Visio 会把组折叠为按钮。
- Shapes 窗口对每个绘图都打开 Basic Shapes 模具；Visio 打开随绘图保存的模具（流程图则打开 Basic Flowchart Shapes）。

宿主可以在 Help 之后添加自己的选项卡（`ribbonAddIns`，见 API 页面），就像 Visio 中的加载项那样。查看器不附带任何加载项选项卡。

## 批注、Shape Reports、Check Diagram 与 Subprocess，2026-10-09 {#comments-shape-reports-check-diagram-and-subprocess-2026-10-09}

审阅批注从 `visio/comments.xml`（Visio 2013 及更高版本的 `AuthorList` 和 `CommentList`，与文档部件相关联）读入模型，
同时读入 Visio 2010 的 `Annotation` 节行，后者以只读方式显示。Review > New Comment、Comments Pane、形状和页面上下文菜单的
Add Comment，以及 File > Info > Add Comment 会打开共享的 ooxml-ui 批注窗格。Visio 的批注是扁平的，因此同一形状（或页面）上的批注
读作一场对话：回复会在同一形状上再添加一条批注，Resolve 会在所有这些批注上设置 Visio 的 `Done` 标志，Edit（自己的批注，按共享的
配置文件名称判断）和 Delete 则更改单个条目。作者为 File > Account 配置文件名称（或 "Anonymous"）。当绘图没有批注部件时，核心会创建批注部件、
其关系和内容类型覆盖；最多保留 10 000 条批注，每条最多 16 384 个字符。带批注的形状和页面会在画布上显示计数标记，点击可打开对话。
不支持：Visio for the web 的串联批注、@提及、批注在页面上的定位，以及在原生 Visio 中重新打开核心写出的批注（尚未在 Visio 中验证）。

Review > Shape Reports 列出当前页面或每个前景页面的形状（页面、ID、名称、类型、母版 ID、大小、销钉、文本和可见的 Shape Data 值；
组成员排在其组之后），并提供 Export CSV（本地下载，类似公式的文本会被中和）和 Copy（制表符分隔的文本）。
不支持 Visio 的报表定义（`.vrd`）、Excel/XML 输出、筛选和分组。

Process > Check Diagram 运行此查看器自己的通用规则：仅一端粘合的连接线、命名类似连接线但两端都未粘合的形状、
两端粘合到同一形状的连接线、完全位于页面之外的形状、恰好叠放在另一形状上的形状，以及没有文本且不绘制任何内容的形状，
这些规则分为 Connectivity、Placement 和 Content 规则集，由 Rules to Check 开启和关闭。Issues 窗口列出它们；选择其中一项会选中对应的形状。
随后运行绘图自带的规则集（`visio/validation.xml`）：计算 RuleFilter 和 RuleTest；无法计算的规则会标为未检查，绝不会标为通过。读取表达式与在每个形状上运行它们共享同一工作上限。检查本身失败时，每条规则都会被列为未检查，并附上原因。
在可编辑的绘图中，发现的问题以及用 Ignore This Issue 或 Ignore Rule 忽略的内容会按 Visio 的方式保存。
删除形状或页面（无论通过哪个命令，还是由协作者删除）会在同一步中移除其已保存的问题，撤销会将其恢复；获得空出 ID 的新形状会在没有这些问题的情况下开始（`visio/edit-validation-prune.test.ts`、`visio/collab/issue-targets.test.ts`）。在共享房间中，撤销并不总能将其恢复：当一人删除了一个带问题的形状，另一人随后又删除了另一个带问题的形状，然后第一人撤销时，该形状会返回，但不带其问题或其 Ignored 标志。合并两个各自删除了不同带问题形状的已保存副本会报告冲突；不会合并它们的问题。
Import Rules From 会复制另一绘图的规则集。不提供 Visio 内置的 Flowchart 规则集；由 Visio 代码检查的 BPMN 规则会标为未检查。

Process > Create New 会在当前页面之后插入一个页面，并用页面超链接把所选形状链接到该页面；Create from Selection 会把所选顶层形状移到新页面
（位置不变），并以一个标有页面名称并链接到该页面的矩形替换它们；Link to Existing 会把所选形状链接到另一个页面。
每个操作都是一个事务和一个撤销步骤。Create from Selection 只接纳形状剪贴板接纳的形状（未粘合、未分层、不带外部引用的本地叶子形状），
并拒绝带有读取页码、页数或页名的文本字段或公式的形状。Visio 的子流程形状母版及其自动页面名称同步没有重现。

## 布局、图层、选择、参考线与输出，2026-10-09 {#layout-layers-selection-guides-and-output-2026-10-09}

- **Design > Re-Layout Page**（图库：Flowchart top to bottom、Flowchart left to right、Hierarchy、Compact Tree、Circular）和 **Layout** 组启动器
  （样式、间距、当前页面或所选内容）。连接线图来自页面的 Connect 行（连接线起点到终点）；布局是一种小型的分层（Sugiyama 风格：
  破环、最长路径或广度优先分层、重心排序）放置、缩进树，或每个连通分量一个圆，未连接的形状随后排成网格（共享的 `geometry/graph-layout.ts`）。
  它作为一批 `move-shape` 编辑应用（一个撤销步骤）；带有查看器自身动态粘合的连接线通过核心的粘合重新计算而跟随。
  这不是 Visio 的布局引擎：没有连接线路由样式，没有页面调整大小，不识别容器或泳道；Visio 保存的粘合、母版、锁定和受保护的形状保持原位
  （计入状态消息）或被核心准入拒绝。
- **Home > Arrange > Position > Auto Align & Space** 把形状中心聚成行和列，把每个簇对齐到共同的中心线，并均匀分隔行和列（至少 0.25 英寸）。
  它不像 Visio 的命令那样跟随连接线流向。
- **Home > Editing > Layers > Assign to Layer...** 在顶层形状上写入 `LayerMember`，并可在同一事务中向页面的 Layer 节添加新图层（`assign-layers`）。
  混合成员关系按形状保留。组、锁定的图层、由公式驱动的成员关系以及读取 `LayerMember` 的公式会被拒绝。位于未锁定图层上的分层形状可以移动、组合和取消组合；
  在此绘制的分层形状的格式设置、调整大小、复制和排序仍被拒绝。
- **Home > Editing > Select > Select by Type...** 按形状类型（形状、组、连接线和线条、纯文本形状、图片和对象）、按图层或按母版 ID 进行选择
  （母版名称未建模；以实例名称标示各项）。
- **Home > Paste Special...**：Visio shapes（查看器自己的形状剪贴板）、Unformatted text（新建文本框）和 Picture（通过图片插入编辑插入 PNG、JPEG 或 GIF）。
  需要浏览器的剪贴板读取权限；Picture 需要 `navigator.clipboard.read`。不支持其他格式。
- **View > Guides**：显示时会绘制页面参考线（`Type="Guide"` 形状）；从顶部或左侧标尺拖动可添加一条，拖动某条可移动它，点击后按 Delete 可删除它
  （`create-guide`、`move-guide`、`delete-guide`）。移动形状时会吸附到显示的参考线。形状所粘合的参考线会被拒绝；形状不会粘合到参考线；参考线不会被打印或导出。
- **View > Dynamic Grid** 使移动的形状吸附到其他形状的边缘和中心，并给出对齐提示。不是 Visio 的间距提示或相对于网格的吸附。
- **View > Task Panes > Drawing Explorer**：以对话框树的形式显示页面、图层、形状（含组成员）和所用母版；激活某一项会导航或选中。
  它不是可停靠窗格，也不列出样式、字体或外来数据。
- **File > Export > Create PDF/XPS Document**：每个前景页面生成一个图片页，页面大小与绘图相同（150 dpi JPEG，上限 4096 像素），由共享的
  `ooxml-ui` PDF 页面写入器写出。文本不可选择，也没有任何矢量内容；不提供 XPS。**Change File Type** 仅提供 VSDX、SVG、PDF 和 PNG。
- **Help**（F1）和 **Show Training** 会在新标签页中以 `noopener` 打开查看器指南（christophervr.github.io/ooxml/visio/）；没有捆绑的帮助或培训内容。
- New Window、Arrange All、Cascade 和 Switch Windows 保持禁用：查看器只显示一个绘图窗口。

## 演示模式，2026-10-09 {#presentation-mode-2026-10-09}

演示模式（F5、View 选项卡命令和状态栏按钮）在深色背景上以只读方式显示适合屏幕的当前前景页面，背景页面像在绘图窗口中那样合成在其下方，并应用查看器的图层可见性。
Right、Down、Page Down、Space、Enter 和点击向前翻页；Left、Up、Page Up 和 Backspace 向后翻页；Home 和 End 跳到首尾；输入页码后按 Enter 会跳到该前景页面；
Escape 退出。角落里有一个小型页面指示器，带有上一页、下一页和退出按钮。放映会渲染每个页面自己的副本，因此退出时绘图窗口的页面、缩放和选择都不会改变。
浏览器允许时它使用 Fullscreen API，否则覆盖查看器元素本身（在 Office 套件中即编辑区域，而不是整个窗口）。Full Screen 已从 F5 移走，保留在 View 选项卡上。
不支持：Visio 的触摸滑动手势、放映时的超链接导航和形状数据屏幕提示、笔或激光笔指针，以及在第二台显示器上放映。

## 主题、变体与更多形状效果，2026-10-09 {#themes-variants-and-more-shape-effects-2026-10-09}

Design > Themes 是共享的 `office-ui-gallery`，包含 No Theme 和在核心中以数据形式定义的六个内置主题（`theme-builtins.ts`）：Office（其强调色是 Quick Styles 已在使用的
Office 回退颜色）和本项目原创的五个主题。它们不是 Microsoft 的主题集。应用其中一个会发送 `set-page-theme` 编辑（自成一个事务）：核心通过共享的 `drawingml` 写入器把主题写为
DrawingML 的 `a:theme` 部件，并带有 Visio 2012 主题扩展（方案 ID、背景颜色、四个变体配色方案、连接线格式方案、字体样式、变体样式方案），首次使用时添加其文档关系和内容类型，
并设置页面的 ThemeIndex、ColorSchemeIndex、EffectSchemeIndex、ConnectorSchemeIndex、FontSchemeIndex、VariationColorIndex 和 VariationStyleIndex。方案 ID（1000-1005）和扩展 URI
是本项目自己的；Microsoft Visio 尚未重新打开这些部件，因此它是否能识别它们尚未验证。以 `THEMEVAL()` 绘制的形状在重新读取绘图时通过页面选择器重新着色；
在绘图没有主题时已应用快速样式的本地形状（包括拖放的 Basic Shapes 母版）带有精确的回退 `RGB()` 颜色，这些颜色会被转换为 `THEMEVAL()`，从而跟随主题。
拖放的母版现在使用变体颜色 1（Quick Style 颜色 100），因此 Design > Variants 会为它们重新着色。其他颜色的形状、母版实例以及 LockFormat 或 LockThemeColors 形状保持不变。
No Theme 会把这些页面单元格设为 0，并把此类形状转回其回退颜色（或者，当文档有已验证的 No Style 根时，交由 Visio 的根格式生效）；主题部件仍保留在包中。
Design > Variants 显示页面主题的四个变体，并更改 VariationColorIndex 和 VariationStyleIndex。Variants > More 列出 Colors、Fonts、Effects、Connectors 和 Embellishment，
均处于禁用状态并给出原因：主题字体会被写入但文本不会跟随，主题效果样式不会被渲染，自定义配色集不会被写入。主题仅应用于当前页面。

Home > Effects > Glow（No Glow，页面主题 Accent 1-6 中 5/8/11/18 pt、透明度 60% 的发光，Glow Options）、Soft Edges（无，1 到 50 pt）和 Reflection（紧密、半、全，贴合或偏移 4 或 8 pt）
通过 `format-shape` 编辑写入 GlowColor、GlowColorTrans、GlowSize、SoftEdgesSize、ReflectionTrans、ReflectionSize、ReflectionDist 和 ReflectionBlur，其准入与阴影相同。
解析器对它们建模，SVG 渲染器用滤镜绘制它们：发光是在形状下方以发光颜色绘制的加宽并模糊的副本，柔化边缘是以腐蚀并模糊的 alpha 遮罩的几何，
反射是形状所绘制的全部内容，在其轮廓下方镜像并由渐变遮罩淡出。Bevel 和 3-D Rotation 保持禁用：它们需要 3-D 渲染器。

自 2026-12-27 起，组的发光沿其成员绘制的全部内容外围绕一圈，反射包括文本、箭头和成员，并且总是
朝向页面底部。两者都已与 Visio 16 的 PNG 导出做过比较
（`record-visio-group-effects.ps1`、`group-effects-native.md`）。带有自身几何阴影的组，一旦具有其中一种效果，
就会投下它所绘制的全部内容的阴影。组的阴影包含其成员的反射，柔化边缘也会柔化
阴影，而在三维中旋转的组，其发光随组一起旋转，加宽量为其大小的 0.37 而不是 0.45。

组的发光绘制为其成员的一个轮廓剪影（用更宽的线条），其耗时不随发光大小增长，再加一次模糊。
其中的文本和图片，以及反射的全部内容，通过引用重复绘制。一页的发光、反射和柔化阴影可耗费的量，
按它们绘制的面积（以其模糊程度加权）限制：20,000 平方英寸，以及 20,000 个重复节点
（`effect-budget.ts`）。在没有显卡的 Chromium 中，用满该限额的发光和反射大约一秒绘制完，
400% 时大约两秒。柔化边缘的阴影更慢：满页的大阴影需要两到三秒。形状本身的柔化边缘不受限制，
因此八十个边长八英寸的这类形状大约需要十二秒。放不下的部分会被省略（柔化边缘的阴影则画成清晰的），
并给出通知，且柔化阴影最多占用其中一半：二十个围绕九英寸组的 180 pt 发光放不下，
而三百个带发光、阴影和反射的小组可以。
组的滤镜以英寸的若干分之一为单位计数（`render-effects.ts` 中的 `applyFilter`），
因为 WebKit 会把这种滤镜取入的范围向下舍入到整单位。

自 2026-12-27 起，发光和柔化边缘已按 Visio 16 以每英寸 300 和 600 像素导出的 PNG 拟合
（`record-visio-glow.ps1`）。发光是形状及其箭头的轮廓，以圆角加宽 GlowSize 的 0.45，并以该值
六分之一的偏差模糊；GlowColorTrans 对其均匀缩放。柔化边缘将形状收缩 SoftEdgesSize 的 0.86，
并以该值三分之一的偏差模糊，作用于形状的所有轮廓整体。两者都不取决于导出分辨率或绘图比例。
Visio 会舍入到整像素，因此几磅的尺寸与它最多相差一个像素。

Effects 菜单中的 Options 命令会打开 Format Shape 对话框（共享的 `office-ui-dialog`），包含 Fill（颜色、透明度）、Line（颜色、宽度、虚线类型、透明度）和
Effects（阴影预设、发光、柔化边缘、反射）部分；只发送更改过的字段，对每个所选形状作为一次可撤销的 `format-shape` 编辑。箭头、渐变、棱台和 3-D 旋转不在其中。
（自 2026-10-10 起，Shape Styles 启动器会打开 Format Shape 任务窗格。）

证据：核心测试（由 Visio 和共享读取器写出并读回的主题部件、仅一次的关系和内容类型、页面选择器、通过 `parseVsdx` 的重新着色和变体、No Theme、拒绝情形；
效果单元格、往返、场景验证、拒绝情形）和 UI 测试（Themes 和 Variants 图库、带选中状态和 SVG 输出的效果预设、Format Shape 对话框、撤销）。

## Quick Styles 与外部阴影，2026-10-09 {#quick-styles-and-outer-shadows-2026-10-09}

Home > Shape Styles > Quick Styles 是共享的 `office-ui-gallery`，采用 Visio 的主题样式网格：七种颜色（Dark 1 和 Accents 1-6）乘以六种样式矩阵（Subtle 到 Intense）。
选择一项会发送一个带有 `quickStyle` 的 `format-shape` 编辑；核心写入 QuickStyle 的 Fill/Line/Font/Shadow 颜色单元格、Fill/Line/Effects/Font 矩阵和 QuickStyleVariation 0，
并重置填充和线条图案、透明度以及每个字符颜色，使样式得以显现，这与 Visio 应用样式时一致。当形状的主题上下文可解析时（写入前运行解析器自己的解析器），填充、线条和字符颜色会变为带有
`Themed` 缓存的 `THEMEVAL()`，并根据文档主题渲染。没有主题时（例如新建的绘图），它们会得到由 Office 主题样式的近似值（`visioFallbackQuickStyle`）得出的固定颜色，写为 `RGB()`；
这些并不是 Visio 自己为无主题绘图选择的颜色。图库磁贴始终预览回退颜色。没有任何磁贴显示当前应用了哪种样式。

Effects > Shadow 提供 No Shadow 和九个外部偏移预设。核心在形状上写入 ShdwPattern、ShdwForegnd（黑色）、ShdwForegndTrans 60%、ShapeShdwType 1、ShapeShdwOffsetX/Y（3 pt）
和 ShapeShdwBlur（4 pt，Center 为 8 pt）。解析器对已保存的阴影（颜色、不透明度、页面偏移、模糊、缩放、倾斜、内阴影）建模，SVG 渲染器把它作为模糊的副本绘制，
并通过形状的旋转和翻转进行映射。自 2026-12-28 起，缩放、倾斜和内阴影，无填充文本、图片和箭头的阴影，
模糊宽度以及组所投下的阴影，在页面上、SVG 中和 PDF 中都遵循 Visio 16（`shadow-kinds-native.test.ts`）。自 2026-12-27 起，每个由主题决定的阴影单元格都单独从主题读取，
组及其成员遵循 `ShapeShdwShow`，透明或半透明的填充投下的阴影不会超过它覆盖的部分（`fills-shadows-native.test.ts`，从 Visio 16 录制）。
其他由主题决定的填充、线条、文本和效果单元格也逐一读取（`theme-paint-native.test.ts`）。Bevel 和 3-D Rotation 保持禁用并给出原因（Glow、Soft Edges 和 Reflection：见上文）。

两种编辑都使用现有的准入规则：仅限本地、未分层、未分组的非母版形状，LockFormat 和受保护的单元格会以原子方式拒绝，会过期的数值主题公式缓存会以
`EDIT_UNSUPPORTED_FORMAT_DEPENDENCY` 拒绝（`Themed` 缓存除外，因为读取器会根据当前选择器解析它们）。撤销/重做使用源历史记录。
证据：核心测试（写入的单元格、parseVsdx 往返、由主题解析的颜色和回退颜色、阴影模型和场景验证、拒绝情形）、UI 测试（图库和阴影路由、启用状态、选中的预设、SVG 阴影），以及在 Chromium 中
为三个拖放的 Basic Shapes 设置样式的生产套件运行。尚未进行样式和阴影在原生 Visio 中重新打开及像素比较。

## 插入图片、链接与 ScreenTip，2026-10-09 {#insert-pictures-links-and-screentips-2026-10-09}

Insert > Pictures 和画布文件拖放会把经过验证的 PNG、JPEG、GIF、BMP、TIFF、静态 SVG 和有界的经典 EMF 嵌入为 `Type="Foreign"` 形状。每个形状都有 `ImgWidth`/`ImgHeight` 单元格、
一个 `visio/media` 部件和一个内部图像关系。图片按其 96 DPI 自然大小居中放置，EMF 按其以毫米为单位的框大小放置，并缩小到适合页面的 80%。选择、移动、调整大小和删除使用现有编辑。删除会把媒体和关系保留在包中。

图像限制为 8 MiB、1600 万像素和每边 16384 像素，SVG 和 EMF 的限制更严。BMP 支持未压缩和位域扫描行。TIFF 支持带有受支持样本、未压缩、LZW 或 PackBits 数据的单条带图像。
查看器会把 TIFF 解码为 PNG 用于显示，并在保存时保留 TIFF 媒体。SVG 接受静态 UTF-8 图稿和内部渐变引用。它会拒绝脚本、样式表、外部引用和不受支持的元素。动画 PNG 仍不受支持。

一次 Visio 16.0 自动化探测把一个简单的 SVG 导入为分组形状。此处创建的 VSDX 文件，对于测试过的 BMP、LZW TIFF 和经典 EMF 样本，已在该 Visio 版本中重新打开并渲染。
SVG 媒体在此查看器中可渲染，但在桌面版 Visio 中显示为空白。SVG 到 PNG 的图像关系在桌面版 Visio 中同样显示为空白。Microsoft 记录了该关系用于 Web 绘图。
[MS-VSDX fallback images](https://learn.microsoft.com/en-us/openspecs/sharepoint_protocols/ms-vsdx/df1d23b8-6a30-4991-bfeb-062f265ab5a1)

Insert > Link（Ctrl+K，也在形状上下文菜单中）添加、编辑或移除一个本地 Hyperlink 节行（Address、以页面名称表示的 SubAddress、Description）。Ctrl+点击会跟随默认链接或第一个可见链接：
安全的 http、https 和 mailto 地址以 `noopener` 在新标签页中打开，页面目标会切换页面；应用本身绝不会被导航走。Insert > ScreenTip 设置或清除形状的 Comment 单元格，它显示为 SVG 工具提示，
也显示在 Shape Data 窗口中。两者都会拒绝母版实例（继承的节）、由公式驱动的单元格，以及公式读取 `Comment` 或 `Hyperlink` 单元格的绘图。ScreenTip 和链接字段为单行（最多 4096 个字符），
因为 XML 写入器无法在属性中保留换行。“插入 > 对象”可将不含宏、大小不超过 16 MiB 的本地 DOCX、XLSX 或 PPTX 文件作为图标嵌入。仍不支持导入 DWG/DXF。Insert > Chart 可用（见下一节）。

## Insert > Chart，2026-10-17 {#insert--chart-2026-10-17}

Insert > Chart 会打开共享的 `office-ui-chart-picker`（与 Excel 的 Insert Chart 相同的主体：类型图库、分组、标题、数据网格和实时预览），并把结果作为对象嵌入：
一个保存图表数据的 Excel 工作簿加上一个 EMF 预览，使图表之后可作为数据进行编辑。画布根据其自己的工作簿绘制图表，因此保持清晰并跟随调整大小，双击图表会打开 Edit Chart，
其中带有类型、标题和数据。保存时会根据该数据重新绘制图表；在 Excel 中对嵌入工作簿所做的格式设置不会保留。在 Visio 中重新打开导出的图表尚未记录在验证记录中。
证据：`viewer-insert-chart.ts`、`render-embedded-chart.ts` 及其测试。

## 图表对象的 Edit Data 与 Format Chart，2026-10-23 {#chart-object-edit-data-and-format-chart-2026-10-23}

图表对象的快捷菜单增加了 Edit Data 和 Format Chart（仅对图表对象显示）。两者都把嵌入工作簿的图表部件读取为中性的图表模型：Edit Data 是共享的 `office-ui-chart-data-sheet`
（名称、类别和值；添加和删除系列和类别；粘贴），Format Chart 是共享的 `office-ui-chart-format-pane`（图表区、绘图区、标题、图例、坐标轴、网格线和系列的填充和轮廓，系列和坐标轴选项，
图例和数据标签选项），带有实时预览。OK 会通过共享的图表编辑操作把图表部件写回，在数据更改时重写图表所在工作表 A1 处的数据块（系列引用随之更新；仅格式的编辑不动单元格），
并把对象的工作簿和 EMF 预览作为一次可撤销的编辑替换。与双击 Edit Chart 不同，部件中已有的格式会被保留。2026-10-26 更新：受支持的效果、形状 3D、文本、图案填充、标记、
趋势线/误差线和坐标轴标题现在使用共享控件。图片媒体分配以及不受支持的组合图/数据源情形仍然受限。数据位于其工作簿其他位置的图表，其数据在此工作流中仍会被标准数据块替换。
证据：`viewer-chart-editor.ts` 及其测试、`core/xlsx/embedded-chart-space.ts` 及其测试、`e2e/visio/chart-object.spec.ts`。

2026-10-26 的原生验证在 Visio 16 中重新打开并重新保存了一个符合条件的嵌入图表工作簿，保留了已编辑的标题和沿用的颜色映射。高级 Format Chart 浏览器工作流还验证了趋势线和误差线的持久性。
这些检查并不能证明 OLE 激活或原生预览的像素保真度。含有无法保留内容的部件为只读，并带有本地化的原因。共享的图示基元并不增加对原生 Visio SmartArt 的支持。

## Text 对话框、Text Block、Symbol、Field 与校对，2026-10-09 {#text-dialog-text-block-symbol-field-and-proofing-2026-10-09}

Home > Font 和 Paragraph 对话框启动器会打开 Text 对话框（共享的 `office-ui-dialog`），其选项卡有 Font（字体、样式、大小、颜色、透明度、大小写、上标/下标、下划线、删除线、语言）、
Character（字符间距）、Paragraph（对齐、缩进、段前/段后间距、以倍数或精确磅值表示的行距）、Text Block（垂直对齐、边距、文本背景颜色和透明度）和 Bullets（Visio 的七种内置样式或自定义字符）。
只写入更改过的字段，作为对每个所选形状全部文本的一次可撤销的 `format-text` 编辑。Tabs 选项卡仅供参考：不写入制表位，因为 Tabs 节的布局尚未对照 Visio 创作的文件进行验证
（渲染器会排布它读取到的制表位）。字符缩放和位置偏移、双下划线/删除线、上划线和项目符号字体会被绘制但不提供设置；对话框中不提供逐段文本编辑。渲染器现在会绘制字符间距、全部/首字母/小型大写以及上标/下标
（大小为 0.65，按其 0.477 上移或 0.14 下移，与 Visio 16 绘制 Arial 和 Segoe UI 一致）。文本背景是位于所有行后面的一个矩形。
自 2026-12-29 起，竖排文本（`TextDirection`）按从 Visio 16 录制的结果绘制并可就地编辑
（`vertical-text-native.md`）；目前还没有命令设置它。

Home > Tools > Text Block（Ctrl+Shift+4）用一个可移动的主体、八个调整大小手柄和一个旋转手柄（整度）框住所选形状的文本块。释放时会把 TxtPinX/TxtPinY/TxtWidth/TxtHeight 写为
`Width*k`/`Height*k` 公式，把 TxtLocPin 写为文本块的一半，并写入 TxtAngle，使文本块跟随之后的调整大小。它只适用于顶层的本地 2D 形状（不适用于线条、组、母版或分层形状）。
Escape 会关闭该工具。

Insert > Symbol 会打开共享的 `office-ui-symbol-picker`（常用符号加字符代码字段）。当形状文本编辑器持有插入点时，它会在插入点处作为未应用的草稿插入；否则它会通过范围编辑
追加到所选形状的文本（空文本会被替换）；直接追加到末尾字段之后会被拒绝，因为范围编辑必须替换字段之外至少一个字符。Insert > Field 会插入一个 `<fld>` 和 Field 行，类型包括
Date/Time（当前、创建、最后保存、最后编辑、打印）、Document Info（标题、作者、主题、经理、公司、类别、关键字、说明）、Page Info（名称、编号、数量）、Geometry（Width、Height、Angle），
或基于形状自身单元格的自定义数值公式，并带有受支持的格式图片子集。页面、文档和日期字段在绘图打开时求值；几何字段跟随调整大小时的重新计算。字段在文本编辑器中是原子的：
围绕它们的编辑会保存为范围编辑，触及字段的编辑会被拒绝并给出原因。在原生 Visio 中重新打开这些 Field 行（Type、格式图片、缺失的 UI 类别单元格）尚未验证。

Review > Spelling（F7）会选中页面上所选的或第一个文本形状，并打开启用了浏览器原生拼写检查（`spellcheck`）的形状文本编辑器；不捆绑词典，也不会自动遍历其他形状。
Review > Language 用校对语言（Char.LangID）标记所选形状的文本。宿主应用提供 `customization.proofing.thesaurus` 时，Review > Thesaurus 会显示同义词；否则该命令保持禁用，因为没有捆绑同义词库。

## 富文本替换与固定页面大小核心，2026-10-09 {#rich-text-replacement-and-fixed-page-size-core-2026-10-09}

源范围替换现在会在段落内保留受支持的字符格式。现有的限定范围规划器会发出这些命令，而段落分隔仍使用纯文本写入器。二十四个富文本原生输出和 18 个纯文本输出相符，并可在 Visio 16 中重新打开。
字段、富文本段落删除、段落分隔更改以及相互冲突的标记边界仍会以原子方式拒绝。

页面大小命令选择固定/自定义的绘图尺寸，而不移动形状，也不更改打印机纸张。原生比较和重新打开的证据涵盖固定尺寸、大小模式以及一个核心创建的文档，共 28 个输出。
受影响或未知的页面大小公式依赖项会被拒绝。

## 页面设置、背景与分页符，2026-10-09 {#page-setup-backgrounds-and-page-breaks-2026-10-09}

Design > Page Setup 通过核心的页面编辑工作，每个都是一个可撤销的步骤：Orientation 交换页面并写入 PrintPageOrientation；Size 以页面的方向提供 Letter、Tabloid、Legal、Statement、
Executive、A3、A4、A5、B4、B5、ANSI C-E 和 ARCH C-D，Fit to Drawing（页面调整为顶层形状的范围，可移动的形状在同一事务中被移到其上；粘合的连接线会跟随；任何其他无法移动的形状都会使该适配被拒绝），
以及 More Page Sizes。Auto Size 切换 DrawingResizeType（1 为开，2 为关）；开启时，若创建、移动、调整大小、粘贴或复制使形状超出右边缘或上边缘，页面会按整个打印页块增长
（保存的纸张减去其边距，按打印缩放，否则为页面大小）。Visio 还会通过移动页面原点向左和向下扩展页面；这里没有这样做，核心无法证明的增长会被跳过并给出诊断，而形状编辑仍然保留。

Page Setup 对话框（组启动器，以及 File > Print > Page Setup）编辑打印机纸张（PaperKind）及其方向、页面大小（自定义、标准、与打印机纸张相同或适应绘图内容）、绘图比例
（以 in、ft、mm、cm 或 m 为单位的 PageScale 和 DrawingScale；物理页面保持不变，形状保持其绘图单位，因此像 ThePage!DrawingScale 这样的依赖公式会被拒绝）和页面属性
（名称、按 Visio 选项卡顺序的前景/背景类型，以及 BackPage 背景）。边距、打印缩放、打印机以及预定义的建筑/工程比例列表不可编辑。纸张表只识别常见的 DMPAPER 代码。

Backgrounds 以及 Borders & Titles 是此查看器自己的小型设计（Solid、Band 和 Verticals 背景；Simple、Banner 和 Underline 边框），而不是 Visio 的模具母版。与 Visio 一样，
它们会创建一个名为 VBackground-n 的背景页面，通过 BackPage 分配它，并在其上绘制普通的本地矩形；Background Color 为已应用的背景重新着色。标题是以页面名称初始化的普通可编辑文本：
它不是 PAGENAME 字段，不会跟随之后的重命名。这些形状使用显式大小，因此之后调整页面大小时它们不会重新适配（请再次应用设计）。使用自己的、非 VBackground 背景页面的页面会被拒绝。
No Background 和 No Border 会移除这些形状；VBackground 页面在为空且没有其他页面使用它时会被删除。

View > Page Breaks 会按保存的纸张、方向、边距和打印缩放，从左上角开始平铺，在打印页分割页面之处绘制虚线。没有保存的 PaperKind 时，假定为 Letter（复选框的工具提示会这样说明）。
Visio 实际的页块原点、居中和重叠没有重现，且这些内容尚未在 Visio 中重新打开。

## 限定范围的替换与零权重 SVG 输出，2026-10-09 {#scoped-replacement-and-zero-weight-svg-output-2026-10-09}

共享的 Find/Replace 控件支持字面的区分大小写匹配、所选内容/当前页面/所有页面范围、当前替换以及原子的 Replace All。范围令牌在自有结果导航期间保持有效，同时拒绝过期的源或手动意图。
全部六个原生绑定暴露相同的控制器操作以及响应式的文档/选择回调。不受支持的匹配文本会使整个源批次被拒绝。核心替换输出与 18 个原生 Characters 范围用例相符，并可在 Visio 16 中重新打开；
原生对话框遍历、富文本替换、大小写折叠和全字匹配仍未完成。共享 UI 检查和完整的 861 个用例的浏览器运行均通过（146 个启用，715 个可选的原生捕获被跳过）。
已安装的原生句柄执行相同的替换计划和响应式 hook。另一个复现的取消所有权竞态已修复，并由 41 项针对性的控制器/适配器检查覆盖。生产构建、全部六个替换浏览器工作流以及最终的九个 tarball 已安装消费者检查
在此修复之后再次通过。

静态 SVG 现在应用经测量的零权重策略，而不改变原始源宽度：原生的零权重以 0.75 磅导出，而非零的细线保持字面值。十二个原生用例通过核心和共享的 DOM 导出器，
包括点线端帽变体和填充箭头的回缩。这并不能证明原生的实时、栅格或打印细线一致。

## 绘制图案、透明度与原生虚线，2026-10-09 {#paint-patterns-transparency-and-native-dashes-2026-10-09}

共享的 Line 菜单现在提供 No Line 和内置图案。Fill & Line 提供填充图案 0-24、背景颜色、线条图案 0-23，以及前景/背景填充透明度加线条透明度。它把更改过的字段作为一次所选内容编辑提交，
保留未触及的混合值和精确的撤销字节。全部六个原生句柄使用现有的通用编辑 API 和响应式 hook。

核心保留受保护的单元格、无关的样式、文本和几何；透明度使用原生的半百分比舍入。支持普通的继承实心主题。活动的渐变透明度/背景编辑需要显式的绘制替换。
原生编辑/重新打开的证据涵盖三种绘图比例下的 54 个用例。另外，432 个原生 SVG 用例确立了所有图案、三种端帽、两种描边权重和三种比例下的内置虚线长度和端帽映射。方点保持其固定的 0.01 磅长度。
完整的栅格相等性、自定义线条图案以及所有渐变编辑行为都不在此证据范围内。核心/UI 回归、严格检查、原生绑定、生产构建和九个 tarball 已安装消费者检查均通过。
全部六个已安装的原生挂载验证了每个受支持的填充图案、原始不透明度、No Line 后接图案 23、文档事件、保留的选择和精确的字节撤销。六个针对性的绘制属性浏览器工作流通过；
完整的生产运行通过了 140 项启用检查，跳过 715 个可选的原生捕获用例，无失败，用时 7.4 分钟。

自 2026-12-27 起，会绘制图纸自行定义的图案：单元格值为 254 和 `USE("name")` 的线条图案、填充图案和
线端。当图纸带有指定的母版时，核心会读取它（`custom-patterns.ts`，与其他仅部分图纸需要的代码位于同一
分块中），并按照在 Visio 16 中实测的母版 `PatternFlags`，把重复单元作为轮廓添加到形状的几何图形中
（`custom-patterns-native.md`）：填充图案从形状所显示的全部节的外框左下角开始，线条图案径直跨过
线条中的缺口。每个形状、页面和图纸中图案可添加的内容都有上限。超过上限的图案保留普通绘制，并给出提示。
保存时单元格和母版保持原样。尚存的差异列在对等检查清单中。

## 固定大小文本工具与逻辑文本，2026-10-09 {#fixed-size-text-tool-and-logical-text-2026-10-09}

Home Text Tool 和 Insert Text Box 现在在拖动出的固定大小文本框上共享纯文本草稿。点击已有形状会显示文本编辑控件。矩形、椭圆和线条的创建共享捕获的意图、原子的源接受以及创建后选择的历史记录。
页面、源、选择、缩放、可见性和取消的更改会取代过期的绘制草稿和待处理的创建。每个原生绑定都会收到此共享 UI；全部六个通用 `applyEdits()` 句柄也接受必须带文本的 `create-text-box` 命令。

核心拥有源的创建、已保存的默认文本样式、几何规划以及依赖/保护准入。新的文本框会显式设置 `FillPattern=0` 和 `LinePattern=0`；仅有线条颜色无法启用其轮廓。纯文本替换遵循有效的 `LockTextEdit`，
并拒绝受影响或未知的文本依赖项。VSDX 逻辑文本会移除一个结构性的末尾段落标记，同时保留有意的末尾 LF 字符和带样式的空白段落；旧版 VSD 的行为保持不变。

Insert > New Page 把现有的空白页面源命令暴露在 Insert 选项卡上。原生逻辑文本的证据涵盖十个已保存的输入和四十个核心写入器输出，包括原生重新保存/重新解析。另一个 24 个用例的原生固定框 API 检验，
在三种绘图比例下验证了默认和自定义的 Text Only/Arial 18 pt 已保存样式、实际核心输出和原生重新打开。核心/UI、严格检查、原生绑定、生产构建和全部六个已安装包工作流均通过。
完整的生产浏览器套件通过了 134 项启用检查，跳过 715 个可选的原生捕获，包括全部六个 Text Tool 和调整大小工作流。Text Tool 的 GUI 默认值、自动调整大小、更广泛的模板/主题默认值、
富文本内容编辑、文本旋转手势以及完整的 Visio 文本布局仍未验证。有界的证据见[验证](/verification)。

## 锚定调整大小与数值 Size & Position，2026-10-09 {#anchored-resize-and-numeric-size--position-2026-10-09}

共享的指针工具现在提供八个单选调整大小手柄。核心沿已保存的旋转/镜像本地坐标轴计算固定的对侧锚点，并在变更之前证明所得的源尺寸、按比例的本地销钉和依赖缓存。预览只改变选择框；
释放是一个历史事务。没有锚点的现有 `resize-shape` 命令保留其固定旋转销钉的行为。

View > Task Panes > Size & Position 以绘图英寸编辑 X/Y 和尺寸，以逆时针度数编辑角度。Enter 或失焦会提交一个有效字段；与当前值完全相同的输入会保留字节/公式/历史记录。
草稿在同一源/选择上的无关重新渲染期间保留。较新的源/页面/选择意图和取消会取代待处理的编辑。同一个共享组件为全部六个绑定提供这些控件。

准入限定于以源为依据的普通本地、未分层、未粘合的 2D 叶子形状。受保护的单元格、不安全的公式、非按比例的受保护本地销钉、依赖尺寸的旋转/翻转更改以及受影响的文本字段可能会以原子方式拒绝。
组、母版、外来对象、多形状调整大小、完整内容的调整大小预览、吸附、纵横比修饰手势、数值公式/单位字符串输入以及销钉位置编辑仍未完成。原生的源和重新打开证据记录在[验证](/verification)中；
它并不能证明完整的 Visio 行为或视觉一致性。（2026-10-30 更新：多选调整大小、平面本地组的锚定调整大小以及带 Alt 绕过的移动吸附已落地；嵌套、旋转和模具的组成员、纵横比修饰手势以及调整大小对齐提示
仍未完成。见 `docs/project/parity-checklist.md`。）

## 空白绘图与指针手势，2026-10-09 {#blank-drawings-and-pointer-gestures-2026-10-09}

File > New > Blank Drawing、Ctrl+N 和全部六个原生句柄会通过共享的加载生命周期创建一个可编辑的单页 VSDX。核心负责包的生成、声明的字体/样式默认值以及物理页面尺寸。
原生 Visio 16 打开并重新保存了三种纸张尺寸下的空白和矩形固件。模板、主题图库以及其他 New 文档类型仍未完成。

指针工具现在可以在一个历史步骤中预览并提交单个或多个本地 2D 形状的移动。在空白页面上拖动支持带附加修饰键的完全包围框选。源/页面/选择的更改会取消手势和待处理的源接受。
受保护的目标会使整个移动被拒绝。母版、组、图层、外来对象和已粘合的连接线仍不在指针移动范围内；调整大小手柄现在有上文所述的独立且有界的证明；路由仍不受支持。
（2026-10-30 更新：已粘合的连接线现在会跟随被移动的形状，直角连接线会绕开放在其路径上的形状（`edit-connector-follow.ts`、`edit-connector-reroute.ts`），母版实例可原生移动和调整大小；
Visio 保存的文件中的连接线对于几何编辑仍被拒绝。）

纯删除批次现在允许完全位于被移除集合内部的引用。保留的引用、元数据和 Connect 记录仍会被拒绝，并在变更前检查所有目标的保护。原生删除和核心 Cut/Paste 重新打开
涵盖三种绘图比例下的九个用例。混合的编辑/删除事务保留先前的顺序策略；连接线修复仍未完成。

## 形状剪贴板，2026-10-09 {#shape-clipboard-2026-10-09}

Copy、Cut 和 Paste 现在通过共享的 Web 组件和每个原生绑定句柄运行。Home、上下文菜单、Tell me、键盘和原生剪贴板事件使用同一个 DOM 适配器。核心在 worker 中捕获源 XML；
粘贴会验证实际负载，分配新的 ID/名称，并在一个历史步骤中选中结果。Cut 仅在剪贴板写入成功后才删除。访问被拒绝、受保护的删除和被取代的操作都有明确的反馈。
文本输入保留原生的剪贴板行为。

这是使用有界的、带版本的 `text/plain` 负载的查看器形状剪贴板支持。它不是与原生 Microsoft Visio 剪贴板的互操作。被捕获的普通本地未粘合 2D 叶子形状在其原件被编辑或删除后仍然有效。
粘贴要求字体/样式/主题定义和页面设置、序号、背景上下文和绘图比例相匹配。组、母版、图层、外来内容、所选内容之外的引用以及不受支持的公式仍被拒绝。Paste Special、
资源导入、跨比例放置以及原生粘贴层叠仍未完成。精确的约定和证据见 [API](/zh/api#shape-clipboard) 和[验证记录](/verification)。

## Format Painter 与 Change Case，2026-10-09 {#format-painter-and-change-case-2026-10-09}

Home > Clipboard > Format Painter 复制单个所选形状的填充（实色、经典图案、背景颜色、透明度或 No Fill）、线条（颜色、粗细、图案、透明度）和文本格式（字体、大小、颜色、粗体、斜体、下划线、
删除线、对齐、左缩进和项目符号），采用现有的整形状 `format-shape` 和 `format-text` 编辑。单击会对下一个所选内容（一个形状或多选）应用一次；双击会使其保持开启，直到按 Escape 或再次点击该按钮。
按钮在待命时显示按下状态，每次应用都是一个原子、可撤销的事务。文本格式取自第一个文本段和第一个段落，并应用于目标的全部文本，因此各文本段之间的差异不会被复制。没有文本的目标只会收到填充和线条格式，
因为核心的文本格式编辑拒绝创建 Text 元素。渐变、箭头、阴影、圆角和主题效果目前还没有编辑命令，因此不会被复制；播报和工具提示会说明跳过了什么。
源和目标遵循现有的格式准入规则（没有母版、组、外来图像或图层的本地叶子形状），并且字体必须已在绘图中声明。

Home > Font > Change Case 提供 Sentence case.、lowercase、UPPERCASE、Capitalize Each Word 和 tOGGLE cASE。转换由 `ooxml-core/text` 中与格式无关的 `changeTextCaseRanges` 完成；
Visio 命令发出的 `replace-text-ranges` 会在每个文本段和行边界处拆分，因此富文本段保留各自的格式和标记，而不会被展平。字段、没有本地 Text 元素的形状以及其他范围编辑拒绝情形都会如实报告。
大小写转换按码位进行，并带有句子和单词上下文；Visio 自己的例外情形（例如缩写之后的句子检测）没有被精确重现。

证据：核心 `text/change-case.test.ts`、`visio/ui/change-case.test.ts` 和 `visio/ui/format-painter.test.ts`（编辑、保存和重新解析），以及共享 UI 的 `viewer-format-painter.test.ts`。
尚未通过原生 Visio 保存/重新打开进行检查。

## 开始选项卡的格式设置、选择与排列，2026-10-09 {#home-formatting-selection-and-arrangement-2026-10-09}

“开始”功能区现在通过有源码支撑的编辑来处理字体系列/字号、增大/减小字号、加粗、倾斜、
下划线、删除线、字体颜色、项目符号、缩进、含两端对齐在内的水平/垂直
文本对齐、纯色填充、线条颜色/粗细，以及置于顶层/上移一层和置于底层/下移一层。
六个绑定使用同一个 Web 组件、worker、历史记录和 VSDX 导出路径。
React 和 Vue 的状态订阅也会跟随查看器的替换；React、Vue、Angular、Svelte 和 Solid
继续提供原生响应式状态，vanilla 则提供订阅。

有序多选在六个绑定中共享，支持追加点击、
全选、Escape、不可变的 `selection-change` 事件和原生状态 hook。
格式设置和删除会以原子方式作用于整个选择。六个对齐操作
以第一个选中的形状为参照。水平和垂直间距
采用相等的边缘间隙，按形状中心排序，中心相同时按选择顺序。
排列目前接受带有已保存销钉的普通本地叶子形状，
不包括组、母版、分层形状和已粘合的连接线。受保护的
目标会使整批操作被拒绝。单目标编辑面板和叠放次序命令
在多选时仍保持禁用。

格式设置目前接受普通本地叶子形状。整个形状的文本
格式设置会更新有效的字符/段落行，同时保留混合
的文本段标记、无关的样式位和受支持的缓存字段。字符、
段落和垂直操作会验证各自受影响的源部分。
字号步进要求字号一致；显式的字号选择器可以设置
混合字号的文本。字体必须已在绘图中声明。受保护的单元格、
有歧义的行、不受支持的继承以及受影响的公式
依赖都会使事务被拒绝。叠放次序编辑接受显示层级带 0 中
普通的本地顶层同级形状；图层、母版、组、外来形状
以及动态/容器依赖仍在该编辑范围之外。未触及的包
负载会被保留，成功的编辑参与撤销/重做。

“复制”可通过“开始”的“粘贴”菜单、形状上下文菜单、“告诉我”、
Ctrl+D 以及每个原生绑定的 `duplicateSelection()` 方法使用。核心会克隆
已接受的本地、未粘合的 2D 叶子 XML，赋予新的 ID 和名称，保留源的
叠放次序，并重映射受支持的、被复制形状的引用。原生偏移量
为向右和向下 0.33 绘图英寸，与页面比例无关。副本在一次可撤销的事务中
成为新的选择；较新的用户选择意图优先于
待处理的工作或历史记录恢复。组、母版、图层、外来形状
和不受支持的公式依赖仍不在复制的接受范围内。

证据：核心 `edit-formatting.test.ts` 和 `edit-shape-order.test.ts`，共享 UI
`viewer-formatting.test.ts`、`viewer-arrangement.test.ts`，六个绑定均有的
`state-lifecycle.test.ts`，以及浏览器工作流 `ribbon-formatting.spec.ts` 和
`multi-selection.spec.ts`。原生 Visio 16 的保存/重新打开检查涵盖了格式设置
单元格和全部四个叠放操作（三种绘图比例）、全部八个
排列操作（三种比例），以及 34 个分布重叠/并列用例。
[验证记录](/verification)描述了确切的范围和数值
界限。一般的原生视觉和文件兼容性仍未得到证明。

“组合”和“取消组合”可通过 Home > Arrange > Group、形状上下文
菜单、“告诉我”、Ctrl+Shift+G 和 Ctrl+Shift+U 使用。核心的 `group-shapes` 编辑会把
两个或更多已接受的顶层本地 2D 树包裹在新的 `Type="Group"` 工作表中，该工作表的
销钉、宽度和高度界定成员旋转后的对齐框，它被放在
最上层成员的叠放位置，并且只把成员的销钉改写为组本地的
英寸。`ungroup-shape` 通过组的销钉、旋转和翻转把直接成员还原到页面坐标
（角度和翻转单元格会被精确地重新合成），并
把原生的组缩放成员公式（例如 `Sheet.N!Width*0.5`）转换为其
缓存值。两种编辑都不会改变每个成员已解析的页面空间变换。顶层组
可以（通过指针拖动或“大小和位置”窗格）作为一个工作表移动；
首次点击成员会选中其最外层的组，再次
点击会向下子选择一层，与 Visio 一致。两种编辑都是单次可撤销的
事务，新的组或原来的成员会成为选择。
母版、线条和其他 1D 工作表、外来对象、分层的
成员、LockGroup 或其他生效的保护、读取成员销钉
（取消组合时为其旋转和翻转）的公式、动态或引用页面的成员
公式、对已移除的组的引用，以及自带几何图形或
文本的组，都会被拒绝。成员写入的是普通值，而不是 Visio 的
组缩放公式，因此调整组大小或翻转组在此仍不受支持
（2026-10-30 更新：平面组的锚定调整大小和旋转现已可用，见 `edit-group-resize.ts`
和 `edit-group-rotation.ts`；翻转和嵌套组仍不受支持），
这些组在原生 Visio 中的组调整大小行为也未经验证；“添加到
组”、“从组中移除”、容器行为以及原生保存/重新打开的验收
仍未完成。证据：核心 `edit-group.test.ts` 和 `ui/shape-group.test.ts`，
共享 UI `viewer-grouping.test.ts`。

剩余的功能包括原生剪贴板互操作、更广的
排列接受范围、母版覆盖与替换、连接线
路由/粘合、字符范围文本编辑、主题字体和效果、棱台和 3-D 效果、“数据”选项卡命令、Visio 规则集和校对，以及
下文标为缺失的其他能力。

叠放范围遵循 Microsoft 文档中记载的
[DisplayLevel 层级带](https://learn.microsoft.com/en-us/office/client-developer/visio/displaylevel-cell-shape-layout-section)，
并拒绝其结果依赖
[容器 z 序](https://learn.microsoft.com/en-us/office/client-developer/visio/containersheetref-function)的动态容器查找。

## 棱台、3-D 旋转、Embellishment 和主题箭头，2026-10-30 {#bevel-3-d-rotation-embellishment-and-theme-arrowheads-2026-10-30}

Effects > Bevel 和 Effects > 3-D Rotation 已启用，并会写入 Visio 的单元格。证据来自
通过 COM 访问的 Visio 16（单元格名称、取值范围）及其栅格导出（Visio 实际绘制的内容）；Visio 自己的 SVG
导出会忽略这两种效果。

- Bevel 写入 `BevelTopType`（1-12）、`BevelTopWidth` 和 `BevelTopHeight`（6 pt，以点为单位，带
  `PT` 单位）。编号为库中的顺序，读自类型 1-12 的渲染结果：1 Circle，
  2 Relaxed Inset，3 Cross，4 Cool Slant，5 Angle，6 Soft Round，7 Convex，8 Slope，9 Divot，
  10 Riblet，11 Hard Edge，12 Art Deco（由肉眼从渲染结果中识别；1、2 和 5 是
  确定的，其余按库中顺序推定）。渲染器用 SVG
  漫反射光照叠加层来近似（`render-bevel.ts`）：光从左上方照射，两种内凹
  类型反转，硬质类型的轮廓更窄。它不会重现 Visio 的轮廓、材质、
  等高线，也不会重现棱台与旋转组合时 Visio 绘制的挤出效果，并且强度
  会随缩放略有变化。底部棱台或等高线只读取并报告，不绘制。
  `Themed` 棱台单元格不会从主题读取：已安装的 Visio 16 主题（Office Theme、
  Facet、Organic 等）的 `a:sp3d` 只带有挤出和等高线颜色，没有
  `a:bevelT`。
- 3-D Rotation 写入 `RotationXAngle`、`RotationYAngle`、`RotationZAngle` 和 `Perspective`
  （弧度，带 `DEG` 单位）。九个预设使用我们自己的、以 Office
  库命名的角度；Visio 确切的预设角度未经验证。绘制采用围绕形状中心的平行投影
  （`visioRotation3dMatrix`），并对照 Visio 的栅格导出核对过：X 压缩
  宽度，Y 压缩高度，X 与 Y 一起使形状发生剪切、右侧下沉，Z 逆时针旋转，且
  `RotationType` 0 到 2 的绘制效果相同。透视缩短和挤出都不绘制（透视
  预设按平行方式绘制，PDF 导出会说明这一点）；`KeepTextFlat` 使文本
  不参与变换，其阴影遵循 `flat-text-shadow-native.md` 中的规则。组的子形状不会随组一起旋转。
- PDF 导出会跳过棱台叠加层并报告这一点；旋转矩阵会被导出。SVG 导出
  带有这两种近似。
- Embellishment：`EmbellishmentIndex` 是页面单元格，在 Visio 16 中不会改变任何已解析的形状单元格
  （在带主题的形状上设为 0-4，然后读取填充、线条、阴影、棱台和发光）。在主题部分中，
  该数值是每个 `vt:variationStyleScheme` 的 `embellishment` 属性（Office Theme 的
  四个变体上取值为 1、2 和 3），因此将 Low、Medium 和 High 对应为 1、2 和 3 与
  文件一致。无法从该单元格得到可绘制的装饰几何图形；这些变体所改变的内容（填充、
  线条和效果样式索引）已经被解析。使用 Visio 的 Embellishment 库时它会对 `VariationStyleIndex`
  做什么，无法通过无头方式驱动得出。
- 主题箭头：已安装的 Visio 16 主题在连接线方案中没有 `a:headEnd` 或 `a:tailEnd`，
  带主题的连接线的箭头单元格是字面数字。`Themed`
  的 `BeginArrow` 或 `EndArrow` 采用主题 `vt:lineEx` 的代码和尺寸，仅适用于已布线的连接线且
  `QuickStyleType` 为 3 时；Visio 忽略 `a:headEnd` 和 `a:tailEnd`（2026-12-27 实测，
  `src/core/visio/__fixtures__/theme-paint-native.md`）。

## 透视、挤出、等高线和主题棱台，2026-10-31 {#perspective-extrusion-contour-and-themed-bevels-2026-10-31}

证据来自通过 COM 访问的 Visio 16（单元格名称、取值语义）及其栅格导出。渲染
仍然与 Visio 不是像素级一致：下面的数字是对少量渲染结果的拟合。

- 单元格：除上一条目的单元格之外，还有 `BevelDepthSize`（长度，PT）和 `BevelDepthColor`（挤出）、`BevelContourSize` 和
  `BevelContourColor`。`BevelBottomType/Width/Height` 也
  存在。`RotationType` 0、1 和 2 的渲染效果相同。仅当
  `BevelTopType` 为 1-12 时，Visio 才绘制深度和等高线（对没有顶部棱台的形状设置深度，或只设置等高线，在导出中
  没有任何变化），即使棱台大小为零也是如此，因此读取器会把大小为零的棱台保留为
  “实心”标记。仅有底部棱台，或底部与顶部棱台同时存在，对正对视角的形状没有
  任何改变。
- 透视：`Perspective` 是视场角，上限为 120 度。在 3x2 in、6x2 in、
  1.5x1 in 和 3x6 in 的形状上以 30、60 和 100 度测量，近边和远边的缩放比例遵循
  `f / (f - z)`，其中 `f = 6.36 in / tan(fov / 2)`，与形状大小无关，形状
  中心固定。RotationXAngle 是绕垂直轴的旋转（正值使右侧更近），
  RotationYAngle 是绕水平轴的旋转（正值使顶部更近），然后是
  页面平面内的 RotationZAngle。这是刚体旋转，因此旧的平行矩阵是其
  `f -> infinity` 的情形（已有单元测试）。带透视或挤出的形状按其
  投影并展平后的轮廓绘制（`solid-3d.ts`、`render-solid.ts`），因此轮廓是折线。
- 所有填充节构成一个奇偶规则区域（`hole-effects-native.md`）：孔洞内部有侧壁，且
  轮廓相交处侧壁换边（`extrusion-walls.ts`，每个形状最多 1,000 条边和交点之间的 4,000 段，
  每页最多比较 2.5 亿对边；超出后每个轮廓按实心计，并给出通知）。实体每页最多占用 50,000 条路径，
  独立于该页的 60,000 个其他节点。
- 挤出：沿远离观察者的方向延伸；背面轮廓是同一形状位于 `z = -depth` 处，
  可见的侧面会做背面剔除，并由远及近绘制。偏移量与所测角度下的 Visio 一致
  （深度 30 pt、35 度：图中为 0.4 in * sin 35）。侧面亮度是对四张
  渲染结果的拟合（右侧暗，顶部略暗，底部亮），不是 Visio 的光照；Visio 用渐变
  为各面着色，并遵循 `BevelLightingType`/`BevelMaterialType`，这两者不会被读取。
- 等高线：绘制为挤出的轮廓剪影，以等高线大小的两倍描边，置于各面之下。
- 主题棱台：`Themed` 的 `BevelTopType`、`BevelTopWidth`、`BevelTopHeight`、`BevelContourSize`
  或 `BevelContourColor` 读自所选效果样式的 `a:sp3d`（`bevelT` 预设名称
  按库中顺序映射到类型 1-12，`contourW`，`contourClr` 中的 `phClr` 为形状填充）。
  Visio 16 随附的主题（已检查 Facet）的 `a:sp3d` 只有 `extrusionClr` 和
  `contourClr`，因此对它们不绘制任何内容；带 `bevelT` 的主题在生成的
  主题上有单元测试，没有真实文件的证据。
- UI：3-D Rotation 库新增 Perspective Above、Below、Heroic Left 和 Heroic Right，
  使用我们自己的角度（未与 Visio 的库核对）；“设置形状格式”窗格的“效果”部分新增
  3-D 深度和等高线大小字段（颜色可通过编辑设置，但窗格中尚无
  相应控件）。
- PDF 导出把投影后的轮廓、挤出和等高线绘制为普通路径，并报告
  文本和图片使用平行投影；棱台光照叠加层仍被跳过
  并予以报告。
- 仍未完成：棱台轮廓和光照、材质、侧面渐变、底部棱台的
  效果（从正面看不到）、让子形状随组旋转、文本和图片的透视。

## 棱台轮廓、光照、Office 旋转库和投影内容，2026-10-31 {#bevel-profiles-lighting-the-office-rotation-gallery-and-projected-content-2026-10-31}

证据来自通过 COM 访问的 Visio 16（单元格、栅格导出）和通过 COM 访问的 PowerPoint（Office
预设相机）。渲染仍然与 Visio 不是像素级一致。

- 3-D Rotation 库：Visio 的库无法通过 COM 访问，因此遵循 Office
  库。PowerPoint 的 `ThreeD` 对象以 X、Y、Z 和视场角给出每个 ECMA-376 `presetCameraType`
  （透视相机为 45 度，极端的 heroic 相机为 80 度，平行相机则没有）。
  在两个产品中用相同的数值渲染同一个三角形表明，
  Visio 的 `RotationXAngle` 和 `RotationZAngle` 是 PowerPoint 的 `RotationX` 和
  `RotationZ` 的相反数，而 `RotationYAngle` 相同，因此预设存储为
  (-X, Y, -Z)，`Perspective` 为视场角（`rotation-presets.ts`）。列表现在是
  No Rotation、Isometric Left Down、Right Up、Top Up 和 Bottom Down、Off Axis 1 和 2（Left、
  Right、Top），以及 Perspective 组（Above、Below、Left、Right、Relaxed、Relaxed Moderately、
  Contrasting Left 和 Right、Heroic Left 和 Right、Heroic Extreme Left 和 Right）。先前
  自创的角度（Off Axis Left 和 Right，60 度和 90 度透视）已移除。斜视
  相机读数为 0, 0, 0，没有旋转单元格形式，因此不提供。未验证：
  点击 Visio 自己的库时它写入的值，以及确切的库顺序。
- 棱台光照：`BevelLightingType` 在 Visio 16 中取 0 到 16；0、1 和 16 渲染效果相同，
  2 到 15 是其他库中的光源。对每一种，测量了 Angle 棱台的面和四个小平面
  相对于未打光填充的差异，`bevelLight` 用一个方向光和一个环境项拟合这些数据
  （`bevel-shading.ts`）。光源的颜色（暖色、冷色）被忽略；
  在 Visio 中裁切为白色的项会被限制上限。`BevelMaterialType` 7 为平面（无着色），
  9 到 11 使面向白色提亮并柔化着色，8 渲染为白色（予以报告，按
  默认方式绘制），其余接近默认。`BevelLightingAngle` 没有改变导出结果。
  （2026-12-27 更新：当光照类型为 1 到 15 时它会改变结果，见下一节。）
- 棱台轮廓：12 种类型各有一条高度轮廓 h(t)，由肉眼根据 0.3 in 棱台的导出结果
  塑造（凸、凹、阶梯、沟槽等特征）。SVG 滤镜对形状的
  alpha 做模糊，通过一张表把它映射为轮廓高度（该表抵消模糊的 S 曲线，
  `bevelHeightTable`），再用 `feDiffuseLighting` 打光；只绘制偏离
  平面的部分。这取代了固定的模糊叠加层。转角是圆角而非斜接，
  强度仍略微依赖缩放（SVG 光照基于设备像素，假定名义上每
  英寸 96 个）。
- 透视下的文本和图片：用最小二乘法对形状外框的投影拟合出一个仿射矩阵，
  以中心为锚点（`projectionMatrix`）。它跟随透视缩短和
  剪切，但不跟随收敛，因此内容在转角处可能略微偏离投影后的轮廓。平行旋转
  保持精确。PDF 报告会指明这一点。
- 组：带 3-D 旋转的组，其子形状被包裹在同一个拟合矩阵中，因此它们
  随组一起旋转（平行旋转时精确，透视下为近似）。子形状自身的旋转在内部
  合成。嵌套组通过嵌套来合成。（2026-12-27 更新：Visio 忽略子形状自身的旋转，见下一节。）
- PDF 导出仍跳过棱台着色（报告现在说明的是轮廓和光照），并导出
  拟合的矩阵和投影后的轮廓。
- 仍未完成：Visio 自己的库取值、斜视预设、精确的棱台轮廓和斜接转角、
  光源颜色、材质 8、文本、图片和组子形状的逐点投影、
  与缩放无关的强度。

## 棱台面、旋转的组与深度顺序，已对照 Visio 16 检查，2026-12-27 {#bevel-faces-turned-groups-and-depth-order-checked-against-visio-16-2026-12-27}

在生成图纸的 Visio 16 PNG 导出上测量（`__fixtures__/bevel-scene-native.*`，由
`scripts/office/visio/record-visio-bevel-scene.ps1` 录制，另有涵盖每种类型、光源、材质和尺寸但未提交的页面）。
本节与上文各节不一致时，以本节为准。

- **黑色面。** 在 Chromium 中，大多数带棱台的形状面几乎为黑色，或在光源 5 到 8、11、14 和 15 下为白色。
  Chromium 把经过元素变换的 SVG 光源高度取为 x 和 y 缩放的平均值，在页面的 y 翻转下该值为 0，因此无论缩放、
  尺寸或类型如何，面都得不到光照；resvg 和 librsvg 能正确绘制同一文件。它还会把 `surfaceScale` 乘以用户单位，
  使以英寸度量的坡度陡了 96 倍：即边缘内侧的黑环，而 Visio 并不绘制它。滤镜现在在未镜像的页面像素中运行
  （`bevel-lighting.ts`），因此不再依赖缩放。在默认光源下，Chromium（1、2 和 3 个设备像素）、resvg 和 librsvg
  中每种类型的面与 Visio 的差异都在 255 中的 7 以内。未测试 Firefox 和 Safari。
- **光照方向。** 光源随形状及其组一起旋转和翻转。当 `BevelLightingType` 为 1 到 15 时，`BevelLightingAngle`
  使其顺时针旋转；没有该类型时不起作用。会使面变暗的光源现在会使其变暗。
- **轮廓。** 12 条高度轮廓由 0.5 in 棱台的亮度积分得出。Cross、Convex、Slope、Soft Round、Hard Edge、
  Riblet、Divot 和 Art Deco 此前形状有误。宽度超过形状一半的棱台会像 Visio 那样在中间被截断。Word 的 3-D
  图片 PDF 导出使用相同的轮廓；这些轮廓仅在 Visio 中测量过。
- **旋转的组是一个场景。** 每个成员都以组的相机、围绕组的中心逐点投影。成员自身的旋转以及内部组的旋转会被忽略，
  因此面板不再被旋转两次。仅 `Perspective` 就能使组成为场景。`KeepTextFlat` 只对组自身的文本起作用
  （`scene-3d.ts`）。
- **深度。** 带顶部棱台的成员在场景中保留其挤出；组的深度不向下传递。`DistanceFromGround` 在旋转前将形状朝观察者
  抬起，并跨组累加。成员中有实体时，无论绘制顺序如何，较近者覆盖较远者；扁平成员保持原有顺序，立在扁平成员上的
  实体仍在其上。旋转超过 90 度时，实体背面以较暗的填充封闭。被透视遮挡的侧面会省略，其亮度遵循对 16 种旋转的拟合。
- PDF 导出遵循投影、深度和顺序。它仍省略棱台的光照并予以说明。材质 7 不绘制棱台，而 Visio 仍会对其边缘稍加着色。
- 仍未完成：Visio 在曲面边缘和受光面上添加的高光、光源颜色、斜接转角、材质 8、默认光源以外的侧面、沿曲面侧边的渐变、
  相互穿插或共享一个面的实体（成员整体排序，而非逐面排序）、背面轮廓，以及随透视收敛的文本和图片。这些需要真正的
  3-D 渲染器或逐像素光照。

## 功能清单 {#capability-inventory}

完整的 Microsoft Visio 功能对等是目标，而不是当前的声明。快照：首次编写于 2026-10-09，更新至 2026-10-28（模具和标注 2026-10-15，编辑和历史记录 2026-10-28；协作和批注于 2026-10-22 重新验证）。未点名的行在 2026-10-09 之后未重新检查。

渐变保真度仍未解决：原生 PNG 捕获显示，双色标颜色
和沿路径的等高线与原生 SVG 导出不同。下文中与原生 SVG
的精确比较并不能证明原生栅格对等。68 例和扩展的 84 例栅格捕获，以及
未验证渐变栅格诊断，参见 verification.md。

线性渐变查看也涵盖原生的高度为零的线条形状。沿线、
垂直和旋转斜向的捕获在实时和便携式 SVG 的全部六条路径上都满足现有的内部
界限。保存/核心重新解析会在直接的直线移动期间以及移动无关的 2D 控件时
保留其绘制。原生的水平、对角、垂直和反向直线现在
通过共享的编辑和依赖路径移动，并保留中点和
长度公式。六条路径都涵盖控件、撤销/重做、下载和重新加载。
未被引用的本地线条也通过共享的 LockDelete 和引用
检查来删除，包含原生四条线的删除，以及六个绑定的历史记录/下载/重新加载
比较。移动检查包括本地和继承的端点锁定。
宽度单元格的调整大小现在接受已证明为本地直线的、Height 为零的正 Width。
原生赋值会保留端点单元格和中点/角度
公式，同时替换 Width 并重新计算几何图形/本地销钉。四种
原生朝向以及六个绑定的控件/历史记录/下载/重新加载比较
验证了缓存和姿态。调整大小后的渐变内部在全部六条实时/导出路径上都满足现有的原生 PNG
界限。非零的线条 Height、
更广泛的 1D 调整大小/移动公式、路由/粘合、箭头绘制、
点大小的描边以及原生 Office 重新打开的验收仍未完成。

共享的 `move-line-endpoint` API 现在可以在已证明的本地、未粘合的直线上，
以原生派生的变换公式编辑起点或终点坐标。八个原生
用例和十二个全框架 worker/历史记录/下载/重新加载场景验证了
缓存和姿态。指针端点手柄现在在释放时只提交一次相同的命令，
支持预览、取消，以及六个绑定的原生姿态/历史记录/保存/重新加载
比较。静态 Width 覆盖、翻转或重合的端点、更广泛的
公式以及已粘合连接线的路由仍未完成。原生 Visio 的吸附和键盘
端点操作仍未验证。原生绘图与页面
比例 0.5、2 和 3 在六个框架上共有 72 个不同的 API/指针工作流，
涵盖两个端点、撤销/重做、下载和重新加载。独立的原生 SVG
测量验证了物理纸张尺寸和已保存的端点，页面比例
元数据逐字节保留。其他比例和单位约定仍
未验证。原生端点赋值还验证了经 API 编辑、撤销/重做和保存/重新加载后的斜向线性描边绘制：
八个双色标/三色标的不透明和
半透明用例，涵盖六个框架、实时和便携式 SVG。内部误差
满足现有界限（最大四，平均低于 0.885），精确像素和
原生 Office 重新打开的验收仍未完成。同样的八个绘制用例也
通过了实际的指针编辑和已保存重新加载，覆盖全部六个框架，满足
不变的绘制界限和现有的四位小数指针几何约定。
其他渐变方向/角度和精确的指针绘制像素仍未完成。

共享的 `create-line` 命令会创建未粘合的直线，带有原生
由端点派生的变换、本地几何图形和 DocumentSettings 样式默认值。
画线沿用现有的矩形手势生命周期、共享的形状 ID
分配和物理页面转换；菜单和 Ctrl+6 可选中它。四种
原生朝向与核心公式、几何图形、样式和缓存姿态一致。
六条框架路径都验证了实际的拖动创建、撤销/重做、取消、
公开保存和重新加载，并有独立的原生 SVG 端点测量。
原生绘图与页面比例 0.5、1、2 和 3 现在在全部六条路径上都有创建比较，
包括延伸到纸张边缘之外的线条。线条
手势会保留这些端点，而不是将其限制在纸张尺寸内。
原生鼠标吸附、页面外的手势语义和可见性、
相邻线条的粘合、其他创建样式、其他比例/单位约定、
精确的绘制像素和原生 Office 重新打开的验收仍未验证。

Freeform（Ctrl+5）、Pencil（Ctrl+4）和 Arc（Ctrl+7）通过同一个共享的
`create-path` 命令绘制。核心（`path-fit.ts`、`ui/draw-path-plan.ts`）拟合
指针笔画：Freeform 用 Ramer-Douglas-Peucker 简化采样点，
并通过它们拟合平滑的三次线段；Pencil 在尖锐转角处把笔画拆分
为直线和圆弧；Arc 绘制拖动所跨越的、与坐标轴对齐的椭圆的
四分之一。终点落在起点 1/8 英寸以内的 Freeform 或 Pencil 笔画会闭合为
填充形状；开放路径不填充。拟合为单条直线段的笔画会变成普通线条。
该形状是本地 2D 形状，其唯一的 Geometry 部分只使用相对
行（RelMoveTo、RelLineTo、RelCubBezTo、RelEllipticalArcTo；圆弧的轴比为
公式 `Width/Height*k`），因此它可以移动、旋转、删除、撤销和
调整大小；调整大小只有在该比例得到证明且圆弧旋转为零时才接受这些行。
不受支持或未验证：Visio 对 Freeform 曲线写入 NURBSTo 或
SplineStart/SplineKnot，对 Pencil 圆弧写入 ArcTo，这些
都未重现；Pencil 在一次拖动内串联线段，不跨
多次拖动，也没有顶点编辑模式；Freeform 没有精度
设置；原生鼠标吸附未做推断，这些形状也尚未
在 Visio 中重新打开。

Connector 工具（Home > Tools > Connector，Ctrl+3）使用 `create-line` 加
`connect: { begin?, end? }` 绘制直线
连接线。释放在可见的、本地的顶层 2D 形状上的端点，会以原生动态
（形状到形状）粘合与之粘合：在被粘合的端点单元格上使用 `_WALKGLUE(BegTrigger,EndTrigger,WalkPreference)`，
并带有 `_XFTRIGGER(Sheet.N!EventXFMod)` 触发器、`ObjType` 2、
终点箭头（代码 4）和 `Connect` 行（`FromCell` BeginX/EndX，`FromPart` 9/12，
`ToCell` PinX，`ToPart` 3）。释放在空白画布上的端点保持未粘合。工具激活期间，
指针下的形状会作为粘合目标高亮显示。被粘合的端点位于彼此最接近的
对齐框边中点上（跳过相接形状的重合点对）；移动、
调整大小（包括锚定调整大小）、旋转或翻转被粘合的形状时，会在
同一个事务中遍历并重新计算连接线的端点、中点、长度和角度。
拖动连接线或其某个端点会解除受影响端点的粘合，删除被粘合的形状会移除其 `Connect` 行，并使
连接线的端点停留在原处，删除连接线会移除它的行。撤销
和重做使用普通的编辑历史。已粘合的页面保留格式设置、文本和
叠放次序编辑。

连接点和路由。Home > Tools > Connection Point（Ctrl+Shift+1）
会在点击本地顶层 2D 形状的位置添加一个 `Connection` 行，其公式为
`Width*x` 和 `Height*y`，因此该点会随调整大小而移动
（`add-connection-point`）；点击某个点会选中它，Delete 会移除它
（`delete-connection-point`），并就地解除与之粘合的端点，并把
后面的行连同引用它们的粘合一起重新编号。View > Visual Aids >
Connection Points 会以蓝色 x 标记显示每个形状的点（包括继承的母版行，
绘制得更淡）。释放在某个点 8 像素以内的连接线端点，
会以点到点粘合与之粘合：两个端点单元格上使用 `PAR(PNT(Sheet.N!Connections.Xk,
Sheet.N!Connections.Yk))`，并带有一个 `Connect` 行，其 `ToCell` 为
`Connections.Xk`，`ToPart` 为 100 加行索引（k 从 1 开始计行）。
把连接线的端点放在形状或点上会重新粘合它
（`glue-connector`）。新连接线默认是直角：采用 Visio 的
动态连接线单元格形式（Angle 0，`Width` 为 `EndX-BeginX`，`Height` 为
`EndY-BeginY`，`ShapeRouteStyle` 1，`ConLineRouteExt` 1），其正交
折线来自一个小型候选路由器，它让每个被粘合的端点沿其
边缘离开，并避免穿过两个被粘合的形状；被粘合的形状移动或调整大小时会重新计算路由，
移动预览会实时显示。Design >
Connectors 在直角（Right-Angle）、直线（Straight，`ShapeRouteStyle` 16，即直线单元格形式）和曲线
（Curved，`ConLineRouteExt` 2，一个 `NURBSTo` 三次曲线）之间切换所选连接线（以及新建的连接线）；Insert > Connector 选择样式
并启用 Connector 工具。所有这些都是普通的可撤销编辑。

限制：该路由器不是 Visio 的（它只避开可放置的形状，见上文相关一节；
平行连接线之间没有间距，也没有 Re-Layout）；直角和曲线
连接线不能调整大小、旋转或翻转（它们通过端点和
路由改变）；连接点只能添加到本地顶层 2D
形状并与之粘合，因此母版实例（其点来自母版）既不能
被粘合也不能被编辑，继承的点只能显示；
点不会添加到 1D 形状或组上；粘合之外读取
形状 `Connections` 单元格的公式会阻止删除其点；`ShapeRouteStyle` 和
`ConLineRouteExt` 的取值遵循 Visio 文档记载的常量，但 Visio 自己重新
打开这些连接线、点粘合以及 `Connections.Xk` 命名的情况
尚未验证；Visio 保存的文件中的粘合仍会被几何
编辑拒绝，因为它们的连接线是母版实例；不支持在拖动连接线
连同其被粘合的形状时保持粘合。View > AutoConnect
在顶部的单独一节中说明。

矩形创建现在共享线条命令的 DocumentSettings 样式
引用和继承样式的接受规则。原生的标准以及不同的自定义
线条/填充/文本默认 ID 验证了有效的矩形几何图形、颜色、线条
粗细和姿态。六条浏览器路径都将未选中状态的填充/描边颜色
和不透明度与原生 SVG 比较，然后验证撤销/重做和已保存的重新加载。
依赖形状的继承样式公式仍被拒绝。其他默认样式、
文本绘制、精确像素和原生 Office 重新打开的验收仍未验证。

共享的 `create-ellipse` 命令现在使用矩形的框变换
和绘图默认样式的构建方式。Ellipse 菜单和 Ctrl+9 使用
相同的手势生命周期、页面转换和 ID 分配器。原生的 DrawOval
控制点公式会被保留，规范的、与坐标轴对齐的本地椭圆
可以通过现有的依赖重算器调整大小。标准和自定义
样式引用验证了核心的创建/移动/调整大小，以及六个绑定的指针创建、
几何控制点、撤销/重做和公开的保存/重新加载。原生 SVG 的范围和
颜色比较涵盖基本的未缩放椭圆。原生绘图与页面比例
0.5、2 和 3 也涵盖了矩形/椭圆的指针创建以及椭圆的调整大小/移动、
历史记录和六条路径上的已保存重新加载。共享的页面转换被复用，
无关的包部分保持逐字节不变。矩形和椭圆
手势现在通过与线条相同的无界转换保留纸张之外的坐标，
而不是在纸张边缘使两个角塌缩。任意的控制点轴、
其他公式、其他比例和旋转后的浏览器创作、原生吸附、精确像素
和原生 Office 重新打开的验收仍未验证。

共享的 `rotate-shape` 命令也接受已证明的本地顶层 2D 组，
包括嵌套的后代。原生的父级角度赋值验证了自定义
枢轴在 30 度，以及绘图与页面比例 0.5 下两层组在 210 度。
子级的本地单元格和公式保持不变；共享的仿射
合成器和渲染器根据变化后的父级变换放置每个后代。
共享模型的接受规则现在为这些组树提供现有的指针手柄和
左/右四分之一圈菜单，以及角度控件。
翻转仍只接受叶子形状。这复用了现有的原子几何编辑、
保护、依赖、预览渲染器、worker 和历史记录路径。受变化后的 Angle 影响的后代依赖、母版、
外来对象、1D 后代和粘合仍被拒绝。原生吸附和
组选择语义、其他组编辑、复杂的显示模式、精确的绘制
以及原生 Visio 重新打开的验收仍未完成。

共享的 `rotate-shape` 命令通过现有的几何事务、保护和依赖路径，以弧度设置本地 2D 形状的角度。
共享的实验性控件接受角度（度）并转发该命令。
原生的矩形和椭圆在 30、-45、90 和 210 度、
绘图与页面比例为 1、2、0.5 和 3 时的旋转，比较了缓存姿态以及不变的
本地几何图形/样式。六个绑定都涵盖控件编辑、撤销/重做和
公开的保存/重新加载。本地/继承的 LockRotate 以及受保护/有依赖的角度
公式均已检查；角度单位是显式的。不受保护的、已解析的静态 Angle
公式现在共享翻转的源依赖/缓存证明。原生的绝对角度和
四分之一圈捕获验证了公式替换，包括一次改变公式而不改变
姿态的当前值赋值。该 API 编辑可以
撤销；不含公式的同值命令仍保留源字节。控件、
指针和菜单工作流使用相同的现有命令/历史记录路径。
指针旋转手柄复用
共享的几何逻辑并保留源销钉，包括偏离中心的枢轴。
实时预览使用现有渲染器，不改变源或历史记录；
原生吸附和预览绘制仍未验证。共享的四分之一圈
命令构建器复用本地形状的接受规则和现有的旋转编辑。
十个原生的逐形状左/右 90 度比较涵盖自定义销钉、
带符号的归一化、缩放后的页面以及两个半圈边界。嵌套的
Position > Rotate Shapes 菜单现在使用共享的嵌套菜单控件，
并通过现有的 worker/历史记录路径路由左/右 90 度命令。
水平翻转和垂直翻转现在使用一个原子的核心编辑，切换
本地翻转标志并取反 Angle，同时保留已保存的销钉。四个原生的
矩形/椭圆比较涵盖 30 度的自定义枢轴和 210 度的缩放
页面。原生的锁定和受保护角度的水平翻转现在
在切换翻转标志的同时保留原始的 Angle 单元格；两个形状都通过
核心比较和六个绑定的菜单/历史记录/保存/重新加载检查。标量
继承的旋转锁定也有核心回归覆盖。受保护的 FlipX/FlipY
标志现在在不受保护的 Angle 被取反时保留其公式/缓存，与
另外四个原生的矩形/椭圆姿态一致。完全受阻的翻转保留源
字节，不产生脏部分。两个原生的完全受阻引用（受保护的 Angle
加标志，以及旋转锁定加受保护的标志）现在验证了矩形/椭圆的姿态
和源字节不变，包括缩放/自定义枢轴。六个绑定的
菜单检查会保留代数、干净状态和撤销/重做分支，并报告
没有发生任何更改。不受保护的静态 Angle/翻转公式现在使用共享的
只读依赖求值器和源缓存证明。三个原生捕获
验证了被替换的非零 Angle 和被切换的标志公式，以及对
零 Angle 公式的保留；六个绑定的菜单/历史记录/保存/重新加载比较涵盖
这些矩形/椭圆姿态。未知或不一致的依赖源、
继承的变换、组/母版/粘合、更广泛的原生翻转手势以及
Microsoft Visio 重新打开的验收仍未完成。未经证明的保护会被拒绝，
而不是被覆盖。
原生键盘旋转
命令、分组/母版/已粘合以及 1D 旋转、更广泛的角度/公式
以及文本/渐变绘制用例、精确的轮廓/像素以及原生 Office 重新打开的
验收仍未验证。

在 Width 覆盖之后进行的原生端点单元格赋值会保留固定的 Width，
改变中点和角度，而显示的端点与原始单元格出现偏差。
八个已保存的原生用例在六个框架上验证了查看几何图形，
而当前端点命令的拒绝行为保留了模型/源字节。这些源的原生
鼠标拖动语义仍未验证；这不等于 Width 单元格调整大小之后的
端点编辑对等。

已保存的斜向线性填充现在使用共享的物理端点辅助函数，而不是
原生 SVG 的框旋转。原生 45 度矩形绘制和 30 度旋转矩形上的 225 度
绘制，在全部六条路径上、对实时和便携式 SVG 都满足现有的内部界限，
最大通道误差为四。
其他形状/角度、等高线、精确像素和原生重新打开仍未完成。

已保存的线性描边现在复用填充渐变的解析器、采样器和绘制器。
原生的水平和垂直矩形描边（两/三个色标，带
独立透明度），在全部六条路径上对实时渲染和便携式 SVG 都满足现有的内部误差界限。
彩色图层会用纯色图层绘制覆盖它们。45 度的斜向矩形描边，以及 30 度旋转形状上
225 度的描边，也满足这些内部界限，使用的是共享的
物理端点辅助函数。精确像素、等高线、其他角度/形状/组、
箭头、非线性方向、编辑控件以及原生保存/重新打开的
验收仍未完成。自 2026-12-28 起，线条也有圆形和矩形渐变
（`LineGradientDir` 1 到 13），覆盖轮廓及其周围线宽一半的范围，且旋转形状中的
矩形填充渐变保持正立；`gradient-kinds-native.md` 记录了两者，以及
Visio 16 对只有一个色标或没有色标的渐变绘制什么。箭头具有其线条的渐变
（`line-gradient-arrows-native.md`）。

已保存的不透明双色标填充现在使用实测的 sigma/gamma 曲线，已保存的
径向填充使用物理圆形半径。原生 PNG 内部基准
仍有非零的通道差异；透明度和精确的边缘像素
仍未完成。这一改进并不能证明对等。

已保存渐变的原生 PNG 基准现在涵盖全部 68 个捕获用例：
52 个矩形（方向 0-12）和 16 个路径填充（矩形、
椭圆、三角形和带缺口的多边形上的方向 13），含两/三个色标和
不透明/半透明绘制，涵盖六个框架。
所有区域填充都会抑制内部区域接缝。原生导出界限
被显式登记；所有渐变都保留栅格保真度警告。
路径填充复用已求值的轮廓和共享的区域/径向渲染器。
实测的路径填充内部误差仍高达 10 个通道级别，
平均值低于 2.5。规范椭圆之外的曲线、孔洞、偏移轮廓、
更广泛的凹拓扑以及变换后的原生比较仍未完成。
扩展捕获新增了五边形、V 形、U 形和星形。80 个
非星形用例满足现有的回归界限；全部六个星形场景
仍是显式的预期保真度失败，最大通道误差为 43。
这些失败独立于成功的导入/渲染检查单独记录。
另一个 32 例的路径捕获，对照原生页面空间姿态验证 30 度的形状旋转。
二十五个用例满足现有的回归界限；星形
和三个不透明多边形用例仍是显式失败。旋转后的 PNG 以统一缩放配准
到原生几何范围，而不是不同的 SVG
导出框架。精确的等高线像素以及更广泛的旋转/组仍未完成。

实现状态基于源码检查。测试文件名标明了证据；当前的通过数量和限制记录在 verification.md 中。生成的夹具和最初的演示场景并不能证明与 Microsoft Visio 的视觉对等。

| 能力                  | 目标                                                                                                                                                                                  | 当前状态                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                  | 待检查的证据                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                 | 仍缺失的部分                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                               |
| --------------------- | ------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- | ------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- | -------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- | ------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------ |
| VSDX 包读入           | 安全的本地 OPC/ZIP 读取                                                                                                                                                               | 初步实现                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                  | 核心 package.ts；package.test.ts                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                             | 更广泛的生成器语料库、独立的安全审查                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                       |
| 格式发现与页面        | 关系、页面顺序、尺寸                                                                                                                                                                  | 初步实现                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                  | 核心 parser.ts；parser.test.ts                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                               | 更多真实文档夹具                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                           |
| 背景页                | 解析并绘制继承的背景页                                                                                                                                                                | 部分                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                      | 核心 getVisioPageLayers；查看器 render-svg.ts                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                | Visio 参考比较；页面比例交互                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                               |
| 母版继承              | 母版与实例的单元格/部分合并                                                                                                                                                           | 部分                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                      | 核心 shapes.ts 和 sheet.ts                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                   | 公式驱动的调整大小、完整的母版语义                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                         |
| 组变换                | 嵌套坐标系、旋转、翻转和组显示模式                                                                                                                                                    | 部分                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                      | 核心 geometry.ts；groupDisplayMode；渲染器顺序测试                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                           | 复杂组语料库和参考渲染                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                     |
| 基本路径              | 移动、直线、相对二次/三次线段                                                                                                                                                         | 部分                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                      | 核心 geometry.ts 中的 geometryPaths                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                          | 全面的几何一致性语料库                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                     |
| 椭圆和圆弧            | 原生缓存的圆弧和椭圆几何图形                                                                                                                                                          | 部分                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                      | 核心 geometry.ts；geometry.test.ts                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                           | 退化情形和参考图像                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                         |
| NURBS、样条、折线     | 所有 Visio Geometry 行形式                                                                                                                                                            | 部分：折线、缓存的样条和有界的 NURBS 近似                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                 | 核心 geometry.ts；字面量/样条解析测试；真实的上游 NURBS 夹具                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                 | 周期性/非钳位形式、表达式、全局误差界限和原生样条夹具                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                      |
| 线条和填充样式        | 完整的样式、图案、渐变和不透明度                                                                                                                                                      | 部分：缓存的线帽/虚线、主题渐变，以及已保存的会随形状旋转的线性、径向和矩形渐变，原生经典正交图案 25-30、三角形区域图案 31-35 和径向图案 36-40；原生剖面线图块 2-24，前景/背景 alpha 分离；与页面对齐的剖面线轴、原生四分之一圈相位和清晰边缘；来自母版的线条和填充图案                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                   | 核心 style/root 和生成的水平渐变测试；十个真实主题渐变；六个真实的图案 23 描边；SVG 绘制测试；图层绘制和旧版填充渐变测试；原生双色标和三色标经典渐变；46 个原生图案页面、精确的 RGBA 图块测试以及六个绑定的实时/导出内部比较；23 个四分之一圈和 23 个缩放的原生页面；46 个原生单形状 X/Y 翻转页面和 92 个两层四分之一圈/反射组页面，均有精确的六个绑定实时/导出内部比较；共享的仿射和剖面线变换回归；十个原生不透明/半透明径向页面和十个区域渐变页面，共 240 个精确的整页实时/导出比较；带继承主题占位符的原生已保存 90/270 度渐变；历史上的不透明 30 度和半透明 225 度原生 SVG 比较，已被已保存斜向填充的物理原生 PNG 投影取代；七个现代径向预设和五个现代矩形预设，含不透明/半透明原生比较 | 斜向剖面线的像素相等（仍有一个字节的通道差异）、更广泛的嵌套组变换、调整大小和斜向翻转的放置、更广泛的成组/旋转区域渐变、更广泛的变换后已保存渐变、沿路径的填充和效果，以及原生编辑/保存/重新打开                                                                                                                                                                                                                                                                                                                                                                                          |
| 箭头                  | 所有连接线端点变体                                                                                                                                                                    | 部分：代码 1-7 和 9；原生开放几何图形和直线实心代码 2、4、5、6，带实测的页面/绘图比例归一化；在短线、闭合线和多行线上字形保持原大小，可填充的节不带箭头；来自母版的线端                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                   | 查看器 arrowheads.ts；SVG 标记                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                               | 短圆弧上重叠端点的方向、其余代码、更广泛的缩放页面语料库和浏览器像素语料库                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                 |
| 连接线和粘合          | 连通性、路由、动态粘合                                                                                                                                                                | 部分：读取模型；Connector 工具创建直角（默认）、直线或曲线连接线，带原生的形状到形状或点到点粘合，会跟随被移动、调整大小、旋转或删除的形状；Connection Point 工具添加和删除点；端点可重新粘合                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                             | 核心页面连接模型；edit-connector*.ts、edit-connection-points.ts、connector-route.ts 及其测试；viewer-connector-tool.ts、viewer-connection-points.ts、viewer-connector-routes.ts 及其测试；connectors.spec.ts                                                                                                                                                                                                                                                                                                                                                                                                                                                                                 | Visio 路由器对等（避开障碍、线条跳跃、Re-Layout）、组/母版上的粘合、Visio 保存的粘合编辑、原生重新打开                                                                                                                                                                                                                                                                                                                                                                                                                                                                                     |
| ShapeSheet 公式       | 重新计算和依赖                                                                                                                                                                        | 部分：对已接受的几何编辑做有界的数值依赖重算，页面编辑时重算本地数值的页码/页数缓存                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                       | 核心 formula、edit-recalculate 和独立审查测试                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                | 限定范围的包/母版/主题图、动态函数和原生一致性                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                             |
| 文本                  | 文本段、边距、方向、段落和布局                                                                                                                                                        | 部分：富文本段、换行、间距、RTL 和项目符号；按字节量化的字符颜色 alpha                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                    | 核心段落模型；有界的文本/段落布局测试；原生字符透明度及共享的 SVG/快照回归                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                   | 精确的 Visio 字体度量、制表位、高级排版和参考比较                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                          |
| 主题和样式            | 主题颜色、变体和继承                                                                                                                                                                  | 部分：所选的主题记录、显式的根样式缓存、据此解析的快速样式编辑，以及每页的内置主题和变体（“设计”选项卡）                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                  | 核心主题解析器；上游颜色/渐变；经哈希固定的根缓存回归                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                        | 缺失的缓存、完整的主题变体/字体/效果以及原生参考等价                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                       |
| 图片和外来数据        | 栅格、矢量、OLE 和外来对象                                                                                                                                                            | 部分：PNG/JPEG/GIF、BMP、TIFF、静态 SVG 和有界的经典 EMF 的插入和渲染，并按 ClippingPath 指定的 Geometry 节裁剪                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                           | 核心往返、浏览器图片插入、安全语料库以及 Visio 16.0 的 BMP/TIFF/EMF 探测                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                     | 不受支持的 EMF 记录、EMF+/WMF、OLE、原生 SVG 重新打开以及未测试的栅格变体                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                  |
| 图层                  | 可见性、锁定、颜色和打印设置                                                                                                                                                          | 部分：共享的显示控件、有界的可见性（只要任一图层显示，形状就显示；打印标志与 Visio 一样应用于纸张、PDF 和 PNG）、与 Visio 16 绘制一致的图层颜色和透明度                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                   | 核心 layer-paint.test.ts 和 layer-paint-native.test.ts；共享的渲染和快照测试；六个绑定的 API                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                 | 更改图层颜色；新绘制语料库的原生重新打开                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                   |
| 形状数据和超链接      | 属性、数据图形和链接                                                                                                                                                                  | 部分：缓存的数据、受保护的超链接元数据、本地的链接和屏幕提示编辑（含 Ctrl+点击跟随）；Define Shape Data（添加、更改和删除带类型的 Property 行：字符串、数字、布尔值、日期、固定和可变列表，用于本地形状和顶层母版实例）；Data > Quick Import 和 Custom Import 通过共享的 xlsx 加载器导入本地 CSV 或工作簿（第一个或所选工作表、可选范围、标题行），保存为带 RowMap 链接的 DataRecordSets 部分（recordsets.xml、ADO 行集数据部分、关系和内容类型）；External Data 窗口，支持拖动链接、Link to Selected Shapes、按与形状文本或名称匹配的键列自动链接、Unlink 和 Remove；Refresh All 按唯一标识符列（未选择时按行顺序）刷新，并报告其行已消失的形状，浏览器提供 File System Access 句柄时通过该句柄，否则通过重新选择文件；Data Graphics 作为普通形状和格式设置：文本标注、数据条和图标圆圈是单独的标记形状，Position、Configure 和 Auto Space 根据它们记住的字段、位置和范围重绘生成的图形，Color by Value 更改形状填充并记住旧填充，Remove Data Graphics，以及分组的垂直图例                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                               | 核心 shape-data 和 data-recordset 往返测试（edit-shape-data.test.ts、edit-data.test.ts、data-table.test.ts、data-graphics.test.ts）；viewer-data.test.ts；data.spec.ts                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                       | 外部子地址、框架、母版实例上的链接；删除继承自母版的 Shape Data 行；被公式读取的行会被拒绝；保存的数据连接会写明源文件名但不含其文件夹，因此 Visio 无法自行刷新数据源，Microsoft Visio 对所写入的 DataRecordSets 和连接的接受情况未验证；Link Data 打开的是 External Data 窗口，而不是 Visio 的数据选择向导；Data Visualizer 的输出未与 Visio 核对，Data Graphic Fields 和 Advanced Data Graphics 只编辑本查看器的标记图形；Visio 的数据图形母版（跟随形状的标注、数据条和图标集）未写入，因此本查看器的图形不会随形状移动，且在重新应用之前不会在刷新时更新；水平图例；时长和货币类型只读 |
| 模具和标注            | More Shapes、Quick Shapes、模具文件和标注                                                                                                                                             | 部分。More Shapes 打开带有原创 ShapeSheet 的内置模具（Basic Flowchart Shapes 和 Arrow Shapes，`stencils.ts` 和 `stencil-shapes.ts`）；每个模具作为“形状”窗口中可折叠、可关闭的一节打开，可从搜索中检索，并通过与 Basic Shapes 相同的插入路径和默认快速样式放下。Quick Shapes 显示每个已打开模具的第一批母版，可通过 Add to / Remove from Quick Shapes 编辑；已打开的模具和 Quick Shapes 按浏览器持久保存在 localStorage 中。Insert > Callout（Rectangle、Rounded、Oval、Text only）添加 User.msvStructureType = "Callout" 文本框，以及一条用核心动态粘合与它和所选形状粘合的直线引线连接线，因此引线会跟随任一形状；删除标注会删除其引线                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                  | stencils.ts、stencil-shapes.ts、stencil-catalog.ts、shapes-sections.ts、edit-diagram-parts.ts；stencils.test.ts、shapes-sections.test.ts、viewer-diagram-parts.test.ts、diagram-parts.spec.ts                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                | 旧版二进制模具（.vss；.vssx、.vstx 和 .vsdx 文件可读取）；完整的原生母版行为、可视化和富文本母版编辑，以及 My Shapes 的自动持久化；部分曲线是折线；标注引线是单独的连接线，不属于标注母版的一部分，且未写入 Relationships DEPENDSON(3/6) 公式；尚未在 Visio 中重新打开                                                                                                                                                                                                                                                                                                                     |
| 容器和泳道            | 容器关系和布局                                                                                                                                                                        | 部分。Insert > Container（Classic、Plain、Banner、Dashed）和形状菜单中的 Container，会在一次可撤销的核心 `insert-container` 编辑中包裹所选的顶层形状（或添加一个空容器）：一个本地 2D 工作表，带 User.msvStructureType = "Container"、标题带和成员周围的边距，放在成员后面。拖动容器会在同一个事务中移动其成员；删除它会保留成员。成员关系以 Visio 的形式写入：容器的 Relationships 单元格为 SUM(DEPENDSON(1, Sheet.N!SheetRef(), ...))，每个成员带回 DEPENDSON(4, Sheet.C!SheetRef())，User 行 msvStructureType、msvSDContainerMargin 和 msvSDContainerResize（加上编辑器自己的 ooxmlContainerHeading）保存行为；仍会读取旧的私有 ooxmlContainerMembers 行。完全放入或移入容器内的形状会加入最内层的容器，中心离开容器的成员会被移除，容器会在同一个可撤销的事务中按其边距扩大以容纳成员（msvSDContainerResize 为 1 时扩大，2 时紧贴，0 时不变）（核心 `reconcile-containers` 和 `set-container-members` 编辑）；删除成员或容器会清理链接                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                | edit-diagram-parts.ts、shape-structure.ts、ui/diagram-parts.ts、viewer-diagram-parts.ts；edit-diagram-parts.test.ts、ui/diagram-parts.test.ts、viewer-diagram-parts.test.ts、diagram-parts.spec.ts                                                                                                                                                                                                                                                                                                                                                                                                                                                                                           | DEPENDSON 的种类（2026-10-30 更正为容器上为 1、成员上为 4，已通过 COM 确认）和调整大小的取值，标题带随框架缩放而不是保持其高度，只有未旋转的普通容器可以调整大小，调整容器自身大小不会改变成员关系，列表和泳道，容器公式；2026-10-29：核心插入的容器（以及空容器）在 Visio 16.0 build 20527 中无需修复即可打开，其框架几何图形与我们缓存的单元格一致（203 个单元格，最大差值 0），并在 Visio 另存为和重新打开后保留；未检查 Visio 是否将其识别为容器（成员关系是非原生的 User 行）以及移动成员等容器行为，参见[原生编辑族检查](/verification#native-visio-edit-family-checks-2026-10-29)   |
| 文档文本搜索          | 查找并导航匹配的图表文本                                                                                                                                                              | 部分：跨页面的有界可见形状字面搜索                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                        | 共享的控制器/索引/UI 测试和六个绑定的原生集成                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                | 逐处出现的高亮、正则表达式、语言排序规则、形状数据搜索和原生可见性比较                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                     |
| 页面导航              | Visio 底部的页面选项卡、Ctrl+Page Up/Down 和“Page N of M”状态                                                                                                                         | 部分：共享的页面选项卡、空白页插入、Reorder Pages、Rename Page 和 Delete Page 对话框，支持撤销/重做                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                       | 核心 edit-pages、edit-page-order、edit-page-rename、edit-page-delete 和 edit-page-formulas 测试；共享 UI page-insertion.test.ts；六个绑定的浏览器 page-insertion.spec.ts；原生 Visio 重新打开脚本                                                                                                                                                                                                                                                                                                                                                                                                                                                                                            | 删除时的重新编号选项以及模板/区域设置的替换默认值；一般的继承/字符串/背景渲染上下文页面公式；更广泛的原生页面设置语料库                                                                                                                                                                                                                                                                                                                                                                                                                                                                    |
| 页面设置和背景        | Design > Page Setup、Backgrounds, Borders & Titles 和 View > Page Breaks                                                                                                              | 部分：方向、标准尺寸、Fit to Drawing、向右和向上的自动大小增长、Page Setup 对话框（纸张、大小、绘图比例、页面属性）、VBackground 背景、边框和纯文本标题、分页线                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                           | 核心 edit-page-setup.test.ts、edit-page-decoration.test.ts；UI viewer-page-setup.test.ts；浏览器 page-setup.spec.ts                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                          | 原生重新打开、Visio 背景母版和 PAGENAME 标题、向左/向下的自动大小增长、边距和打印缩放编辑、Visio 图块原点                                                                                                                                                                                                                                                                                                                                                                                                                                                                                  |
| 缩放和适应            | Visio 状态栏缩放滑块、Fit to Window（Ctrl+Shift+W）、Page Width、100%、Ctrl+滚轮                                                                                                      | 初步实现：共享的 ooxml-ui 缩放滑块、“视图”功能区的缩放组，以及浮动的 Pan & Zoom 窗口（页面缩略图、可见区域轮廓、点击或拖动平移、方向键、Ctrl+滚轮缩放，以及其自己的 10%–800% 缩放滑块，与绘图和状态栏同步），另有触摸支持：围绕中点的双指捏合缩放并双指平移（最小 10%，最大 800%）、空白纸张上的单指平移、点按选择、长按后释放显示形状上下文菜单、对细连接线和线条放宽的手指命中半径、粗指针下更大的手柄，以及绘图窗口上的 touch-action none（viewer-touch-gestures.ts、viewer-touch-math.ts、viewer-touch-hit.ts）                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                       | viewer-element.ts；viewer-commands.ts；viewer-pan-zoom.ts；viewer-chrome.test.ts；viewer-pan-zoom.test.ts；visio-toolbar.spec.ts；task-windows.spec.ts                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                       | Zoom 对话框预设、调整 Pan & Zoom 轮廓以缩放、在 Pan & Zoom 缩略图上捏合、触摸自动连接箭头、滑动手势和大图表性能                                                                                                                                                                                                                                                                                                                                                                                                                                                                            |
| 功能区和工具栏命令    | Microsoft Visio 窗口：File 后台视图、快速访问工具栏、Home、Insert、Design、Data、Process、Review、View 和 Help 选项卡、Tell me、Shapes 窗口、上下文菜单、页面栏和状态栏，带原生快捷键 | 部分。布局遵循 Visio 16 的捕获：选项卡、组、大型和三行命令、下拉和拆分菜单、对话框启动器；File 后台视图；覆盖每个功能区命令及其位置的 Tell me what you want to do（Alt+Q）；覆盖各选项卡以及 Home 和 View 两个层级的 KeyTips（Alt，然后是字母）；带有 Basic Shapes 模具的 Shapes 窗口以及可重新打开它的最小化 Shapes 条；形状和页面上下文菜单；带 All pages 和 Insert Page 的页面选项卡；状态栏中的演示模式按钮。可用的有：有界的 Home 和混合文本段格式设置、快速样式库和 Effects > Shadow 预设、格式刷（填充、线条和文本；无渐变或效果）和 Change Case、源复制和查看器形状剪贴板、形状排序、多选、原子删除和对齐/分布（见上文）、撤销/重做、带本地 2D 选择移动和框选的指针工具、Connector 工具（Ctrl+3，带形状到形状或点粘合的直角、直线或曲线连接线）、Connection Point 工具（Ctrl+Shift+1）、View > Connection Points、Design > Connectors 和 Insert > Connector、Rectangle、Ellipse、Line、Freeform、Arc 和 Pencil 绘图工具、固定大小的文本工具以及每个 Basic Shapes 母版（Ellipse 和 Circle 为原生椭圆，其余来自 `basic-shapes.ts` 的本地线条轮廓；Can 的曲线是折线，Visio 自己的母版 ShapeSheet 未被重现）、Change Shape（Home > Editing 中 Basic Shapes 的库，仅对恰好一个顶层本地 2D 形状启用：它的 Geometry 部分通过核心 `change-shape` 编辑被替换，保留位置、大小、旋转、翻转、文本和格式，圆角矩形设置 Rounding，其他情况清除；Ellipse 和 Circle 使用原生 Ellipse 行并保留形状自身的大小；母版实例、组、1D 线条和连接线、图片、已粘合的形状、带控制手柄的形状、LockReplace 或 LockVtxEdit，以及被其他公式读取的轮廓都会被拒绝并给出原因；Visio 自己的母版替换会替换母版及其 ShapeSheet，这一点未被重现，被更改的形状也尚未在 Visio 中重新打开）、Insert Text Box 和 Blank Page、Edit Text、Shape Data、Find、Layer Properties、Ruler、Grid、Task Panes、Pan & Zoom、缩放预设、Fit to Window、Page Width、演示模式（F5，只读的逐页放映）、全屏、File New 空白绘图、Open、Save 和 Save As（VSDX 副本）、Export SVG、打印当前页、Close、Info、Account（共享的 ooxml-ui 配置文件编辑器，存储在此设备上）和 Visio Options（共享的 ooxml-ui 选项对话框；User name 和 Initials 有效，其他所有设置均禁用并说明原因）。其他所有命令、母版和页面均可见、被禁用，并指明缺失的能力。由共享的 ooxml-ui 元素组成，包括功能区选项卡行、File 后台视图、打印预览、Find 栏和标尺 | ribbon*.ts、backstage.ts、viewer-backstage.ts、viewer-options.ts、viewer-tell-me.ts、viewer-options.test.ts、shapes-window.ts、viewer-stencil.ts、ribbon-change-shape.ts、viewer-change-shape.ts、edit-change-shape.ts、viewer-context-menu.ts、viewer-commands.ts、viewer-presentation.ts、viewer-ruler.ts；viewer-chrome.test.ts、viewer-commands.test.ts、viewer-presentation.test.ts、shapes-window.test.ts、viewer-change-shape.test.ts、edit-change-shape.test.ts、visio-toolbar.spec.ts。Rectangle 的创建加删除已通过 COM 在 Visio 16 中重新打开，PinX/PinY/Width/Height 精确一致；其他 Basic Shapes 母版尚未在 Visio 中重新打开                                                      | 原生剪贴板互操作和更广泛的剪贴板接受范围、高级文本格式设置、主题字体和效果、棱台和 3-D 效果、组合和更广泛的排列接受范围、母版实例的 Change Shape，以及其余的 Insert、Design、Process 和 Review 命令都需要新的核心编辑命令。同样缺失的还有：矢量或可选择文本的 PDF 导出（PDF 导出为图片页）、内置的帮助、更广泛的画布手势接受范围以及可视化母版编辑。Page Breaks 可用                                                                                                                                                                                                                       |
| 形状选择              | 按页面和形状 ID 标识形状                                                                                                                                                              | 有序的不可变多选、追加式的指针/键盘切换、Select All、Escape 以及以第一个选中项为主选；六个绑定的原生状态/事件                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                             | 按页面划分的选择、漫游焦点、生命周期测试以及六个绑定的浏览器格式设置/排列工作流                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                              | 框选、辅助技术以及更广泛的跨浏览器审核                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                     |
| 框架集成              | 跨宿主框架的同一个渲染器                                                                                                                                                              | 六个带生命周期测试的轻量原生适配器                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                        | React/Vue/Angular/Svelte/Solid/vanilla 的运行时检查；选定的 SSR/水合检查                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                     | 独立打包、跨浏览器以及历史对等版本矩阵                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                     |
| 编辑和历史记录        | 移动、调整大小、样式、文本、撤销/重做                                                                                                                                                 | 实验性的纯文本，以及已接受的顶层本地 2D 的创建/移动/调整大小/删除（矩形和规范椭圆的创建）、本地未粘合直线的创建/移动、Width 单元格调整大小和端点 API/指针编辑、未被引用的本地线条的删除，加上本地的旋转/四分之一圈/翻转命令（含已证明的静态变换公式）、带显式本地销钉的有界基本母版实例移动、有界的本地格式设置/叠放次序、多选对齐/分布、多选调整大小、平面本地组调整大小（八个手柄，ResizeMode 0-2）和原子删除，均支持撤销/重做                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                          | 共享的几何控件、原子 API、六个绑定的转发和 Chrome 编辑测试；核心语料库：四个文件中 12 个已接受的母版实例，71 个扫描项中有 59 个被拒绝                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                        | 原生 Visio 16.0，2026-10-29：Visio 创作的完整参考文档上有 23 个通过的编辑用例（外加 3 个有意的核心拒绝），平面参考文档上有 22 个，均无需修复即可打开，读回相等且重算相等（母版实例的移动、调整大小、格式设置和排列；已粘合形状的移动和调整大小并带连接线跟随；已粘合线条的复制和删除；几何图形、组、多选、容器）。母版删除、旋转和调整大小之外的组编辑、已记录的 walking-glue 子集之外的连接线布局、不受支持的包依赖、富文本和像素保真度仍不受支持或未验证                                                                                                                                 |
| 原生保存和往返        | 保存可编辑的 VSDX 并保留未知部分                                                                                                                                                      | 针对已接受的文本、几何图形、格式设置和排序编辑的实验性本地 VSDX 副本导出                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                  | 核心的原子保留、依赖和独立安全测试；worker 隔离的编辑、有界的历史记录和显式下载的副本。已签名和含宏的包会被拒绝                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                              | 通用写入器、富文本和一般的原生保真度；2026-10-29 已记录的编辑族在原生 Visio 16.0 中重新打开、重算公式和另存副本均通过（验证记录）；删除时会像 Visio 一样冻结读取已删除形状的单元格（native-delete-*.json）                                                                                                                                                                                                                                                                                                                                                                                 |
| 导出和打印            | SVG、图像、PDF 和打印布局                                                                                                                                                             | 部分：SVG 导出、“文件 > 打印”对当前页面的单张纸打印（不含打印分页或已保存的打印机设置）以及有界的不可变打印工件                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                           | 共享的导出/快照 API、六个绑定的句柄测试、四页真实快照和栅格像素测试                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                          | 打印框架/对话框、已保存的打印机/图层设置、PNG/PDF 输出、嵌入字体和原生比较                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                 |
| 旧版和其他 Visio 格式 | VSD、VDX、模具、模板、宏                                                                                                                                                              | 通过 ole2 对二进制 VSD v11 的有界预览                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                     | 字节签名分派；显式的页面/形状变换、移动/线条几何图形和纯文本，带有已诊断的回退样式。保留旧版源，VSDX 编辑/导出被禁用。                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                       | 较旧的二进制版本、组/母版、富格式设置、复杂几何图形、原生 Visio 保真度、VDX、模具、模板和宏                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                |
| 协作和批注            | 带持久状态的共享编辑                                                                                                                                                                  | 部分：File > Share 通过 BroadcastChannel 在此浏览器的各窗口之间启动实时会话（ooxml-core/collab，Yjs），宿主设置 `collaboration` 属性后，可通过其自己的 y-websocket 服务器、提供程序、Yjs 会话或 WebRTC 跨设备共享。页面、形状（精确到单元格、行和部分）、连接线、母版和图片逐项合并（`ooxml-core/visio/collab`）；其他包部分作为整体共享，每个部分以最后写入者为准。撤销和重做只作用于本窗口的编辑。已有实时光标和选择、`authToken` 以及所有者回写（`onWriteBack`）；协作者通过共享的 ooxml-ui 在线状态元素显示                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                           | core collab/mapping.test.ts 和 collab/session.test.ts；viewer-share.test.ts、viewer-collaboration.test.ts、viewer-presence.test.ts；viewer-write-back.ts                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                     | 托管服务器（自备）、同一形状内部的合并（同一单元格的两次编辑只保留一个值）、远程更改的增量解析、串联的和实时的批注（批注保存在文件中；见上文）、超出建议性的角色（必须由服务器强制执行）。参见[协作](/zh/collaboration)                                                                                                                                                                                                                                                                                                                                                                    |
| Visio 视觉对等        | 在真实文档上的实测等价                                                                                                                                                                | 尚未确立；真实语料库比较中                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                | 19 个上游绘图可导入；次要的嵌入缩略图比较显示了差距                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                          | 完整的参考渲染、字体/设置、实测保真度和人工审查                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                            |
| 转角圆化              | 圆化的相连几何图形                                                                                                                                                                    | 部分：任意角度的直线，开放或闭合，使用 Visio 的半径                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                       | 在 Visio 16 中录制的 31 个轮廓（`corner-rounding-native.test.ts`）；解析回归测试；60973 的五个矩形和七条连接线（18 个缓存转角）                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                              | 压缩 PolylineTo 和混合/曲线路径的圆化；实时重新布线和更广泛的原生视觉比较                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                  |
| 绘图/页面比例         | 原生的物理页面和绘图单位                                                                                                                                                              | 部分：页面和形状几何图形已归一化；指针插入会转换回绘图英寸                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                | 核心 page-scale.test.ts；UI page-scale.test.ts；六个原生 Visio 页面                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                          | 更广泛的原生组/图片/背景语料库；原生编辑依赖闭包；浏览器像素                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                               |

## 所需证据 {#evidence-required}

1. 真正由 Visio 创作的文档和具有代表性的兼容性语料库。
2. 带字体/页面设置、带版本的 Visio 参考渲染。
3. 对几何图形、文本、连接线和样式的实测比较。
4. 在 Microsoft Visio 中的端到端编辑、保存和重新打开测试。
5. 对未知 XML 部分和关系的保留。
6. 跨框架/浏览器的交互和无障碍测试。

警告有用但并不全面。没有诊断信息并不保证保真度。

## 参考资料 {#references}

- [Microsoft file format reference](https://learn.microsoft.com/en-us/office/client-developer/visio/visio-file-format-reference)
- [Introduction to VSDX](https://learn.microsoft.com/en-us/office/client-developer/visio/introduction-to-the-visio-file-formatvsdx)
- [MS-VSDX](https://learn.microsoft.com/en-us/openspecs/sharepoint_protocols/ms-vsdx/50c23601-c943-4ff2-b4a1-02445f52daf0)
- [Engine](https://github.com/ChristopherVR/ooxml)，实现于本仓库的 `src/core/visio` 下（查看器 UI 位于 `src/ui/src/visio`）。

## 作为母版实例创建的图表，2026-10-31 {#created-charts-as-master-instances-2026-10-31}

- **Visio 隐藏母版的实例。** `create-swimlanes`（File > New 起始图和 Insert
  泳道命令）现在会把 CFF Container、Swimlane List、Phase List、Swimlane 和 Separator 添加到
  绘图中（隐藏，`MasterType` 34，`cff-author.ts`），并且每个触及
  跨职能页面的编辑都会用这些母版为框架、列表、泳道和分隔符加盖标记
  （`edit-swimlane-stamp.ts`），包括之后插入的泳道和分隔符。页面与
  它使用的每个母版建立关系。
- **页面关系为何重要。** 通过 COM 在 Visio 16 中发现：页面没有关系的母版的实例，
  在 Visio 加载页面时会被静默丢弃（整个图表
  消失）。对母版部分、条目、ID、名称和实例
  单元格的十五种变体做二分查找；只有页面关系起作用。`edit-master-instance.ts`
  已经为模具放置做了这件事。
- **已在 Visio 16 中验证（COM，只读）。** 两个起始图都无需修复即可打开；母版被
  列为隐藏；形状被命名为 `CFF Container.50`、`Swimlane List.51`、`Swimlane.10`，各自带有
  母版；容器报告两个列表为成员，Swimlane List 按顺序报告泳道，
  并且 `User.numLanes`、`visCFFStyle`、`CFFVertical` 和 `msvSDListDirection` 能够读回。
- **编辑器如何处理它们。** 这些母版是在此处创作的，不是从 Visio 复制的：它们保留
  Visio 的名称和结构 User 行，但没有它的公式、几何图形或标题
  子形状。每个实例都保留其所有单元格，因此现有的普通形状编辑路径
  保持不变：事务加载页面时去掉标记，保存之前再放回去，
  而本包写入的母版在 Visio 构建图表的路径中不回答任何角色
  （`CffMasterSet.roleOf`），因此只有 `authoredId` 和 `authoredPart` 能看到它们。
- **仍未完成。** Visio 自己的加载项（Insert Swimlane、放置处理）作用于编辑器
  构建的图表的情形未被验证：这需要 Visio 的 UI，而此处不驱动它，并且创作的
  母版缺少该加载项可能依赖的公式。此变更之前保存的图表只有在重新创建时
  才会获得这些母版。阶段（Insert Phase）、选项（标题、样式、标签）
  以及 Visio 构建的图表的方向仍和以前一样被拒绝。

## 阶段和图表选项，2026-10-31 {#phases-and-chart-options-2026-10-31}

- **在 Visio 构建的图表上执行 Insert Separator。** 新分隔符是它所落入的阶段
  的那个分隔符的副本（新的 ID 和 GUID，相同的母版，到 Phase List 的相同 `Relationships`），并取走
  该阶段直到放置点的部分；原来在那里的分隔符保留其余部分。
  Phase List 按顺序列出它们，新的在前。这个副本来自对 Visio 16 的观察：在
  设置 `Application.EventsEnabled` 的情况下，通过 COM 放置一个 Separator 母版，会使
  Cross-Functional 加载项（`CFF14`，`/cmd=20001`）排布 Phase List，保存的文件位于
  `__fixtures__/cross-functional-native-*.vsdx`。阶段首尾相接，每个阶段的宽度与其
  阶段相同，分隔线位于其右边缘；只有第一个带有
  覆盖泳道标题的 `FirstHeadingExtend`。`edit-swimlane-cff.test.ts` 重放了这次放置，
  Visio 更改的每个单元格都与之匹配（唯一的差异是放置时采用的主题填充）。没有放置点时，
  最宽的阶段从中间拆分；阶段不会比 0.4 in 更窄。
- **选项。** Style、Show Title Bar、Show Separator Bar 和 Rotate Lane Labels 设置 Visio 自己的
  单元格（框架上的 `visCFFStyle`、`visShowTitle`、`visShowPhase`，Swimlane
  List 上的 `visRotateLabel`，均为普通数字），实例则根据母版的
  公式重新计算。`cff-recalc.ts` 现在通过形状的关系解析 `CONTAINERSHEETREF(...)!` 和 `LISTSHEETREF()!`，
  读取 `INT(INDEX(n,"a;b;c"))`，并从其组中获取某个部分带主题的
  `LineWeight`，这正是重现样式级联的做法。与
  Visio 为每个选项保存的文件比较：样式、阶段标题和阶段插入的每个
  单元格都匹配；标题栏和旋转的标签也匹配，只是保存了实测文本
  高度的标题缓存（`visHeadingHeight`）和一个圆弧参数除外。
- **与 Visio 公式一致的几何图形。** 隐藏标题栏会使框架的顶部下降
  一个栏的高度，其他内容都不动；隐藏阶段标题会使泳道（及其形状）、
  列表和框架顶部之下的分隔符上升一个带的高度，并使框架和 Phase
  List 从下方缩小。原生图表的 Phase List 和分隔符在泳道被插入、
  删除或调整大小时，仍保持在泳道上方一个带的位置，Phase List 仍在泳道标题之后开始
  （此前 `relayout` 会把两者压平）。规划器把没有
  此编辑器标记行的框架视为 Visio 的（`swimlane.native`）。
- **编辑器创建的图表。** 相同的命令也适用，现在把流程图行写成普通
  数字，并且 Swimlane List 带有 `visRotateLabel`。
- **已在 Visio 16 中验证（COM）。** 带三个阶段、一个样式、旋转标签并且
  两个栏都隐藏的 Visio 图表无需修复即可打开；Phase List 按顺序报告其分隔符，
  容器报告其两个列表，并且 `visCFFStyle`、`visShowTitle` 和 `visShowPhase` 能够读回。
  编辑器创建的带两个已命名阶段、一个样式并隐藏标题的起始图同样可以打开，并按顺序报告
  各阶段。
- **仍未完成。** Visio 构建的图表的方向仍被拒绝：Visio 会换入 "Swimlane
  (vertical)" 和 "Separator (vertical)" 母版（加载项的 `USE("Swimlane (vertical)")`），
  此编辑器不复制这些母版，而仅设置列表方向单元格只会打乱泳道
  （已通过 COM 试过）。Visio 构建的垂直图表的阶段、标题栏和阶段标题
  也被拒绝：没有可用的 Visio 制作的垂直图表来确认列表布局。标题栏
  和阶段标题的几何图形取自设置单元格后 Visio 的公式级联，而不是
  功能区命令，因为其 Direction/Orientation 对话框会使自动化的 Visio 挂起（有一个
  实例被留在那里等待它）。实测文本缓存不会重新计算。
