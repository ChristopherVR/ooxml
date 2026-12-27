# 元素 API 与事件

所有框架适配器封装的都是同一个 `<docx-editor>` 自定义元素。适配器会转发这些属性，并以各自框架的习惯方式重新触发这些事件（参见[框架绑定](/zh/bindings)）。

## 特性与属性

| 属性                          | 特性              | 说明                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                |
| ----------------------------- | ----------------- | --------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| `documentModel`               |                   | 显示的 `DocumentModel`。赋值属于外部替换，而不是编辑事件；`applyDocumentModel(model)` 则原地应用一个模型。                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                          |
| `readOnly`                    | `read-only`       | 阻止本地编辑。远程协作批次仍会应用。                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                |
| `locale`                      | `locale`          | 界面语言：`en`、`fr`、`de`、`es`、`zh-CN`、`ja` 或 `ko`。文档内容绝不会被翻译。                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                     |
| `fileName`                    | `file-name`       | 当前打开文档的名称（默认为 `Document1.docx`）。                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                     |
| `reviewAuthor`                | `review-author`   | 记录在修订和批注上的作者（默认为 `Author`）。                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                       |
| `reviewDisplay`               | `review-display`  | 修订的显示方式：`all`（所有标记，默认）、`simple`（简单标记）、`final`（无标记）或 `original`（原始状态）。可在加载文档前设置；加载后修改会刷新视图，并在打印布局中重新分页。                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                       |
| `theme`                       | `theme`           | `light`、`dark` 或 `auto`。参见[主题](/zh/theming)。                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                |
| `themeColors`                 |                   | 以 `--dve-*` 自定义属性形式应用的部分令牌覆盖。                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                     |
| `wordDesignPreferences`       |                   | 可选的宿主回调 `read()` 和 `write(defaults)`，供“设计 > 设为默认值”和新建空白文档使用。清除该属性即停用偏好存储。                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                   |
| `onlineVideoHosts`            |                   | “插入 > 联机视频”可以嵌入的视频网站主机名（一个名称同时涵盖其子域名）。列表为空时该命令保持隐藏；编辑器从不加载该地址。                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                             |
| `onlineVideoSearch`           |                   | 宿主提供的视频搜索（`{ name, search(query, { signal, locale }) }`），用于联机视频的搜索框；默认没有。只有用户搜索的词语会发送给它，主机不在 `onlineVideoHosts` 中的结果不会列出。`createYouTubeVideoSearch({ apiKey })` 可适配 YouTube Data API。                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                   |
| `buildingBlocksStore`         |                   | 宿主存储（`read()`、`write(value)`），保存所有文档共享的构建基块，相当于 Word 的 Building Blocks.dotx。“将所选内容保存到文档部件库”和“构建基块管理器”随后会在文档自身的构建基块旁提供它们。                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                         |
| `fieldFileSource`             |                   | 应用程序的读取函数（`({ field, file }) => bytes`，可为异步），用于读取 INCLUDETEXT 和 INCLUDEPICTURE 指定的文件。未设置时，更新域会保留两者已保存的结果。编辑器本身不会打开任何文件；`file` 由文档作者写入（路径、网络共享或地址），请先检查。                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                      |
| `documentSigner`              |                   | 宿主的签名密钥（`{ certificate(), sign(bytes), label? }`；可用 `ooxml-core/opc` 中的 `webCryptoPackageSigner(privateKey, certificateDer)` 创建；密钥可为 RSA，或 P-256、P-384 上的 ECDSA）。启用签名行上的“签名”：文档获得 XML 数字签名（XAdES），重新打开时为只读，并提供“仍然编辑”。编辑器从不读取证书存储。                                                                                                                                                                                                                                                                                                                                                                                                                                      |
| `showThumbnails`              | `show-thumbnails` | 左侧的页面缩略图栏（仅限打印布局）。                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                |
| `atomicFields`                |                   | 正文中的每个域都是一个整体，就像结果不得更改的域：单击会选中整个域，键入永远不会编辑其结果，Backspace 或 Delete 会将其整体删除（紧挨着它时的第一次按键会先选中它）。默认为 `false`。                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                |
| `highlightEditableControls`   |                   | 在页面视图中，为读者可以键入内容的每个正文内容控件的文本添加底纹（没有锁定或 `sdtLocked`，且不在 `contentLocked` 或 `sdtContentLocked` 控件内），并随编辑、重新布局和滚动保持同步。编辑器只读，或“限制编辑”只允许阅读或批注时，在其他视图中，以及在页眉、页脚和注释中都不显示；包裹同级另一个控件的控件上的锁定不会被识别。颜色为 `--dve-editable-control` 自定义属性。默认为 `false`。                                                                                                                                                                                                                                                                                                                                                             |
| `contentLockAllowsFormatting` |                   | 允许在 `contentLocked` 或 `sdtContentLocked` 内容控件内添加或删除字符格式，作用于其文本以及其中的域、注释引用和图片：加粗、倾斜、下划线、颜色、突出显示、字体、字号、字符样式以及“字体”对话框中的其他效果（小型大写字母、双删除线）。隐藏文字无论添加还是删除仍会被拒绝，因此锁定的值不会被隐藏起来。键入、删除、拆分段落和段落属性仍被拒绝，以其他格式重新键入相同文本也是如此。这是对锁定的一种选择性例外，而锁定本身会拒绝对控件所含内容的一切更改。默认为 `false`。                                                                                                                                                                                                                                                                             |
| `fieldShading`                |                   | Word 的“域底纹”选项，仅用于显示：`'always'` 在页面视图中为每个正文域从开头到结尾添加底纹（嵌套域与包含它的域一起），`'selected'` 仅为选区触及的域添加。从不打印、导出或保存；其他视图以及页眉、页脚和注释不添加底纹。颜色为 `--dve-field-shading` 自定义属性。默认为 `'never'`。                                                                                                                                                                                                                                                                                                                                                                                                                                                                    |
| `decorations`                 |                   | `{ target, className, box? }[]`，仅用于显示：在页面视图中，每个目标（与 `reveal()` 接受的相同：域、内容控件、段落或其内容的一段）从其第一个字符到最后一个字符，每行覆盖一个方框；使用 `box: 'block'` 时，则用一个方框覆盖其所有行，从文本区域的一边到另一边（用于页边线）。每个方框带有类 `className`，它同时是一个 CSS 部件：`docx-editor::part(className)`。按顺序绘制在域底纹之上；文档中已不存在的目标会被跳过。从不打印、导出或保存。默认为 `[]`。                                                                                                                                                                                                                                                                                             |
| `readAloud`                   |                   | 朗读选项。`stopOnEdit`（默认 `false`）会在文档被编辑时同时停止朗读；替换、加载或卸载总是会停止朗读。                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                |
| `showToolbar`                 | `show-toolbar`    | 设为 `false` 会隐藏功能区；标题栏和状态栏仍保留。                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                   |
| `hiddenActions`               |                   | 要按稳定 ID 隐藏的功能区控件；参见[绑定](/zh/bindings)中的表格。                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                    |
| `ribbonAddIns`                |                   | 宿主在内置选项卡之后添加的选项卡；参见[绑定](/zh/bindings#ribbon-add-in-tabs)。                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                     |
| `collaboration`               |                   | 声明式协作（`DocxCollaborationOptions` 或 `null`）；参见[协作](/zh/collaboration#collaboration-属性)。                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                              |
| `customization`               |                   | 能力（capabilities）、隐藏的功能区选项卡（包括“文件”）、宿主的“文件”选项卡页面和宿主菜单命令（参见[自定义](#customization)）。                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                      |
| `surfaceOnly`                 |                   | 只挂载文档及其编辑界面。须在元素连接之前选择。                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                      |
| `surfaceActions`              |                   | 宿主为表面模式提供的对话框：`onOpenHyperlinkDialog`、`onOpenFindReplace` 和 `onOpenImagePicker`。                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                   |
| `googleFonts`                 |                   | 为既未安装也未嵌入的文档字体提供网页字体。未设置时遵循“文件 > 选项 > 信任中心”（默认关闭，直到开启）；`false` 将其关闭；`{ baseUrl }` 设置 CSS2 端点。                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                              |
| `clockDefaults`               |                   | 为没有 `\@` 的 DATE 和 TIME 域指定 Word 格式，例如 `{ date: 'yyyy/M/d', time: 'H:mm', language: 'zh-CN' }`。打印布局、更新域和 PDF 导出会对语言匹配的域应用这些格式。省略 `language` 即可用于所有语言。更改格式会刷新打印布局，并保留已保存的域结果。                                                                                                                                                                                                                                                                                                                                                                                                                                                                                               |
| `fonts`                       |                   | 宿主提供的字体文件：`{ family, data, bold?, italic? }`（TrueType、OpenType 或 WOFF 字节，即 `exportPdf` 接受的形式）、`FontFace`，或用于宿主所提供文件的 `{ family, src }`。在 `load` 载入的文档首次布局之前注册，用于在每个视图中测量和绘制；仅当它们是以字节或本地 `data:`、`blob:` 的 `src` 给出的 TrueType 轮廓文件（`.ttf`、`.ttc` 集合，或其 WOFF 1.0 文件）时，才会由 `exportPdf` 嵌入。基于 CFF 的 OpenType 文件（`.otf`，包括 WOFF 内的）、WOFF2 字节、损坏的 WOFF 文件或解压后超过 64 MiB 的文件、`FontFace` 对象以及远程 `src` URL 仅在屏幕上绘制：PDF 会回退到标准字体并在 `substitutedFonts` 中报告，列表变化时文档会重新布局。内容相同的新数组不算变化；编辑器离开页面时会移除这些字体。除宿主指定的 `src` URL 外，不会获取任何内容。 |
| `storage`                     |                   | 宿主管理的存储，用于保存、另存为和打开；见下方“由宿主管理的存储”。                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                  |
| `fileProviders`               |                   | “文件 > 打开”的云位置；见下方“‘文件 > 打开’中的云位置”。                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                            |
| `loading`（只读）             |                   | 文档加载期间为 true。                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                               |
| `collaborationState`（只读）  |                   | 协作房间：是否处于活动状态、房间 ID、状态、同步状态和参与者。                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                       |
| `dirty`（只读）               |                   | 编辑后为 true，保存、加载或 `markClean()` 之后为 false。                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                            |
| `limits`                      |                   | 后续加载（包括 `load(bytes)` 和“文件 > 打开”）使用的包限制（`DocxLoadLimits`）。省略的字段保持默认值；参见[绑定](/zh/bindings)。                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                    |
| `mailMergeDataSource`         |                   | 为“邮件 > 选择收件人”提供收件人；仅在用户选择该命令时调用。参见[邮件合并](/dev/mail-merge)。                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                        |
| `emailProvider`               |                   | 发送邮件合并生成的邮件。`false` 关闭发送。参见[邮件合并](/dev/mail-merge)。                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                         |

## 自定义 {#customization}

`customization` 接受一个 `WordCustomization` 对象，即 `ooxml-core/embedding` 的共享约定，其他编辑器也使用它。每个绑定都将其作为 `customization` prop 或输入转发。对象标识变化时才会应用，因此请保持其稳定；`null` 恢复默认值。

```ts
editor.customization = {
	capabilities: { print: false, export: false, copy: false },
	backstage: {
		extraPages: [
			{
				id: 'policies',
				label: 'Policies',
				render: (container, context) => {
					container.textContent = `Policies for ${context.fileName}`;
				},
			},
		],
	},
	contextMenu: {
		extraCommands: [
			{ id: 'send', label: 'Send to chat', onSelect: ({ selectedText }) => send(selectedText) },
		],
	},
};
```

| 字段                        | 作用                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                               |
| --------------------------- | ------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------ |
| `capabilities`              | `false` 会移除通往该能力的所有入口（`WORD_CAPABILITY_IDS`）：`edit`（无论 `readOnly` 如何都为只读）、`print`、`export`（另存为、导出）、`save`、`open`（新建、打开）、`share`、`copy`（复制、剪切及其快捷键）、`comment`、`review`（修订、接受、拒绝）、`find`、`settings`（“文件 > 选项”）。功能区控件、“文件”选项卡页面、快速访问中的保存、上下文菜单项、快捷键和 `file-command` 都会随之变化。`hiddenActions` 不变，两者取并集。                                                                                                                                                                                                                                                                                                                                |
| `ribbon.hiddenTabs`         | 要移除的原生功能区选项卡（`WORD_RIBBON_TAB_IDS`），包括上下文选项卡。`file` 会在任何宽度下移除“文件”选项卡及其 Backstage 视图：按键提示（Alt、F）和其他入口都无法打开它，状态栏中的兼容性说明也随之移除，已打开的 Backstage 会关闭并将焦点交还给功能区。保存、Ctrl+S、Ctrl+P、快速访问中的保存、`storage` 和 `file-command` 照常工作，除非某项能力将其移除。被隐藏的当前选项卡会切换到剩余的第一个选项卡；宿主选项卡（`ribbonAddIns`）不受影响。签名徽章和消息栏仍以纯文本显示验证状态。命令搜索会省略仅位于隐藏选项卡上的命令。更改在运行时按实例生效。                                                                                                                                                                                                           |
| `backstage.extraPages`      | 宿主在“文件”选项卡中添加的页面 `{ id, label, group?, order?, render }`，位于其分组的内置页面之后（`footer`：位于“选项”旁）。`render` 是挂载函数 `(container, context) => cleanup \| { update, destroy }`、自定义元素标签或 `{ element, properties }`。页面内容在首次显示时挂载，会收到一个 `WordRegionContext`（`editor`、`fileName`、`locale`、`canEdit`、`close`），并在页面被移除或编辑器断开连接时销毁。                                                                                                                                                                                                                                                                                                                                                       |
| `contextMenu.extraCommands` | 宿主命令 `{ id, label, icon?, group?, when?, disabled?, onSelect }`，位于内置项之上（`top`，默认）或之下（`bottom`）。`onSelect` 在菜单关闭后运行，并收到一个 `WordMenuContext`（`selectedText`、`from`、`to`、`readOnly`、`inTable`、`onLink`）。标签按原样显示（请自行本地化）。                                                                                                                                                                                                                                                                                                                                                                                                                                                                                 |
| `activeContent`             | `{ fileOrigin?, linkedMacros?, activeX? }`：宿主允许文件中的哪些宏和控件。`fileOrigin: 'internet'` 会阻止其中的宏：消息栏为红色，且没有“启用内容”。它从不启用任何内容，并且 `disable-macros` 优先。参见[嵌入指南](https://github.com/ChristopherVR/ooxml/blob/main/docs/shared/embedding.md#macros-and-controls-in-files)。                                                                                                                                                                                                                                                                                                                                                                                                                                        |
| `fontFamilies`              | “开始”选项卡的字体框和“字体”对话框提供的字体名称，用来代替 Word 的列表，例如读者所拥有的字体，包括自家字体。空名称和重复项会被忽略；未设置或为空时沿用 Word 的列表。只有提供的名称会改变：文档自身的字体仍会显示和应用，仍可键入任何名称，并且不会获取任何内容（请用 `fonts` 提供文件）。                                                                                                                                                                                                                                                                                                                                                                                                                                                                          |
| `comments`                  | 谁可以解决或重新打开线程（`resolve`，依据其第一条批注判断）以及删除批注（`delete`）：`any`（默认）、`own`（批注的作者为 `reviewAuthor`）或 `none`。窗格会省略被拒绝的控件，功能区会在被拒绝的批注上禁用“删除批注”，命令和快捷键同样会拒绝。这是一种审阅策略，而不是保护：`comment` 和 `w:documentProtection` 仍决定批注是否可以更改。                                                                                                                                                                                                                                                                                                                                                                                                                              |
| `headerFooterCues`          | Word 在页面视图中为页眉和页脚显示的屏幕提示，默认关闭。`true` 会在编辑正文时将其淡化绘制，如同 Word，并在打开某一个时以全强度显示；此时双击页眉或页脚，会在每个显示的页面上用虚线标出该部分与正文的交界，并用一个以界面语言命名它的标签（`Header`、`First page header`、`Even page footer`，文档有多个节时带有 `-Section 2-`），已打开的会突出显示，以取代围绕已打开部分的虚线框。打印和 `exportPdf` 不变。                                                                                                                                                                                                                                                                                                                                                        |
| `revisions`                 | 谁可以接受（`accept`）和谁可以拒绝（`reject`）修订：`any`（默认）、`own`（更改的作者为 `reviewAuthor`）或 `none`。使用 `own` 时，“接受”和“拒绝”只作用于插入点处当前作者的更改，“全部接受”“全部拒绝”以及“显示所有更改”和“所有格式”项会保留其他审阅者的更改。已修订的行会被整体保留或整体删除，因此在 `own` 下，包含其他审阅者更改的行仍处于待处理状态。使用 `none` 时，它们什么也不做。功能区会禁用被拒绝的控件，审阅命令无论通过何种方式调用都会拒绝。这是一种审阅策略，而不是保护：`review` 和 `w:documentProtection` 仍决定修订是否可以处理。                                                                                                                                                                                                                    |
| `forceTrackChanges`         | `true` 使修订保持开启，如同 Word 的修订保护，同时仍可接受和拒绝更改（只要 `review` 允许）。文档打开时修订和格式跟踪均已开启，“审阅 > 修订”保持按下且被禁用，“修订选项”被禁用，任何本地事务（功能区、对话框、撤消或脚本）都无法关闭记录。无论文档如何设置，此编辑器都会把自己的每次编辑记录为修订，包括格式，范围涵盖正文、页眉、页脚、注释和大纲。在协作房间中，房间的修订设置由其他参与者决定（参与者仍可为自己关闭，并保存房间所持有的内容），但此编辑器会继续记录。更改不会被跟踪的设计和样式创作不可用。这是宿主的工作流设置，而不是保护：不会向 `w:documentProtection` 写入任何内容。`{ restoreOnSave: true }` 的作用相同，并会保存文档打开时的修订和格式跟踪设置（已记录的更改保留），因此 Word 会按原有设置打开文件；在协作房间中，保存的是房间自己的设置。 |
| `protectionUser`            | 由宿主确认的当前编辑者：`{ names, groups }`，即此人在受保护文档中可以编辑其“限制编辑”例外项的名称（`w:ed`，账户或电子邮件）和组（`w:edGrp`，例如 `editors`）。不区分大小写。未设置时，无论 `reviewAuthor` 是什么，都只开放面向所有人的例外项。这是界面规则，而不是访问控制：文档本身并未加密。                                                                                                                                                                                                                                                                                                                                                                                                                                                                     |
| `allowExternalContent`      | 默认关闭。设为 `true` 时，浏览器可以加载文档链接的网络图片，这会让相应服务器知道该文档已被打开；否则图片框会说明图片未下载。PDF 导出从不请求这些图片。                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                             |

`edit: false` 是独立的只读锁，与宿主的只读开关和协作角色 `viewer` 并存：彼此互不解除，离开协作房间后它仍然保留。`readonly-change` 在 `readOnly` 中报告它，并带有 `locked: false`（只有 `viewer` 角色会设置 `locked`），且不改变 `hostReadOnly`，因此镜像 `hostReadOnly` 的绑定永远不会把该能力写回。能力是界面策略，而不是文档保护。Word 暂不提供区域替换（选项对话框、窗格）。各产品汇总：[嵌入指南](https://github.com/ChristopherVR/ooxml/blob/main/docs/shared/embedding.md)。

## 方法

| 方法                                                            | 说明                                                                                                                                                                                                                                                                                                                                    |
| --------------------------------------------------------------- | --------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| `load(bytes)`                                                   | 加载 DOCX 或旧版 DOC 字节，或加载 PDF 并将其转换为可编辑的文档（参见[PDF 导入](#pdf-import)）。失败时拒绝并触发 `document-error`。                                                                                                                                                                                                      |
| `replaceContent(bytes)`                                         | 以原地编辑的方式，用 `bytes`（`Uint8Array` 或 `ArrayBuffer`）替换当前打开的文档。应用后完成；被拒绝时以 `AbortError` reject，并保持拒绝前的文档不变。参见[宿主功能](/zh/host-features#replacing-the-open-document)。                                                                                                                    |
| `save()`                                                        | 解析为已序列化文档的 `Blob`。                                                                                                                                                                                                                                                                                                           |
| `saveBytes(options?)`                                           | 解析为原始的 `Uint8Array`。如果这些字节不会替换用户的文件，请传入 `{ copy: true }`：`document-warning` 所说的被省略内容会在保存该文件时再次提示。                                                                                                                                                                                       |
| `download(fileName?)`                                           | 保存并启动浏览器下载。                                                                                                                                                                                                                                                                                                                  |
| `exportPdf(options?)`                                           | 解析为 `{ bytes, blob, report }`：一个包含真实可选文本和矢量边框的 PDF，按打印布局显示的方式分页，不弹出任何对话框。参见[PDF 导出](#pdf-export)。                                                                                                                                                                                       |
| `markClean()`                                                   | 在宿主持久化文档之后清除脏标记。                                                                                                                                                                                                                                                                                                        |
| `applyDocumentModel(model)`                                     | 在屏幕上将 `model` 显示为文档的一次更改，而不是替换。参见[原地应用模型](#apply-document-model)。                                                                                                                                                                                                                                        |
| `reveal(target)`                                                | 滚动到域（`{ fieldInstanceId }`，简单域或复杂域）、内容控件（`{ contentControlId }`、`{ contentControlTag }`）或段落（`{ paragraphId }`，或其内容从 `data-source-start` 到 `data-source-end` 偏移量之间的区间：域标记、图片、分隔符或注释标记各计为一个），并在页面视图中将其突出显示。不更改文档或选区；没有这样的目标时返回 `false`。 |
| `getSelectionRange()`                                           | 自动化工具所寻址的正文选区：`{ start, end, text }`，每个端点为 `{ paragraphId, runIndex, offset }`，与 `splitDocxRun`、`insertDocxField` 和 `findDocxText` 在 `saveBytes()` 所写文件中读取的方式相同。当某个端点不在正文段落中时为 `null`。                                                                                             |
| `setLoadedDocument(session)`                                    | 挂载由 `loadDocument` 已解析的 `LoadedDocument`。                                                                                                                                                                                                                                                                                       |
| `openCloudFile(file)`                                           | 打开来自 `CloudFileProvider` 的文件，与“文件 > 打开 > OneDrive”相同。                                                                                                                                                                                                                                                                   |
| `setLiveEnabled(isEnabled)`                                     | 打开或关闭自动保存和实时更改。                                                                                                                                                                                                                                                                                                          |
| `getToolbarProps()`、`getNavigationProps()`、`getStatusProps()` | 宿主自建工具栏、页面导航和状态控件所需的状态与回调。                                                                                                                                                                                                                                                                                    |
| `subscribeEditorState(listener)`                                | 选区和格式变化时调用 `listener`，包括不会使文档变脏的变化。返回取消订阅函数。                                                                                                                                                                                                                                                           |
| `startCollaboration(config)`                                    | 加入协作会话；参见[协作](/zh/collaboration)。                                                                                                                                                                                                                                                                                           |
| `startYjsCollaboration(session, options)`                       | 加入同步的 Yjs 房间及其匹配的源包。                                                                                                                                                                                                                                                                                                     |
| `reconnectCollaboration()`, `resyncCollaboration()`             | 恢复 Yjs 连接，或请求提供方交换状态。                                                                                                                                                                                                                                                                                                   |
| `getPendingCollaboration()`                                     | 待发送的步骤批次，或 `null`。                                                                                                                                                                                                                                                                                                           |
| `receiveCollaboration(batch)`                                   | 应用权威端已接受的批次。                                                                                                                                                                                                                                                                                                                |
| `stopCollaboration(discardPending?)`                            | 离开会话；待处理的编辑必须被确认，或被显式丢弃。                                                                                                                                                                                                                                                                                        |
| `publishPresence`, `receivePresence`, `leavePresence`           | 临时在线状态通道；参见[协作](/zh/collaboration#在线状态)。                                                                                                                                                                                                                                                                              |

### 页面、缩放、历史与模式 {#lifecycle-methods}

以下是每个框架句柄转发的成员（参见[句柄](/zh/bindings#the-imperative-handle)）。每个成员在被调用时读取当前的编辑器状态；下一节中的事件说明何时需要重新读取。

| 方法                                                     | 说明                                                                                                                                                                                                                         |
| -------------------------------------------------------- | ---------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| `getPage()`, `getPageCount()`                            | 打印版式当前显示的页码（从 1 开始）及其总页数，来自本编辑器自身的近似分页，而非 Word 的分页。在没有页面的视图（草稿、Web 版式）中两者均为 `1`。                                                                              |
| `goToPage(page)`, `nextPage()`, `previousPage()`         | 将打印版式滚动到某一页（限制在有效页范围内）。在没有页面的视图中，或位于第一页或最后一页时返回 `false`。                                                                                                                     |
| `getZoom()`, `setZoom(percent)`, `zoomIn()`, `zoomOut()` | 以百分比表示的缩放（`100` 为实际大小）。`setZoom` 会限制在 25 到 200 之间，并像读者选择的缩放那样停止自动适应窄窗口；步长为 10 个百分点。                                                                                    |
| `undo()`, `redo()`, `canUndo()`, `canRedo()`             | 正在编辑的内容的历史记录（协作时为共享历史）。只读、加载中或没有可撤销或重做的内容时返回 `false`。                                                                                                                           |
| `getMode()`, `setMode(mode)`                             | 只要编辑器因任何原因处于只读状态，即返回 `'view'`，否则返回 `'edit'`。`setMode` 会像“编辑/查看”按钮那样设置宿主的只读开关，并触发 `readonly-change`；`'edit'` 无法解除 `viewer` 角色、已签名的文档或无法编辑的云文件的限制。 |
| `getView()`, `setView(view)`                             | 文档视图：`print`、`draft`、`web`、`read`、`outline` 或 `focus`（`DOCUMENT_VIEWS`）。`setView` 对未知视图返回 `false`。                                                                                                      |

### 原地应用模型 {#apply-document-model}

给 `documentModel` 赋值会替换文档：编辑器会被重建，因此选区、撤消历史、滚动位置和当前显示的页面都会丢失，`dirty` 也会被清除。如果宿主
从当前显示的模型派生出新模型，例如编辑器旁的表单在每次更改时都重新填充内容控件
模板（`fillContentControls(editor.documentModel, data, { template })`，
参见 `docs/docx/dev/content-controls.md`），则应改为调用 `applyDocumentModel(model)`：

- 只有存在差异的顶层块会发生变化，且在一次事务中完成，每个范围从其首次出现差异处
  到最后一次出现差异处。夹在两个已更改段落之间的段落保持原样。
- 选区会随更改映射，并且不会发生滚动。位于已更改范围内的插入点
  会移到该范围的边缘。
- 用户自己的编辑会保留在撤消历史中，并随更改映射。更改本身
  不在其中：这些值属于宿主，而“撤消”受内容控件锁定约束，因此撤消
  对锁定控件的填充会被拒绝。
- `document-change` 和 `dirty-change` 的发出方式与编辑相同；`dirty` 变为 true。
- 正文不包含的模型部分（样式、编号、节和页面设置、
  页眉和页脚、注释、批注、设置）取自 `model`；已更改的页眉和页脚
  会重新绘制。页面视图会重新排版页面，并保留当前显示的页面
  和缩放。
- 内容控件锁定不适用，因此宿主可以填充已锁定的控件；开启修订时，该更改
  不会被跟踪为修订。

在文档显示之前（元素尚未加入页面）、正在载入期间，或者
编辑器的其他保护拒绝该更改时（“限制编辑”，或结构被
锁定的表格），其行为与给 `documentModel` 赋值相同。协作会话处于活动状态时
它会抛出错误。各框架组件通过各自的 `element` 公开它（`handle.element`，或
Angular 组件的 `element`）。

### PDF 导入 {#pdf-import}

`load()` 和“文件 > 打开”接受 PDF，并按 Word 的 PDF 重排方式进行转换：文本变为连续的段落，保留字体、字号、加粗、倾斜、下划线、颜色以及上标和下标、对齐、缩进和间距；若 PDF 带有结构标记和书签，标题取自它们，否则较大的短行会成为标题；在各页顶部或底部重复出现的文本成为页眉和页脚，页码成为 PAGE 域；页面底部被正文中的标记引用的注释成为脚注；文档内部的链接（目录、交叉引用）指向其目标处的书签，点状前导符成为制表位；旋转的文本放入按原样旋转的文本框中；图片（包括内嵌图片和传真编码的图片，连同其替代文字）和外部链接保留。带框线的表格成为 Word 表格（保留合并单元格、边框和单元格底纹；在下一页继续的表格是同一个表格，其重复的标题行成为标题行），在三行或更多行中按列对齐的文本成为无边框表格。键入的项目符号和编号成为真正的列表，级别取自其缩进。两栏和三栏区域按栏依次读取，并成为具有相同栏数的节。之后文档保存为 `.docx`（文件名改为 `.docx`），PDF 本身不会改变。需要密码才能打开的 PDF 会被拒绝；仅限制权限的 PDF 可以打开。`ooxml-core/docx/pdf-import` 中的 `importPdf(bytes, options)` 在编辑器之外完成同样的转换，并按页返回报告。

矢量绘图（PDF 以路径绘制的形状、线条和图表）会成为浮动的 Word 绘图，位于文字下方，放在 PDF 绘制它们的位置：矩形、椭圆和线条成为预设形状，其他路径成为自定义几何图形，并保留填充、轮廓、不透明度和虚线；相互接触的部分保持为一个形状或组合，其中的文本保持为普通文本。被剪切路径裁切的形状和图片会按裁切后剩余的部分转换。读取器不认识的底纹（渐变）和图案，以及超出单页上限（500 个形状）的形状会被省略并报告。

此版本不会重建单元格内文本换行的无边框表格，也不会重建表格单元格内的列表；JPEG 2000 和 JBIG2 图片会被解码并保存为 PNG（无法解码数据的图片会被省略并报告）。除非为 `importPdf` 提供 `ocr` 提供方，扫描页面仍保持为图片。

### PDF 导出 {#pdf-export}

`exportPdf()`（以及“文件 > 导出 > 创建 PDF”，它会先显示一个类似 Word“发布为 PDF”选项对话框的“选项”步骤，然后下载文件）按 Word“另存为 PDF”的方式写出文档：可以选择、搜索和复制的真实文本，矢量的表格边框、底纹和线条，以矢量路径和真实文本绘制的图表和绘图形状，文本框、水印、页面边框、行号、浮动对象（位于正文、页眉、页脚和表格单元格中）以及保持原有分辨率的图片，页面与打印布局显示的一致（它绘制的是同一个布局结果）。不会把任何页面转换为图片，也不会打开打印对话框。在编辑器之外，`ooxml-ui/docx` 中的 `exportDocxPdf(model, options)` 可对任意 `DocumentModel` 完成同样的导出（通过 `media` 传入其图片），并使用打印布局所用的 canvas 进行测量；在服务器上，`ooxml-core/docx/pdf-export` 中的 `exportDocxPdf` 无需编辑器即可完成（参见[在 Node 中另存为 PDF](#pdf-export-node)）。

| 选项                    | 默认值                                             | 作用                                                                                                                                                                                                                                                                                                                                                                                                                              |
| ----------------------- | -------------------------------------------------- | --------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| `pages`                 | `'all'`                                            | `{ from, to }`（从 1 开始，包含两端）写出一个范围。在编辑器中，`'current'` 写出打印布局显示的页面（仅限打印布局），`'selection'` 只写出所选的正文内容，并在单独的页面上排版。                                                                                                                                                                                                                                                     |
| `markup`                | `'none'`                                           | `'none'` 写出接受所有更改后的文档（Word 的“文档”）；`'all'` 按“所有标记”的方式显示修订（插入内容加下划线，删除内容以各作者的颜色加删除线，并显示更改线），批注写为 PDF 注释。                                                                                                                                                                                                                                                     |
| `markupBalloons`        | `'commentsAndFormatting'`                          | `markup: 'all'` 时对应 Word 的“批注框”设置。页面会缩小，在右侧留出标记窗格，与 Word 的打印效果相同，批注框（真实文本）以作者颜色的虚线连接到对应文本；批注同时仍为 PDF 注释。`'commentsAndFormatting'` 将批注（含回复、作者和日期）和格式更改（“带格式的: 字体: 加粗”）放入批注框；`'all'` 还会把删除内容移入批注框（“已删除: ...”）；`'comments'` 只在批注框中显示批注（Word 的“以嵌入方式显示所有修订”）；`'none'` 不绘制窗格。 |
| `bookmarks`             | `'headings'`                                       | Word 的“创建书签时使用”：`'headings'` 将标题作为 PDF 的书签，按级别嵌套；`'wordBookmarks'` 列出文档的书签（不含 `_Toc` 等隐藏书签）；`'none'` 不写出书签。                                                                                                                                                                                                                                                                        |
| `taggedPdf`             | `true`                                             | Word 的“辅助功能文档结构标记”：按阅读顺序标记标题、段落、表格、图形（含替代文字）和链接；页眉、页脚和重复的表格标题行作为附加内容（artifact）。                                                                                                                                                                                                                                                                                   |
| `pdfA`                  | `false`                                            | 写出 PDF/A-2 元数据（XMP）、sRGB 输出意图和文件标识符，并用提供的字体写出没有为其指定所提供字体的字体系列的文本。若所有字体都已嵌入，文件声明并符合 PDF/A-2u（已用 veraPDF 验证）；否则声明为 PDF/A-2b，但并不符合。`report.pdfA` 说明属于哪种情况（`conformant`、`level`、`issues`）。                                                                                                                                           |
| `fonts`                 | 元素的 `fonts`，然后是页面本地的 `@font-face` 文件 | 以子集形式嵌入的 TrueType 文件（`{ family, bold?, italic?, data }`）。在同一字体系列和样式上，此处给出的列表优先于元素的 `fonts`。没有文件的字体系列，使用 `fontSubstitutions` 或替换表为其指定的所提供文件写出（Calibri 对应 Carlito），否则使用标准 PDF 字体。                                                                                                                                                                  |
| `fontSubstitutions`     |                                                    | 宿主的字体映射，例如 `{ 'Segoe UI': 'Noto Sans' }`：将文档中的字体系列映射到所提供的字体系列，优先于替换表尝试。                                                                                                                                                                                                                                                                                                                  |
| `clockDefaults`         | 编辑器的 `clockDefaults`                           | 计算机的日期和时间格式（Word 图片格式），`{ date: 'yyyy/M/d', time: 'H:mm', language: 'zh-CN' }`，用于该语言中没有 `\@` 图片的 DATE 和 TIME 域（省略 `language` 时用于所有语言），与 Word 从系统获取的方式相同。未提供时，域使用 Word 16 对其语言的默认格式（英语为 `M/d/yyyy` 和 `h:mm AM`，德语为 `dd.MM.yyyy`）。                                                                                                              |
| `pageReferenceLanguage` | 编辑器的 `locale`，否则为 `'en'`                   | `PAGEREF \p` 所显示词语（"above"、"below"、"on page N"）的 Word 显示语言；Word 用自身的语言而非域的语言书写这些词语。西班牙语、荷兰语和意大利语有对应词语，其他语言显示英语。                                                                                                                                                                                                                                                     |
| `documentProperties`    | `true`                                             | 写出标题、作者、主题和关键词。                                                                                                                                                                                                                                                                                                                                                                                                    |
| `language`              |                                                    | 文档语言（`/Lang`），例如 `en-US`。                                                                                                                                                                                                                                                                                                                                                                                               |
| `signal`                |                                                    | 用于停止导出的 `AbortSignal`。                                                                                                                                                                                                                                                                                                                                                                                                    |

“选项”步骤提供页面范围（全部；打印布局中的当前页；选中文本时的所选内容；或从某页到某页）、发布内容（文档，或显示标记的文档，并可为标记选择批注框方式）、创建书签时使用（标题或 Word 书签，取消勾选则不创建）、文档属性、辅助功能文档结构标记以及符合 PDF/A；“导出”会把这些选择映射到上述选项，“取消”或 Esc 不导出任何内容。这些选择会在同一会话中保留到下一次导出，页面范围每次都从“全部”开始。Word 的“优化”没有对应项：图片始终保持原有分辨率。取消 `exportPdf` 的 `file-command` 事件的宿主会在该步骤打开之前收到该事件。

`report` 列出已嵌入的字体和改用标准字体写出的字体、任何字体都无法写出的字符，以及按页列出被省略的内容。图表和形状在浏览器和 Node 中同样写为矢量路径和真实文本（`exportDocxPdf` 不需要 DOM：在没有 `DOMParser` 的环境中，会用不依赖 DOM 的 XML 解析器读取其绘图），其中的图片填充遵循与普通图片相同的规则（JPEG 和 PNG 直接写出，其他格式需要宿主提供解码器）。阴影会失去模糊效果，沿拱形或圆形排列的艺术字写为直线，文字的映像和三维效果会被省略，文字水印按打印布局显示的大小绘制，而不是拉伸到其形状；报告会逐一注明。超链接、指向书签的链接、交叉引用以及作为超链接生成（`\h`）的目录项仍可点击；书签不在任何已写出页面上的链接保持为纯文本（报告中会注明）。列表被标记为段落，而不是 `L`/`LI`。从不下载远程字体：请提供字体文件以嵌入文档的字体。标记批注框描述文字和段落格式的更改；表格、行、单元格和节属性的更改没有批注框或更改线（文档模型只以源 XML 的形式保留它们），一页旁放不下的批注框会在窗格顶部重叠（报告中会注明）。

#### 在 Node 中另存为 PDF {#pdf-export-node}

`ooxml-core/docx/pdf-export` 是不依赖编辑器的同一导出：它只导入布局和 PDF 写入器（没有 ProseMirror、Lit 或 DOM 代码），也不需要 canvas。提供 `fonts` 而不提供 `measurer` 时，布局会用这些文件测量文本（`createFontFileMeasurer`：使用其步进宽度，在文字要求时按 Word 的方式应用字距调整，并使用 Windows 根据字体垂直度量提供给 Word 的行高），因此换行和分页与 PDF 嵌入的字体一致。没有文件的字体系列，使用 `fontSubstitutions` 或替换表为其指定的文件进行测量，否则进行估算；`report.fontMeasurement` 说明采用了哪种方式，若某个字体系列是估算的，`report.notes` 会发出警告。相同的输入、字体和 `now` 会生成相同的字节。

```js
import { readFile, writeFile } from 'node:fs/promises';
import { loadDocx } from 'ooxml-core/docx';
import { exportDocxPdf } from 'ooxml-core/docx/pdf-export';

const { model, media } = await loadDocx(await readFile('letter.docx'));
const font = async (family, path, style = {}) => ({ family, ...style, data: await readFile(path) });
const { bytes, report } = await exportDocxPdf(model, {
	media,
	fonts: [
		await font('Carlito', 'fonts/Carlito-Regular.ttf'),
		await font('Carlito', 'fonts/Carlito-Bold.ttf', { bold: true }),
		await font('Liberation Serif', 'fonts/LiberationSerif-Regular.ttf'),
	],
	// Text in Calibri and Times New Roman is measured and embedded with Carlito and Liberation Serif
	// through the substitution table; map anything else yourself.
	fontSubstitutions: { 'Segoe UI': 'Carlito' },
	now: new Date('2026-01-01T00:00:00Z'),
});
await writeFile('letter.pdf', bytes);
console.log(report.pages, report.fontMeasurement, report.notes);
```

与 Word 16 的“另存为 PDF”（`ExportAsFixedFormat`）对比测量了以下文档：一封信函、一个带重复标题行的三页表格（分别开启和关闭孤行控制）、带页码的页眉和页脚、脚注以及一个横向节，字体为 Carlito、Liberation Sans、Liberation Serif 和 Noto Serif；导出结果的页数相同，每页的行也相同（`src/core/docx/pdf-export/word-reference.test.ts`）。这只是一个小型参考集，并非对等性声明：引擎以近似方式处理的其他布局（参见报告中的说明）仍可能以不同方式换行和分页，而估算的字体（未提供文件）通常也会如此。只读取 TrueType 轮廓；CFF 风格的 OpenType 文件既不会被嵌入，也不会被用于测量。

## 事件

所有事件都会冒泡且为 composed，因此可以穿过 Shadow 边界。

| 事件                   | Detail                               | 含义                                                                                                                                                            |
| ---------------------- | ------------------------------------ | --------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| `document-change`      | `DocumentModel`                      | 文档因编辑或审阅操作而发生变化。                                                                                                                                |
| `document-error`       | `Error`                              | 加载、保存、打印或某次编辑失败。                                                                                                                                |
| `document-warning`     | `string`                             | 非致命的提示。当它属于[共享文档的提示](/collaboration#notices)（例如协作者的内容被省略）时可以取消：除非调用 `preventDefault()`，否则编辑器会在提示栏中显示它。 |
| `readonly-change`      | `{ readOnly, locked, hostReadOnly }` | 用户在界面中切换了编辑/查看模式、调用了 `setMode()`，或角色、锁定状态发生了变化。                                                                               |
| `file-command`         | `{ command, fileName? }`             | 可取消。`command` 为 `new`、`open`、`save`、`saveAs`、`export`、`exportText`、`exportPdf`、`print` 或 `share`。                                                 |
| `dirty-change`         | `boolean`                            | 未保存更改的状态发生了翻转。                                                                                                                                    |
| `page-change`          | `{ page, pageCount }`                | 打印布局的页码或页数发生变化（分页为近似结果）。                                                                                                                |
| `ribbon-action`        | `RibbonAction`                       | 某个功能区控件被激活。                                                                                                                                          |
| `ribbon-customize`     | `readonly string[]`                  | 用户更改了显示的功能区命令；如有需要，请持久化这些 ID。                                                                                                         |
| `office-ribbon-add-in` | `{ tab, command }`                   | 选择了宿主选项卡（`ribbonAddIns`）中的某个命令。                                                                                                                |
| `presence-send`        | `PresenceMessage`                    | 本地在线状态发生变化；请将其传输给其他客户端。                                                                                                                  |
| `collaboration-send`   | `StepBatch`                          | 本地步骤待发送；请将其传输给权威端。                                                                                                                            |
| `collaboration-change` | `DocxCollaborationState`             | 协作状态已变化：`{ active, roomId, status, synced, people }`。                                                                                                  |
| `field-select`         | `FieldSelection`                     | 选区进入了另一个正文域：`{ instruction, paragraphId, runIndex, fieldInstanceId? }`。                                                                            |
| `selection-change`     | `DocxSelectionRange \| null`         | 正文选区移动或其文本发生变化；详情即 `getSelectionRange()` 的返回值。                                                                                           |
| `document-load`        | `{ model, fileName, source }`        | 文档已显示并就绪。`source` 为 `file`（`load()`、“文件 > 打开”、恢复的副本）、`cloud` 或 `model`（赋值的 `documentModel`、“文件 > 新建”）。加载失败时不会触发。  |
| `live-status`          | `{ state, connection, received }`    | 实时更改已开始，或其状态已改变（自动保存）。                                                                                                                    |
| `zoom-change`          | `number`                             | 缩放比例（百分比）发生变化：滑块、功能区、双指捏合、自动适应或 `setZoom()`。                                                                                    |
| `mode-change`          | `{ mode, view }`                     | 编辑模式（`edit` 或 `view`）或文档视图发生变化。编辑器初始状态不会触发。                                                                                        |

该包导出了类型化的事件映射（`DocxEditorEventMap`）和运行时列表 `DOCX_EDITOR_EVENTS`。

生成的文档还会触发带有 `{ command, fileName, bytes }` 的 `file-command`。
“审阅 > 比较”使用 `openComparedDocument`。邮件使用 `openMergedDocument`。
取消该事件即可在单独的会话中打开 `bytes`（一个 `Uint8Array`）。否则浏览器
会下载该文档。

各框架绑定以其框架的命名方式（例如 `onFileCommand`、`fileCommand` 和 `onfilecommand`）转发 props `fileName`、`reviewAuthor`、`reviewDisplay` 和 `themeColors`，以及事件 `file-command`、`document-warning`、`readonly-change`、`ribbon-action` 和 `ribbon-customize`。对照表见[框架绑定](/zh/bindings#binding-props-and-events)。

## Shadow 部件

标题栏（文件名、保存状态、快速访问和“告诉我”）是 shadow 部件 `title-bar`。
自行绘制文档栏的宿主可用 `docx-editor::part(title-bar) { display: none; }` 将其隐藏；功能区和状态栏保持显示。

### Shadow root 中的页面视图文本 {#print-layout-markup}

若宿主要把读者在页面视图中单击的位置映射回文档，可读取 `.dve-print-pages` 内的
这些属性（草稿视图的纸张仍位于页面之下的 shadow root 中，
因此请将查询限定在页面范围内）：

- `.dve-print-line[data-block-id]`：该行所属段落的 id，与草稿视图段落上的
  `data-id` 以及 `reveal()` 中的 `paragraphId` 相同。
- 每个文本片段上的 `span[data-source-start][data-source-end]`：其在该
  段落内容中的偏移量，其中域标记、图片、分隔符或注释标记各计为一。
- 位于已跟踪的插入、删除或移动（所有标记）之内的片段、图片或浮动绘图上的 `data-revision-id`，
  同时带有 `dve-revision-insert` 或 `dve-revision-delete` 类：即该
  更改的 id，与草稿视图的 `ins` 和 `del` 上的相同。被拆分到多行或多页的文本片段
  在每个片段上带有相同的 id。

## “文件 > 打开”中的云位置

`fileProviders`（元素的属性，也是每个绑定的 prop）接受来自 `ooxml-core/embedding` 的
`CloudFileProvider`，例如 `ooxml-core/embedding/onedrive` 中的 `createOneDriveFileProvider`。此时“文件 > 打开”会列出“此设备”以及每个提供方对应的一个位置。从某个位置打开的文件通过该位置自己的存储保存；当提供方表示文件不可编辑时，文件为只读。参见[OneDrive 集成](/zh/onedrive#open-from-onedrive-in-file-open)。

## 由宿主管理的存储

`storage`（元素的属性，也是每个绑定的 prop）接受来自 `ooxml-core/embedding` 的 `DocumentStorage`。设置后：

- “文件 > 保存”、“另存为”和 Ctrl+S 会把保存的字节交给 `storage.save(bytes, meta)`，而不是下载。`meta` 为 `{ fileName, mimeType, reason }`，其中 `reason` 为 `'save'` 或 `'saveAs'`。Promise 完成后文档被标记为已保存；如果它以 `{ fileName }` 完成，标题栏会采用该名称。拒绝会以 `document-error` 报告，文档保持未保存状态。
- 当存储提供 `open` 时，“文件 > 打开”会调用 `storage.open()`，并打开其返回的 `{ bytes, fileName }`（`undefined` 表示用户已取消）。没有 `open` 时使用文件选择器。
- 同一时间只运行一次保存：保存进行中时再次保存会被忽略，而不是排队。宿主保存期间所做的编辑会让文档保持未保存状态，因为已保存的字节不包含它。
- `file-command` 仍然先触发。调用 `preventDefault()` 的宿主自行处理该命令，此时不会调用 `storage`。“另存为”会先发出 `saveAs`，再发出 `save`。
- 移除了保存功能（`customization.capabilities.save: false`）的宿主既不会收到 `save` 事件，也不会调用 `storage.save`；此时“另存为”（`export` 能力）只会下载。

导出、导出为文本和打印仍使用浏览器。可在 **文件 > 选项 > 保存** 中为已命名的文档启用自动恢复。
提供 `readRecovery`、`writeRecovery` 和 `clearRecovery`，将恢复副本保存在宿主应用的存储中。
宿主应用打开文档时，请将 `fileName` 作为第二个参数传给 `editor.load(bytes, fileName)`。

```ts
editor.storage = {
	async save(bytes, { fileName, mimeType }) {
		await fetch(`/files/${encodeURIComponent(fileName)}`, {
			method: 'PUT',
			headers: { 'content-type': mimeType },
			body: bytes,
		});
	},
};
```

## 朗读 {#read-aloud}

Building Blocks 的钩子（`useViewerBuildingBlocks`）在 `toolbarProps` 上提供五个朗读字段。
它们不是元素的属性或事件。它们使用编辑器自身的实现（浏览器的语音合成；不会发送任何数据）。
[Building Blocks 指南](/zh/building-blocks#read-aloud)说明了它们的行为。

| 字段              | 类型                     | 行为                                                                                                     |
| ----------------- | ------------------------ | -------------------------------------------------------------------------------------------------------- |
| `canReadAloud`    | `boolean`                | 屏幕上有文档且浏览器可以朗读时为 true。只读文档同样计入。                                                |
| `readingAloud`    | `boolean`                | 仅在持有语音的编辑器中为 true。若另一个编辑器正在朗读，则为 false。                                      |
| `readAloudIssue`  | `ReadAloudIssue \| null` | 最近的问题：浏览器没有语音合成时为 `'unsupported'`，否则为 `'empty'` 或 `'error'`。没有问题时为 `null`。 |
| `onReadAloud`     | `() => ReadAloudStart`   | 朗读所选内容；未选择时从插入点朗读到末尾。若已在朗读则重新开始。返回 `'started'`，或未能开始的原因。     |
| `onStopReadAloud` | `() => boolean`          | 停止此编辑器的朗读。返回此前是否在朗读。                                                                 |

这些代码是简单的字符串联合类型。库只提供代码；提示文字由宿主编写。

```ts
type ReadAloudIssue = 'unsupported' | 'empty' | 'error';
type ReadAloudStart = 'started' | ReadAloudIssue;
```

`'error'` 表示语音失败。被取消或中断的朗读不会报告为错误。

一个切换朗读并提示空内容情况的宿主 React 按钮：

```tsx
import { DocumentCanvas, useViewerBuildingBlocks } from 'docx-react-viewer';

function EmbeddedWord({ documentModel }) {
	const { canvasProps, toolbarProps } = useViewerBuildingBlocks({ documentModel });
	return (
		<>
			{toolbarProps && toolbarProps.readAloudIssue !== 'unsupported' && (
				<>
					<button
						disabled={!toolbarProps.canReadAloud}
						aria-pressed={toolbarProps.readingAloud}
						onClick={() =>
							toolbarProps.readingAloud
								? toolbarProps.onStopReadAloud()
								: toolbarProps.onReadAloud()
						}
					>
						{toolbarProps.readingAloud ? 'Stop reading' : 'Read aloud'}
					</button>
					{toolbarProps.readAloudIssue === 'empty' && <span role="status">Nothing to read.</span>}
				</>
			)}
			<DocumentCanvas {...canvasProps} />
		</>
	);
}
```

文档被替换或重新加载时，以及编辑器卸载时，朗读会停止；普通编辑只有在设置 `readAloud: { stopOnEdit: true }` 时才会停止朗读。可选的 `Toolbar` 会使用同样的字段绘制它自己的“Read aloud”开关。
