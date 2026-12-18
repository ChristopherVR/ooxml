---
title: 运行环境
description: 了解 pptx-viewer 在浏览器、Node.js 和 Web Worker 中的支持范围，以及浏览器沙箱带来的平台行为差异。
---

# 运行环境 {#runtime-environments}

`pptx-viewer` 分为不依赖 DOM 的核心引擎和仅在浏览器中运行的 UI 组件。本页介绍各部分的运行环境，以及由浏览器沙箱直接决定的平台行为。

## 支持的环境 {#where-it-runs}

| 环境                       | 支持范围   | 注意事项                                                                                                                                    |
| -------------------------- | ---------- | ------------------------------------------------------------------------------------------------------------------------------------------- |
| 浏览器                     | 支持       | 提供完整功能：解析、渲染、编辑、导出和协作。                                                                                                |
| Node.js（包括 Serverless） | 仅核心引擎 | `pptx-viewer-core` 的加载、编辑、保存、Markdown/SVG 转换和加密不依赖 DOM。UI 组件、位图导出（`html2canvas`）和 EMF/WMF 转换属于浏览器功能。 |
| Web Worker                 | 仅核心引擎 | 与 Node.js 的范围相同，核心引擎不依赖 DOM。                                                                                                 |

## 平台说明 {#platform-notes}

以下差异来自浏览器的安全沙箱。浏览器无法像桌面应用一样访问所有系统能力，这些差异不属于待补齐的组件功能。

### 字体 {#fonts}

浏览器无法像桌面应用一样直接使用完整的系统字体目录，因此 `pptx-viewer` 按三个步骤解析演示文稿中的字体：优先使用阅读者设备上已安装的原字体；否则在排版前从 Google Fonts 加载经过验证、字形度量兼容的替代字体（Calibri -> Carlito、Cambria -> Caladea、Arial -> Arimo、Times New Roman -> Tinos、Courier New -> Cousine、Georgia -> Gelasio），使换行和文本尺寸尽量保持与 PowerPoint 一致；两者均不可用时，才通过 PANOSE 分类回退到同类通用字体，此时字形度量可能发生变化。

加载演示文稿时，查看器会短暂等待（150 毫秒）幻灯片所用的 Google Fonts 字体，使已缓存的字体不会先以替代字体显示。首次下载在慢速网络上不会拖延演示文稿：超过 150 毫秒，或请求失败（离线、被拦截）时立即以度量兼容的替代字体显示演示文稿，下载期间状态栏显示“正在下载字体（1/2）”，迟到的字体在到达后重新排版。已安装和嵌入的字体无需等待。

所有五种绑定的“开始”字体下拉框还会列出 Google Fonts 实际支持的字重，例如 `DM Sans Light`、`DM Sans Medium` 和 `DM Sans SemiBold`。常规字重保留原字体名；选择字重后，保存文件也保留该名称。内置元数据不会为未知、嵌入或自定义字体虚构字重。宿主可从不依赖 DOM 的运行时入口 `ooxml-ui/pptx/render/font-catalog` 导入 `buildFontCatalog`，并设置 `{ includeWeightVariants: true }` 获取相同的 `{ family, weight }` 变体，无需导入编辑器。省略该选项时，目录输出保持不变。参见[字体选择器 API 表](https://github.com/ChristopherVR/ooxml/blob/main/docs/shared/font-loading.md#font-picker-weights)。

持有演示文稿字体授权的宿主可以通过 `fonts` 选项（所有绑定均支持）把字体文件交给查看器：URL 来源（`blob:`、base64 `data:` 或 `http(s):`）、字体字节（`{ family, data: Uint8Array, bold?, italic? }`）或 `FontFace` 对象。它们在加载的演示文稿显示之前注册到页面的字体集中，因此首次排版即使用这些字体；宿主提供的字体族视为已安装，不会为其请求 Google Fonts。它们在“开始”字体选择器中排在最前，屏幕显示、艺术字轮廓、幻灯片图片导出和打印都会使用；导出 PDF 时嵌入字节以及 `data:` 和 `blob:` 来源。更改该选项会注册新字体、移除旧字体（包括艺术字轮廓中的旧字体）并重新测量文本；卸载查看器会移除全部字体。不会存储任何内容，除宿主指定的 `http(s):` 来源外也不会发起任何请求。

### 字体与隐私 {#fonts-and-privacy}

从 Google Fonts 获取替代字体时，读者的浏览器会访问 `fonts.googleapis.com` 和 `fonts.gstatic.com`，从而向 Google 暴露读者的 IP 地址。默认情况下由读者通过 文件 > 选项 > 信任中心 选项“下载未安装或未嵌入的字体（Google Fonts）”决定，该选项默认开启。关闭后立即作用于当前打开的演示文稿（查看器会移除其网络字体样式表）以及之后的每次加载，并与其他选项一起保存。宿主可以改用 `googleFonts` 选项来决定，所有绑定均支持：

- 未设置（默认）：由信任中心选项决定；开启时按上文所述从 Google Fonts 加载替代字体；
- `googleFonts: false`：不向 Google 发送任何请求；文字使用已安装字体、演示文稿中嵌入的字体或 PANOSE 回退字体，因此换行可能与 PowerPoint 不同。信任中心选项显示为关闭且只读；
- `googleFonts: { baseUrl: 'https://fonts.example.com/css2' }`：改为向自托管镜像发送相同的 CSS2 请求，信任中心选项显示为开启且只读。镜像必须按 Google Fonts CSS2 查询格式（`?family=...&display=swap`）返回兼容的 `@font-face` CSS，字体文件也应自托管，才能确保没有请求到达 Google。若 `baseUrl` 不是绝对的 `http(s)` URL，则关闭回退（该选项随之显示为关闭且只读）并输出警告。

WordArt 字形轮廓的获取以及幻灯片图片导出时内联的网络字体也遵循该选项，因为两者都复用查看器解析出的样式表 URL。两者都通过 `fetch()` 读取 CSS 和字体文件，因此镜像必须像 Google 自己的服务器一样发送 CORS 响应头（`Access-Control-Allow-Origin`）。

### 外部内容与隐私 {#external-content-and-privacy}

演示文稿可以将图片（包括图片填充和图片项目符号）、视频、音频、海报帧以及动画、切换和超链接的声音链接到其他服务器（`TargetMode="External"` 关系），而不是嵌入文件中。获取这些内容会让该服务器的运营者得知读者的 IP 地址以及演示文稿已被打开。与 Microsoft PowerPoint 一样，查看器在打开演示文稿时不获取任何链接内容：功能区下方的安全栏显示“已阻止对外部图片和其他媒体的引用”，并提供**启用内容**，随后会显示这些内容。不会重新打开任何内容：已保存和未保存的编辑、当前幻灯片和撤消历史记录都会保留。该选择在打开另一个演示文稿之前有效，且不会被保存。信任中心选项“允许外部内容”（默认关闭）会不经询问直接获取。宿主可以改用 `allowExternalContent` 选项来决定，所有绑定均支持：

- 未设置（默认）：被阻止并显示安全栏，除非读者已开启信任中心选项；
- `allowExternalContent: false`：不获取任何链接内容，也不显示安全栏，幻灯片只显示嵌入的内容，信任中心选项显示为关闭且只读；
- `allowExternalContent: true`：不经询问获取链接内容，该选项显示为开启且只读。

该值适用于查看器打开的每个演示文稿，包括为“比较”打开的演示文稿以及从其他文件重用的幻灯片；更改立即生效，无需重新加载演示文稿。超链接不受影响：只有读者点击时才会打开。字体单独控制：既未安装也未嵌入的演示文稿字体会从 Google Fonts 加载，除非通过信任中心选项“下载未安装或未嵌入的字体”或 `googleFonts` 选项关闭（参见[字体与隐私](#fonts-and-privacy)）。

在协作会话中，链接地址是共享演示文稿内容的一部分，但每位参与者的查看器各自决定获取什么：每位参与者都会看到安全栏并自行选择**启用内容**，一位参与者的选择绝不会让另一位参与者的浏览器联系链接的服务器。`allowExternalContent` 同样按查看器分别生效。

### 加载限制 {#load-limits}

宿主若要打开不受信任的演示文稿（公开上传、附件等），可以用 `limits` 选项限制单个演示文稿能引起的工作量。所有绑定均支持该选项，并会原样传给 `PptxHandler.load`：

| 字段                   | 默认值  | 限制对象                                                        |
| ---------------------- | ------- | --------------------------------------------------------------- |
| `maxInputBytes`        | 不限    | 交给查看器的文件本身，在打开之前检查。                          |
| `maxUncompressedBytes` | 500 MiB | 解压后的压缩包，先按声明的大小检查，读取每个部件时再次检查。    |
| `maxEntries`           | 65,536  | 压缩包中的部件（ZIP 条目）数量；65,536 也是允许的最大值。       |
| `maxSlides`            | 不限    | `ppt/presentation.xml` 中列出的幻灯片，在解析任何幻灯片前检查。 |
| `maxShapes`            | 不限    | 幻灯片上创作的元素（含组合内的成员），每解析一张幻灯片时计数。  |

未设置或省略某个字段时保留默认值，因此不设置 `limits` 的查看器行为与以前相同。超出限制的演示文稿会在该检查处停止加载，查看器显示加载错误界面，并给出注明限制和演示文稿实际值的本地化消息，例如“此演示文稿有 120 张幻灯片，超过此查看器允许的 100 张。”不是正有限数的值会被作为错误拒绝，而不是被忽略。这些限制适用于查看器打开的演示文稿（`content` / `source` 演示文稿以及 文件 > 打开），不适用于用户为“比较”或“重用幻灯片”选择的文件；更改从下一次加载起生效。不使用查看器时，可以将同一对象作为 `handler.load(buffer, { limits })` 传入（参见[加载选项](../core/loading.md#load-options)）。

### 沙盒框架与观众窗口 {#sandboxed-audience-window}

展示不受信任演示文稿的宿主，可以把查看器放进不带 `allow-same-origin` 的 `<iframe sandbox="allow-scripts allow-popups">` 中。此时框架具有不透明来源：没有 IndexedDB，也没有 `BroadcastChannel` 的对端，其地址可能是 `about:srcdoc` 或 `blob:` URL。演示者视图的“打开观众窗口”默认三者都要用到（它把演示文稿存入 IndexedDB，通过 `BroadcastChannel` 让观众端保持同步，并在页面自身的地址打开观众窗口），因此在这样的框架中无法独立工作。交接失败时，查看器会关闭空白的观众窗口，并通过错误回调（`onError`、`@error`、`(error)`、`onerror`）报告“观众窗口无法接收演示文稿，因此已关闭。”；它绝不会静默失败。

所有绑定（React、Vue、Angular、Svelte 和原生 JavaScript）都提供 `presenterSession` 选项，让宿主自行完成交接。省略的钩子保持默认行为。

| 钩子                                   | 端     | 取代的内容                                                                                                                                                                      |
| -------------------------------------- | ------ | ------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| `audienceUrl(sessionId)`               | 演示者 | 观众窗口打开的页面（即本页面的地址）。必须是不含凭据的 HTTP(S)；查看器会追加 `#pptx-audience&nonce=<sessionId>`。                                                               |
| `storeDeck(sessionId, bytes, context)` | 演示者 | IndexedDB 存储。`context.audienceWindow` 是 `window.open()` 返回的 `Window`，此时仍是空白：应在观众页面加载后再响应其请求，而不是立即发送演示文稿。                             |
| `loadDeck(sessionId)`                  | 观众   | 读回演示文稿。没有自带演示文稿的观众查看器会在挂载时调用它一次（原生 JavaScript 查看器即使没有该钩子也会读取 IndexedDB 副本；框架绑定与以往一样，把默认的观众端加载留给宿主）。 |
| `channel`                              | 双方   | 用于快照（幻灯片、指针、黑屏、墨迹、字幕）的 `BroadcastChannel`。由宿主持有：查看器只订阅和取消订阅，从不关闭它。改用 `createChannel()` 则每个会话打开一个，由查看器关闭。      |
| `clearDeck(sessionId)`                 | 双方   | 会话结束时清除已存储的演示文稿。请使其幂等。                                                                                                                                    |

向演示者的查看器和观众页面的查看器传入同一个选项。在 React、Vue、Angular 和 Svelte 中，该选项在查看器挂载时读取（Vue：幻灯片放映组件）；Angular 的观众端在首次渲染并设置好输入之后才连接。

**请把交接视为私密数据传输。** 它包含整个演示文稿和演讲者备注，快照还可能携带字幕和墨迹。
查看器不会选择网络传输方式；在共享这些数据之前，由宿主负责验证接收方。会话 ID 用于关联消息，
并不能认证接收方。

- **对非不透明的接收方使用 `window.postMessage` 时：** 配置预期的来源，包括协议、主机和端口。
  发送私密数据时使用这一确切的 `targetOrigin`。接收时，验证发送方预期的 `event.origin` 和
  `event.source`，再检查会话 ID 和消息结构，然后才接受。窗口引用标识的是窗口，而不是当前
  加载在其中的文档。
  参见 [MDN 关于发送窗口消息的指南](https://developer.mozilla.org/en-US/docs/Web/API/Window/postMessage#security_concerns)。
- **当参与方是不透明来源时：** 字符串 `"null"` 并不标识可信来源。不要在使用通配符的窗口消息中传递
  演示文稿字节或快照。应先由可信宿主为双方建立私密且经过验证的通道，再传输数据，例如通过现有的
  已认证宿主桥接为每个会话提供一个端口。如果宿主无法验证交接，就应拒绝，而不是改用通配符重试。

在两端都把宿主已验证的传输接入查看器：

```ts
// Host-provided PptxPresenterSessionOptions for the presenter and audience roles.
createPptxViewer(frameRoot, { source, presenterSession: presenterOptions });
createPptxViewer(audienceRoot, { presenterSession: audienceOptions });
```

演示项目的 `?hostAudience=1` 模式（`demos/pptx/shared/demo-presenter-session.ts`）只展示非不透明的情形：
两个窗口都是演示自己的页面，因此它把每条消息都发送到该页面的来源，并且只接受来自该来源中预期窗口的消息。
它不是不透明框架的参考模式。

框架仍需要 `allow-popups` 才能打开观众窗口。该选项不会改变任何沙盒标志；即使弹出窗口的地址是 HTTP(S)，
它也可能继承框架的限制并具有不透明来源。不要仅为让此功能运行而放宽沙盒。会话结束或已验证的交接失败时，
请丢弃已存储的演示文稿，并拆除宿主持有的监听器或端口。查看器共享哪些内容，参见[隐私](../../../../PRIVACY.md)。

### 观众窗口显示的内容 {#audience-window-chrome}

观众窗口只是镜像演讲者的画面，与 PowerPoint 一致。在所有绑定中，它显示幻灯片以及演讲者与其共享的内容（激光笔、墨迹、黑屏、字幕），但不显示任何接受输入的元素：没有放映工具栏、没有触控控件、没有右键菜单，在幻灯片上点击或滑动也不会有任何效果（按键本来就已被忽略）。当演讲者结束放映，而浏览器拒绝关闭该窗口时，黑色结束画面只显示“幻灯片放映结束。”，不再显示“点击退出”。`ooxml-ui/pptx` 中的共享函数 `slideShowChrome()` 为所有绑定做出这一决定。

演讲者可以使用演示者视图工具栏上的笔、荧光笔、橡皮擦和激光笔，在控制台的当前幻灯片上绘制，所有绑定的行为相同。在手机上（视口宽度小于 768px，或触屏高度小于 500px 且宽度小于 1024px，即横放的手机），每个绑定都会显示单列控制台以取代分屏控制台，同样的四个工具位于当前幻灯片上方，并以相同方式在其上绘制。该控制台会按演示文稿的宽高比把当前幻灯片适配到屏幕：手机竖放时按宽度适配，横放时则位于备注左侧，并同时受高度限制（共享函数 `mobilePresenterLayout()`）。幻灯片下方依次是下一张幻灯片、演讲者备注以及上一张和下一张按钮。转动手机或调整窗口大小跨越该宽度时，放映过程中控制台会随之切换。分屏控制台则在所有绑定中把幻灯片适配到其窗格，并在窗格尺寸变化时重新适配。观众窗口会把这些墨迹和激光点绘制在幻灯片本身之上，而不是整个窗口之上：当窗口的形状与幻灯片不同、幻灯片有留白时，激光点和墨迹仍然停留在演讲者标注的内容上。黑屏和字幕仍然覆盖整个窗口。`ooxml-ui/pptx` 中的共享函数 `presenterInkMirror()` 和 `createPresenterInkInput()` 为所有绑定决定几何关系和输入处理。

要为观众窗口设置样式，请选择 `pptx-audience` 类或 `data-pptx-audience` 属性。原生 JavaScript 查看器、React 和 Svelte 会把两者都设置在查看器根元素上，Vue 和 Angular 设置在幻灯片放映覆盖层上（Vue 会将其传送到 `<body>`）；原生 JavaScript 查看器还会设置 `pptxv-audience`。

```css
[data-pptx-audience] {
	cursor: none;
}
```

### 运行程序动作（`ppaction://program`） {#run-program-actions-ppaction-program}

PowerPoint 的“运行程序”动作设置可以解析，并在加载和保存过程中完整保留原始程序路径或命令。编辑时，也可以像其他动作一样在“动作设置”对话框中查看和修改。浏览器无法执行的是桌面 PowerPoint 在放映时所做的事：启动本地可执行程序。Web 平台出于安全设计，没有提供让网页启动任意本地程序的 API。

放映过程中点击带有“运行程序”动作的形状时，会显示一条不阻塞操作的提示，列出解析后的完整命令，并提供一键复制按钮。命令包含作者输入的路径及参数；OOXML 将它们保存为一个不透明字符串，没有独立字段可供拆分。演讲者可以查看 PowerPoint 原本要执行的命令，再自行决定是否在浏览器外启动。此次点击仍被视为已处理，不会同时切换到下一页，与其他动作类型一致。五个组件共用同一个判断函数（`src/ui/src/pptx/render/presentation-action.ts` 中的 `runProgram` 意图，以及 `src/ui/src/pptx/render/run-program-notice.ts`），`e2e/pptx/run-program-notice.spec.ts` 会在五个演示应用中检查提示、复制按钮及点击事件的消费行为。

实现过程中还修复了两个问题。最初 React 将提示渲染为放映时调用 `requestFullscreen()` 的元素的兄弟节点，而系统级全屏元素的顶层会盖住其外部内容，不受 CSS `z-index` 影响，导致复制按钮可见却无法点击。现在提示通过放映舞台自身的浮层插槽渲染，与其他放映界面元素放在一起。此外，不符合 URI 格式的目标字符串（例如 `notepad.exe C:\temp\notes.txt`）在保存时未被识别为外部关系目标，导致 `ppaction://program`、`hlinkfile` 和 `hlinkpres` 的 `TargetMode="External"` 校验失败。保存流程现在会为这三种动作强制设置 `External`。

### 媒体播放 {#media-playback}

音视频播放依赖浏览器自身支持的编解码器。WMV 等旧格式可能无法播放，受 DRM 保护的媒体也无法播放。`pptx-viewer` 使用浏览器原生媒体元素播放，因此只能解码浏览器提供相应编解码器的格式，这属于平台限制。

## 相关阅读 {#related-reading}

- [功能限制](/zh/guide/limitations)：尚未解决的功能缺口。
- [视觉效果还原](/zh/guide/visual-effects)：CSS/SVG 效果的近似实现及验证依据。
