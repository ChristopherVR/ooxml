---
title: 宿主自有协作
description: 提供现有的 Yjs 文档、awareness 和同步状态，而无需让查看器拥有传输层。
---

# 宿主自有协作 {#host-owned-collaboration}

当你的应用已经拥有身份验证、Yjs provider、离线存储或共享连接时，请使用 `collaboration.externalSession`。React、Vue、Angular、Svelte 和 Vanilla 都接受相同的约定。查看器负责其幻灯片 schema 和在线状态（presence）；宿主负责连接、重连、授权和资源生命周期。

```ts
import type { CollaborationConfig, ExternalCollaborationSession } from 'pptx-react-viewer';

// 这些资源和 store 属于你的应用，而不是某次查看器挂载。
const session: ExternalCollaborationSession = {
	doc: hostDocument,
	awareness: hostAwareness,
	getSnapshot: () => connectionStore.getSnapshot(),
	subscribe: (listener) => connectionStore.subscribe(listener),
};

const collaboration: CollaborationConfig = {
	roomId: 'presentation-123',
	serverUrl: '', // 共享配置要求提供，但外部会话不会使用。
	userName: 'Alice',
	sessionIntent: 'join',
	externalSession: session,
};
```

请从你所用框架对应的包中导入这些类型，并将 `collaboration` 传给其常规的查看器属性或选项。文档必须是真正的 `Y.Doc`；awareness 必须属于该文档。请保持 session 对象稳定，并在 `status` 或 `synced` 变化时通知订阅者。订阅会返回一个取消订阅函数。

宿主与查看器必须解析到同一个 Yjs 运行时。查看器不会把 Yjs 打包进自身，而是将其声明为可选的 peer 依赖。无论使用内置协作还是宿主自有协作，都请在应用中安装 `yjs`：

```sh
npm install yjs
```

不使用协作的普通查看和编辑不需要此 peer 依赖。宿主还需自行安装所选的 provider 和 awareness 实现。如果依赖树中存在多个 Yjs 版本，请进行去重：来自不同运行时副本的类型无法安全地混用。

## 保存前检查未发布的编辑 {#checking-unpublished-edits-before-saving}

从 `ooxml-core/pptx/editor/render/collaboration-reconcile` 导入 `tryRebaseSlides`，依次传入最初读取的幻灯片、编辑后的副本和房间当前的幻灯片。与 `rebaseSlides` 不同，如果无法确认双方的修改都得到保留，此函数不会返回演示文稿。

- `status: 'merged'` 返回 `slides`，也包括没有变化的情况。不同字段可以独立修改。对于格式不变的单个文本片段，也可以合并互不影响的词语修改。
- `status: 'conflict'` 给出首个需要检查的 `slideId`、可选的 `elementId` 和 `field`。嵌套字段和包含多个富文本片段的修改按整个字段检查，因此即使修改兼容，也可能需要复核。
- `status: 'unsupported'` 表示无法确认对象身份或顺序、元素类型改变，或输入无法读取。重新加载后，编辑器可能按位置重用 ID。因此，每张幻灯片还必须有唯一的原生 `slideId`，每个顶层形状也必须有在该幻灯片内唯一的原生 `shapeId`。三个快照中的编辑器 ID 和原生 ID 均须按顺序一一对应。如果新对象尚无原生 ID，请先保存并重新打开文件，再获取基准快照。

此函数只检查幻灯片数据，不检查文件包中的其他部分或 Yjs 历史。请使用同一演示文稿的快照。写入前应确认房间自读取后未发生变化；如有变化，请用最新的房间内容重新检查。此函数不会锁定或写入房间。

## 将原始图片保留在 PPTX 中 {#keeping-original-pictures-in-the-pptx}

如果所有参与者都有对应的 PPTX 文件，可以从 `ooxml-core/pptx/editor/render/collaboration-sync` 导入 `createPackageCollaboration`。每次加载后，使用加载这些字节的处理程序调用 `createPackageCollaboration(fileBytes, path => handler.getImageData(path))`。此方式无需不可变基础文档，也不必把原始位图上传到协作房间。

1. 仅在初始化空房间时，对已加载的幻灯片（无论是否已编辑）调用 `media.prepareSeed(slides, budgetBytes)`。将返回的幻灯片交给 `writeSlidesToYDoc`。未编辑的图片和背景（包括许多幻灯片共用的版式或母版图片）按包内路径共享。如果返回 `'unsupported-media'` 或 `'size-limit'`，请勿初始化。预算涵盖准备好的幻灯片中所有内联图片，包括保留的 data URL 和转换后的本地 URL，但不包括文档编码后的其余内容，仍需检查传输上限。
2. 在 React、Vue、Svelte、Angular 和 Vanilla 中，将 `packageBackedMedia: true` 与 `externalSession` 一起传入。查看器会等待宿主初始化房间，并在画布和缩略图栏中绘制仅记录路径的图片和背景。创建、加入或恢复房间时，请通过宿主的 `content` 或 `source` 传入同一份基础 PPTX。在 Vanilla 中，可先加载文件再调用 `startCollaboration`，也可等待 `startCollaboration` 完成后再用 `loadFile` 或 `loadUrl` 加载。会话处于活动状态时，这两个方法只加载基础文件，不替换或发布其中的幻灯片。请将基础文件与后续导出分开保存。打开其他演示文稿之前请先退出房间。
3. 如果在内置界面之外自定义渲染，可调用 `await media.resolveDisplay(roomSlides)`，或为每个渲染区域创建 `media.bindDisplay(render)`。模型变化时调用绑定的 `show(roomSlides)`，重新加载或卸载时调用 `dispose()`；绑定会忽略过时的结果。同一个实例的各渲染区域共享进行中的读取与未命中缓存。`media.project(roomSlides)` 同步返回已缓存的结果，不会发起读取。编辑和保存时仍使用原始房间数据。

仅在所有客户端都支持此约定时使用。加入者的文件中必须在原路径（可位于任意包文件夹）下有对应的媒体。在房间幻灯片中，`backgroundImagePath` 代替背景图片。加载时会在每张幻灯片以及设置了图片路径的每个元素上记录 `packageFingerprint`：它是包内所有图片部件的名称、CRC-32 值和大小的摘要。它是普通数据，编辑、撤销、`structuredClone`、Worker 消息和 JSON 都会保留它。只有旁边的指纹与 `fileBytes` 一致且该部件存在时，路径才可信。保存不会使指纹失效，除非保存添加、删除或重写了图片部件。删除最后一张显示某个部件的图片后，保存的文件中会移除该部件。在发生此类保存后，请用当初加载的文件初始化，或重新加载保存后的文件。来自其他演示文稿的图片（例如 `mergePresentation` 添加的幻灯片或粘贴的元素）保留原演示文稿的指纹，因此保留其内联数据；如果此类图片只有路径或仅在当前页面有效的 URL，`preparePackageSlides` 会返回 `'unsupported-media'`。与 ZIP 目录一样，指纹按 CRC-32 和大小区分部件，而不是按字节的加密摘要。匹配的路径会按原样采用，因此编辑时必须清除它。请使用 `ooxml-core/pptx/editor/render/slide-background-patch` 中的 `mergeSlidePatch` 或内置的背景补丁编辑背景，它们会在替换或删除图片时清除该路径。替换图片时请使用 `ooxml-core/pptx` 中的 `replacePicturePatch`，它会清除图片路径并设置 `imageDataEdited`。删除并保存后，在仍处于打开状态的演示文稿中撤销，可重新连接普通幻灯片的图片：该演示文稿保留了保存文件中已省去的图片部件。撤销无法恢复已删除的备注部件中的图像或缺失的媒体数据。需要异步上传的本地图片项目符号会返回 `'unsupported-media'`。导出 PDF（包括备注页和背景）时，请传入房间幻灯片和 `loadImage: path => handler.getMediaArrayBuffer(path)`。打印渲染器需要图片字节，而非显示用的 URL。

## 仅共享不可变 PPTX 的更改 {#sharing-only-changes-to-an-immutable-pptx}

如果所有参与者都有同一份原始文件，可以从 `ooxml-core/pptx/editor/render/collaboration-overlay` 导入 `openPptxOverlay`。五个框架都沿用 `externalSession` 约定。宿主仅在独占创建空房间时设置 `initialize: true`，加入时先恢复并同步专用的 `room`。调用 `await openPptxOverlay({ source, room, initialize, onError })` 后，将 `room` 和 `overlay.awareness` 交给 provider，将 `overlay.session(connectionStore)` 作为查看器的 `externalSession`，并使用 `sessionIntent: 'join'`。

每个 `room` 对象只能有一个活动的叠加层，否则编辑器会共用同一个 Yjs 客户端 ID。并发编辑器应各自使用独立且已同步的 `Y.Doc`。

持久化 `room`，单独保留不可变的 `source`（`Uint8Array`），不要用导出的文件覆盖它。每个客户端仍在本地解析整个文件，原始文件和导入结果必须完全相同。房间只追加更改，移动复杂幻灯片仍可能产生较大的更新。应在达到预算前协调切换到新的基准和房间。失败时停止编辑，提供恢复本地更改的途径，并在确认保存前检查 `overlay.error`。卸载查看器、完成保存并断开连接后调用 `overlay.destroy()`。

每个客户端会把图表副本保存到自己的包中。如果一位协作者删除了源幻灯片，而另一位正在粘贴其中的图表，下次保存时仍可能从原始演示文稿解析出该图表。请让所有参与者使用同一份基准文件。仅靠房间无法提供缺失的源图表或嵌入对象。

## 使用共享协作约定 {#using-the-shared-collaboration-contract}

Word、Excel 和 Visio 接收来自 `ooxml-core/collab` 的同一种 `collaboration` 选项形状（`CollaborationOptions`：`roomId`、`serverUrl`、`provider`、`session`、`user`、`intent`）。PowerPoint 在其 `collaboration` 属性中除自有的 `CollaborationConfig` 外，也接受相同的形状，因此嵌入多个产品的宿主可以向它们传入同一个会话：

```ts
import { createCollabSession, transportProvider } from 'ooxml-core/collab';

const session = createCollabSession({ roomId, provider: transportProvider({ transport }), user });
// <PowerPointViewer collaboration={{ session, user: { name: 'Ada' }, intent: 'join' }} />
```

- `session` 是借用的：它会成为 `externalSession`，查看器绝不会销毁它。会话由宿主创建、连接和销毁。`roomId` 默认为该会话的房间。
- `user.name`、`color`、`avatar` 和 `role` 分别映射到 `userName`、`userColor`、`userAvatar` 和 `role`；`intent` 映射到 `sessionIntent`。当两者同时设置时，显式的旧版字段优先。
- 每个绑定在读取该属性的位置都会运行同一个 `resolveCollaborationConfig`（来自 `ooxml-ui/pptx`），因此行为一致。旧版 `CollaborationConfig` 会原样返回。

没有 `session` 时，同样的选项也涵盖宿主不想为其构建会话的情形：

```ts
// 你自己的传输层：查看器围绕它打开并销毁会话。
collaboration = { roomId, provider: transportProvider({ transport }), user: { name: 'Ada' } };
// 无服务器：此浏览器的标签页和窗口通过 BroadcastChannel 共享。
collaboration = { roomId, user: { name: 'Ada' } };
```

传输方式按共享的顺序选择：`session`（借用，绝不销毁）> `provider` > `serverUrl` > BroadcastChannel。对于 `provider` 和 BroadcastChannel 房间，查看器会调用 `openCollaborationSession`（仅在此时才导入 `ooxml-core/collab` 运行时，并共用同一份 Yjs 副本），通过宿主 `session` 所走的同一条借用会话路径呈现该会话，并在停止、卸载或配置变化时销毁它。会话在同步后即可写入，或者对于网状网络中的单独节点，在宽限期之后可写入；`intent: 'join'` 仍会等待房间中的演示文稿，`role: 'viewer'` 保持只读。会话打开期间状态报告为 `connecting`，房间名称无效或浏览器不支持 BroadcastChannel 时报告为 `error`。

旧版 `CollaborationConfig` 保留其传输方式：`serverUrl` 选择 y-websocket，`transport: 'webrtc'` 或空白的 `serverUrl` 选择无服务器的 y-webrtc（它也会同步同一浏览器的标签页）。只有既未指定 `serverUrl` 也未指定 `transport` 的共享约定输入才会使用 BroadcastChannel 房间。查看器的 presence 与会话的身份心跳共用 awareness 的 `presence` 字段；查看器会在心跳之间保留其幻灯片和光标载荷，因此远程光标会持续显示。

## 报告共享状态 {#reporting-the-shared-state}

每个绑定报告的 `CollaborationState` 都与 Word、Excel 和 Visio 相同（`active`、`roomId`、`status`、`synced`、`people`，其中本地用户标记为 `self`；类型来自 `ooxml-core/collab`，各包也会重新导出）。它在会话启动或停止时（关闭状态，`status: 'off'`）以及状态、同步标志或人员变化时触发，对宿主自有和查看器自有的会话一视同仁，并且绝不会重复发送未变化的状态：

| 绑定    | 通知方式                                                 |
| ------- | -------------------------------------------------------- |
| React   | `onCollaborationChange` 属性                             |
| Vue     | `collaboration-change` 事件                              |
| Angular | `collaborationChange` 输出                               |
| Svelte  | `oncollaborationchange` 回调属性                         |
| Vanilla | `onCollaborationChange` 选项和 `getCollaborationState()` |

Vanilla 保留 `onCollaborationStatus` 和 `getCollaborationStatus()`，用于获取原始连接状态。

## 就绪状态由宿主决定 {#readiness-is-the-hosts-decision}

`getSnapshot()` 返回 `{ status, synced }`。`status` 为 `connecting`、`connected`、`disconnected` 或 `error`。`synced` 表示权威文档已可用，查看器可以发布编辑。它与网络状态相互独立：

- 在加载或填充共享文档期间保持 `synced: false`。不会有任何超时代替宿主启用写入。
- 初始同步完成后设置 `synced: true`。房间中已有的幻灯片会先被采用，之后才可能发布任何本地引导演示文稿。
- 如果编辑可以在宿主的 Yjs provider 中排队，则在离线期间保持为 true。
- 设为 false 会使编辑器变为只读，并在新一轮同步期间暂停持久化回写。采用权威房间状态后，编辑会恢复。

已接受的内联文本和手势预览会同步写入借用的文档，因此之后的就绪状态变化不会丢弃已排队的最后一次按键。宿主 provider 仍可对网络流量进行批处理。就绪状态被撤销时，进行中的文本编辑会关闭；恢复时会采用权威房间状态，而不是重放过期的本地草稿。

对于普通房间，对被允许为空房间写入初始内容的参与者使用 `sessionIntent: 'create'`，对启动时的演示文稿不得写入初始内容的参与者使用 `'join'`。使用基础 PPTX 的房间始终由宿主准备初始内容，不受 `sessionIntent` 影响。“文件 > 打开”用于替换文档，不用于加载协作所需的基础文件。请按[上文](#keeping-original-pictures-in-the-pptx)所述由宿主加载。房间的创建需由宿主协调；这不是服务器端授权，也不是选举协议。

## 所有权与持久化 {#ownership-and-persistence}

查看器绝不会创建第二个 provider、断开宿主的 provider，或销毁所提供的文档或 awareness。卸载时，它会移除自己的监听器，并仅恢复它仍然拥有的 presence 字段。无关的 awareness 字段和宿主之后的写入都会保留。每个 awareness 实例请只使用一个活动的幻灯片 presence 写入者。

宿主可以直接持久化 Yjs 更新。或者，指定一名参与者使用 `role: 'owner'` 和 `onWriteBack(bytes)` 来接收经防抖的 PPTX 快照，其源 PPTX 和保存选项与编辑器相同。如果会话离开或宿主撤销就绪状态，待处理和进行中的快照都会被取消。写入者的选举仍由宿主负责。可以从 `onWriteBack` 返回一个 promise 来确认已存储：查看器会在 `collaborationState.writeBack` 中报告 `saving`、`saved` 或 `failed`（仅限 owner），它会串行化写入（同一时间只有一个在进行，之后的更改合并为一次后续写入），并按 `writeBackRetry`（`{ attempts, baseDelayMs?, maxDelayMs? }`）的设定重试被拒绝的写入；直接返回则视为立即确认。待处理的回写会在 `pagehide` 以及页面变为隐藏时刷新。页面卸载时浏览器不会等待异步工作，因此需要网络往返的写入在关闭时仍可能丢失。如果宿主的 `write` 必须在关闭后继续完成，应使用 `navigator.sendBeacon(url, bytes)` 或 `fetch(url, { method: 'PUT', body: bytes, keepalive: true })` 发送字节，浏览器会在页面消失后完成发送（keepalive 请求体上限约为 64 KiB，因此大型文档仍可能无法送达）。
处于活动状态且 `role: 'viewer'` 的会话会使编辑器变为只读并阻止发布，对内置和宿主自有协作均是如此。服务器必须独立地强制执行访问控制。

## 集成边界 {#integration-boundaries}

查看器管理 `pptx:slides`、`pptx:assets`、`pptx:media` 及其嵌套的 Yjs 类型。房间通过 `pptx:media` 传递嵌入的图片和媒体，每个房间最多 16 MiB，点对点房间最多 128 KiB。请为所有参与者提供同一源 PPTX，以便共用母版、版式和主题。应用数据可使用独立的 Yjs 键。请勿在宿主端独立合并完整的幻灯片快照。

会话期间插入的文件，以及从另一个演示文稿粘贴的元素所带来的内容（例如图表的工作簿），都计入同一预算。放不下的文件只保留在添加者一方：该处的幻灯片带有 `COLLABORATION_MEDIA_UNSENT` 警告，其他参与者看到的是 `COLLABORATION_MEDIA_WITHHELD`，查看器会给出提示。从另一个演示文稿粘贴时，放不下的部分对所有人都会省略，并在提示中列出。使用 `storeMedia` 时，只有房间本身保存的内容才计入预算：保存在您存储中的文件只是一个引用，不占预算；而粘贴元素自带的部件留在房间中，绝不会交给 `storeMedia`。粘贴表格的自定义样式不属于房间内容：只有执行粘贴的人拥有它，并且会有提示说明。

请使用有代表性的演示文稿检查宿主的消息和持久化限制，包括初始文档更新以及编辑后的 `Y.encodeStateAsUpdate(doc)`。压缩后的 PPTX 文件大小并不等于其 Yjs 快照大小：共享 schema 还携带解析后的 XML、形状/组元数据和资源载荷。仅将图片移出文档可能并不足够。此会话 API 不会增加传输分块，也不会改变宿主的限制。

它不会增加评论后端集成、新的仅本地撤销实现，也不会同步每一个演示文稿级字段。在将这些工作流暴露到协作产品中之前，请单独验证。在原生 PowerPoint 中重新打开同样是与两个浏览器对等端收敛不同的另一项保真度检查。

### 同一房间中的不同版本 {#mixed-versions}

在有人跨演示文稿粘贴之前，请先更新所有参与者。从另一个演示文稿粘贴的图片、图表、SmartArt、音视频剪辑或嵌入对象会把自己的部件带入房间。3.0.0 版本不认识这些部件：只要幻灯片上有这样的元素，仍在使用该版本的参与者就无法保存。删除该元素或更新到新版本后即可恢复保存。对于通过 `onWriteBack` 存储演示文稿的 owner 也是如此，因此请先更新该客户端。

### 宿主存储中的媒体 {#host-stored-media}

已有文件存储的宿主可以让新的图片和媒体不进入房间。请在查看器写入房间之前配置房间的文档：

```ts
import { configureCollaborationMedia } from 'ooxml-core/pptx/editor/render/collaboration-sync';

configureCollaborationMedia(doc, {
	// 当前页面每共享一个新文件调用一次。返回要保留的引用，
	// 或返回 undefined，像以前一样把字节放入房间。
	storeMedia: async ({ bytes, type }) => (await uploadFile(bytes, type)).id,
	// 每个显示该文件的参与者都会调用。任何参与者都可以在房间中写入任意引用：
	// 请检查该文件是为此房间或演示文稿存储的，并且当前用户有权读取。
	loadMedia: async (reference) =>
		new Uint8Array(await (await downloadFile(reference)).arrayBuffer()),
	// 可选：使用 data: URL 而不是 blob: URL 显示房间媒体。
	preferDataUrls: true,
});
```

此后，房间为每个新文件保存 `{ t: <MIME 类型>, r: <引用>, n: <大小> }` 而不是其字节，引用不计入房间的媒体预算。设置 `storeMedia` 后，从 `data:` URL 插入的图片也会作为媒体令牌共享，而不是以 base64 文本形式留在幻灯片上。房间中已以文本形式保存的 `data:` URL 保持不变。

参与者在其 `loadMedia` 返回字节后绘制该文件；在此之前，幻灯片保留令牌且不绘制任何内容。同一时间只读取少量文件，因此 `loadMedia` 应始终完成或拒绝。读取失败或参与者没有 `loadMedia` 时，幻灯片会带有 `COLLABORATION_MEDIA_UNREADABLE` 警告，查看器会提示无法读取该文件。配置新的 `loadMedia` 函数即可重试这些文件。使用旧版本的参与者会将其报告为未共享（`COLLABORATION_MEDIA_WITHHELD`）。请为所有参与者提供相同的 `loadMedia`。

::: warning 请检查引用的归属
仅检查“当前用户有权读取该文件”是不够的。参与者可以把其他用户私有文件的引用写入房间，而有权读取该文件的用户的查看器会在那里显示它。查看器绝不会把从 `loadMedia` 得到的字节放回房间或交给 `storeMedia`，但只有您的检查才能阻止其他演示文稿的文件进入此演示文稿。
:::

如果 `storeMedia` 拒绝或未返回引用，字节会像以前一样放入房间。在它运行期间，幻灯片已经保存了该文件的令牌：如果页面在 `storeMedia` 完成之前关闭，任何参与者都无法显示该文件。关闭查看器之前，请等待正在进行的上传完成。

如果集成可以在写入之前准备编辑，请将 `storage: 'host-only'` 与 `storeMedia`、`loadMedia` 一起设置。在调用 `writeSlidesToYDoc` 或 `reconcileSlidesInYDoc` 前，等待 `prepareSlidesForHostMedia(candidateSlides, doc, signal)`。此步骤上传新媒体，但不会修改共享文档。等待结束后，请先检查编辑是否仍然有效，再同步写入同一批候选幻灯片。新媒体引用会与幻灯片一起提交。未准备的写入会被拒绝，旧幻灯片保持不变。上传失败时不会回退到内联存储。只有在文件已持久保存且其他有权的参与者能够读取后，`storeMedia` 才应返回引用。

失败或取消的编辑不应进入房间。重试时请重新准备编辑，不要用旧候选内容覆盖期间收到的协作编辑。取消会阻止发布，但不会停止宿主已经开始的上传。此选项不会迁移房间中已有的内联媒体，这些媒体仍可读取。

如果内置查看器使用由宿主提供的会话，请设置 `collaboration.hostMedia`，而无需自行准备每条编辑命令：

```ts
const collaboration = {
	...roomConfig,
	externalSession,
	hostMedia: { storeMedia, loadMedia, onWriteError: showSaveError },
};
```

查看器会为插入、粘贴和替换的新媒体执行相同的准备步骤。如果存储失败，房间会保留上一次接受的幻灯片，并通过 `onWriteError` 报告错误。该编辑仍显示在屏幕上，下一次本地编辑会重新尝试发布。如果房间在此期间发生变化，该编辑会合并到更改后的幻灯片中，并使用已完成的上传发布；如果上传失败，则会在几秒后重试。关闭会话或会话不再就绪时，待处理的发布会取消。查看器离开时会释放自己的回调，不会清除宿主在核心库中单独设置的媒体策略。

可以同时使用 `packageBackedMedia` 和 `hostMedia`，将原有媒体保留在已附加的 PPTX 中，并由宿主存储新增或替换的媒体。查看器不会重新上传演示文稿中已有的媒体。保存时请保持匹配的基础 PPTX 已附加。

内容策略要求使用 data URL 时，仍可设置 `hostMedia.preferDataUrls`。富文本和嵌套幻灯片数据（例如表格单元格和组合对象）中由媒体令牌生成的显示 URL 仅适用于当前房间，即使其字节与内联媒体或其他令牌相同。在同一房间内编辑或复制时，请保持这些 URL 不变。拆分文本片段或重新排列嵌套内容不会改变媒体来源。如需独立可用的嵌入数据，请使用导出快照。

保存 PowerPoint 文件时，查看器会使用媒体已加载的共享幻灯片快照。如果本地媒体编辑尚未发布或发布失败，或引用的文件无法读取，保存会被拒绝。重用幻灯片和粘贴幻灯片包也要求目标演示文稿的媒体已就绪。这两项操作会保留目标演示文稿中现有的媒体引用，只为导入的幻灯片准备媒体。如果读取尚未完成或上传失败，操作将被拒绝，不会更改当前打开的演示文稿或房间。读取完成或存储服务恢复后可以重试。所有参与者的 `loadMedia` 都必须检查引用是否属于当前房间，以及参与者是否有权读取该引用。

房间共享幻灯片，但不共享演示文稿的表格样式和嵌入字体。带有这些内容的幻灯片，只在插入者的副本中保留它们，查看器会给出提示说明。

提交待处理的本地编辑后，宿主可用 `readSlidesForExport(doc)` 读取当前房间进行导出。无论显示使用哪种 URL，共享媒体都会以嵌入数据的形式交给 PPTX 写入器。如果媒体尚未解析，该函数会报错，而不是保存包含空白图片的文件。如果宿主仍在读取媒体，请在媒体观察回调通知资源到达后重试。

## 试用演示 {#trying-the-demos}

启动演示中继（`bun run collab`）和一个框架演示，然后打开：

```text
/?externalSession=1&room=example&sample=1&server=ws://localhost:1234
```

第二位参与者使用相同的房间，但不带 `sample=1`。宿主栏提供就绪状态和编辑器挂载控件，同时保留文档和 provider。演示会禁用 BroadcastChannel，因此同步走 WebSocket 中继。

添加 `&headless=1` 即可在五个演示中的任意一个里试用自定义界面。这些示例使用绑定的公共构建块，而不会挂载隐藏的完整查看器。其宿主自有的“保存”按钮调用公共序列化路径；缩放选择器可让你在不同缩放比例下检查远程光标和选区轮廓。

各自的组合方式请参阅 [React 钩子](/zh/react/hooks)、[Vue 协作](/zh/vue/collaboration)、[Angular 协作](/zh/angular/collaboration)、[Svelte 协作](/zh/svelte/collaboration)和 [Vanilla 自定义外壳](/zh/vanilla/api#custom-shell-collaboration)。

关于围绕此选项构建的完整应用（账户、经权限检查的中继、实时访问变更、所有者版本和受控的 AI 路由），请参阅[在你的应用内审阅](/zh/guide/review-workflow)。
