# 协作

多人可以同时编辑同一个工作簿。编辑器通过 `ooxml-core/xlsx/collab` 将工作簿映射为 Yjs 文档，并通过共享的 `ooxml-core/collab` 会话加入房间（Word 和 Visio 编辑器使用的是同一会话和同一批提供方）。每次编辑都会即时发送，对不同单元格的并发编辑会合并，每个人都能看到其他人所在的位置。

## 开始共享

在编辑器中：功能区选项卡行右端的“共享”按钮（或**文件 > 共享 > 与人共享**）会打开每个 Office 编辑器都使用的“共享”对话框：开始一个会话（会话名称、你的名称和可选的服务器），或通过邀请链接或会话名称加入会话，然后复制邀请链接、查看会话中有哪些人并停止共享。另一个已打开工作簿、并开始或加入同一会话的窗口或标签页会加入该会话。没有服务器时，任何内容都不会离开浏览器：会话通过 `BroadcastChannel` 运行。“共享”按钮会先作为 `share` `file-command` 发出，因此拥有自己共享方式的宿主可以取消它。

在代码中，设置 `collaboration` 属性（在每种绑定中也可作为 prop）：

```ts
editor.newWorkbook(); // a window joining an existing room still needs a workbook open
editor.collaboration = {
	roomId: 'budget-2026',
	serverUrl: 'wss://collab.example.com/rooms', // y-websocket compatible; omit for same-browser only
	user: { name: 'Ada', color: '#2563eb' },
};
editor.addEventListener('collaboration-change', (event) => console.log(event.detail));
```

| 选项        | 说明                                                                                                                               |
| ----------- | ---------------------------------------------------------------------------------------------------------------------------------- |
| `roomId`    | 1 到 128 个字母、数字、连字符或下划线。                                                                                            |
| `serverUrl` | 与 y-websocket 兼容的服务器的基础 URL；房间 ID 会追加在其后。                                                                      |
| `authToken` | 作为 `token` 查询参数发送至 `serverUrl`，并在 WebRTC 上用作房间密码。                                                              |
| `provider`  | 你自己的提供方工厂（任何传输方式，或通过 `ooxml-core/collab` 中的 `adaptYjsProvider` 包装的现有 Yjs 提供方）。优先于 `serverUrl`。 |
| `webrtc`    | 通过宿主的 `y-webrtc` 实现点对点同步，使用 `ooxml-core/collab` 中的 `webrtcProvider` 构建。                                        |
| `session`   | 使用 `sanitizePayload: sanitizeXlsxPresence` 创建的现有 `CollabSession`。编辑器绝不会销毁传入的会话。                              |
| `user`      | `name`（默认为 `authorName`）、`color`（默认为调色板中的颜色）、`role`（`viewer` 会使编辑器变为只读）。                            |

设置了 `collaboration` 期间，之后打开的工作簿会加入同一房间；如果房间中已有工作簿，则房间的内容会替换刚打开的工作簿。将其设置为 `null` 即离开房间。对应的命令式方法有 `startCollaboration(options)`（加入后才 resolve）、`stopCollaboration()`、`reconnectCollaboration()`、`collaborationState` 和 `share()`（打开“共享”对话框）。每种绑定都会转发 `collaboration`，报告 `collaboration-change`（`onCollaborationChange`，Vue 中为 `collaboration-change`，Angular 中为 `collaborationChange`，Svelte 中为 `oncollaborationchange`），并在其句柄上公开 `share()`；卸载编辑器会离开房间。

## 共享的内容

- 单元格值、公式（连同其缓存值）、数字格式和单元格格式。
- 工作表：添加、重命名、移动、删除、隐藏和标签颜色。
- 行高、列宽、隐藏的行和列、合并单元格以及已定义名称。
- 筛选及其条件、已保存的排序、冻结窗格、拆分的大小和视图选项（网格线、标题、零值、从右到左、公式）、页面设置、打印选项和工作表保护，每项设置单独共享；文档属性和工作簿结构保护。
- 批注和回复、超链接、条件格式、数据验证、表格、图表、墨迹、数据透视表和图片（浮动图片和单元格中的图片），每个项目单独共享。
- 形状、文本框、艺术字、线条和连接符，以及由它们与其中的图片和图表组成的组合；还有所有绘图对象相互叠放的次序。形状的位置和其内容分别合并，因此一个人可以移动文本框，而另一个人同时在其中输入。
- 表单控件：一个人按下的复选框、选项按钮、列表、微调框或滚动条会对所有人生效，并连同其链接单元格一起更改。
- SmartArt，包括其文本、布局、颜色和样式。
- 主题（颜色、字体和效果）、命名单元格样式、手动或自动计算以及迭代，分级显示的摘要位置、工作表的背景图片、页眉和页脚中的图片，以及自定义视图。
- 每个人的选区，在其他人的网格中以带有对应颜色和姓名的轮廓绘制；会话中的人员以头像显示在标题栏中。

在工作簿处于共享状态时，撤销（Ctrl+Z、功能区和快速访问工具栏）只撤销你自己的编辑；协作者的工作绝不会被还原。连接中断时，编辑器会给出提示并保留你的编辑；连接恢复后这些编辑会被发送，并由第二条通知确认已重新连接。

即使只显示为图标，嵌入的 XLSX、DOCX、PPTX 和 VSDX 文件也会完整共享。如果一人移动对象，另一人同时编辑内容，两项更改都会保留。每个文件最大为 16 MB，PNG、JPEG 或 GIF 预览图最大为 4 MB。每个编辑器在每张工作表上最多读取 512 个文件，总计不超过 32 MB。编辑或删除后，旧版本可能仍会保留在协作室中。

## 不共享的内容

两个人同时更改同一项目或同一设置时，最后的更改生效，在每个窗口中都相同。缩放、普通视图和页面布局视图、滚动位置和选区由每个人各自保留。ActiveX 控件、不受支持的嵌入对象、布局不是 Office 自带布局的 SmartArt，以及超过 4 MB 或格式不是 PNG、JPEG 或 GIF 的图片，保留在各自的窗口中，并从那里保存（共享期间插入此类图片或不受支持的对象时，会提示其仅保存在此设备上）。形状或按钮的宏、形状的超链接、连接符所附着的对象，以及 SmartArt 中单个文本的格式永远不会被发送：它们保留在包含它们的文件中。工作簿中有人使用较旧版本时，无法组合或取消组合图表和图片。行和列的插入与删除以它们所移动的单元格的形式传递，因此对已移动单元格的并发编辑会落在其旧地址。协作者输入的公式如果使用了同时被重命名的工作表名称，则保留旧名称。冲突规则列在 `ooxml` 仓库中（`docs/shared/collab.md`）。

## 宿主负责的内容

编辑器不附带服务器。你的应用负责传输层（服务器 URL 或提供方）、身份验证和授权（客户端中的角色仅供参考）、房间持久化，以及何时、从哪个窗口保存工作簿：编辑器不会协调同时发生的保存。这不是 Excel 的共同创作，也不声称与其对等。
