# 宿主自有存储

如果需要基于现有文件的 Microsoft Graph 提供程序，并附带无需应用注册的演示，请参阅 [OneDrive 集成](/zh/guide/onedrive)和 [OneDrive 测试](/zh/guide/onedrive-testing)。

每个绑定都接受一个 `storage` 属性（Angular 为输入属性，Vanilla 为选项），它把查看器的文件读写交给宿主处理。它是 `ooxml-core/embedding` 中的 `DocumentStorage` 合约，与 Word、Excel 和 Visio 编辑器接受的合约相同，并通过 `ooxml-ui/pptx` 以类型形式重新导出。

```ts
import type { DocumentStorage } from 'ooxml-ui/pptx';

const storage: DocumentStorage = {
	// Required: File > Save and Save As.
	async save(bytes, { fileName, mimeType, reason }) {
		await uploadToMyServer(fileName, bytes, mimeType);
		// Optional: report the name the document now has.
		return { fileName };
	},
	// Optional, all three together: AutoRecover copies.
	readRecovery: (id) => myRecovery.get(id),
	writeRecovery: (entry) => myRecovery.put(entry),
	clearRecovery: (id) => myRecovery.delete(id),
	// Optional: lets Version History list the kept copies.
	listRecovery: () => myRecovery.list(),
};
```

## 保存与另存为 {#save-and-save-as}

如果没有提供 `storage`，查看器会下载保存后的文件。提供了 `storage` 后，保存以及每种另存为格式（`.pptx`、`.ppsx`、`.pptm`、`.ppt`）都会改为调用 `storage.save(bytes, meta)`：

- `meta.fileName` 由源文件的主文件名加上所写格式的扩展名组成（`savedPresentationFileName`），因此 `report.ppt` 会保存为 `report.pptx`。
- `meta.mimeType` 与格式对应（`.ppt` 使用 OLE2 类型，`.ppsx` 和 `.pptm` 各有自己的类型）。
- `meta.reason` 表示所执行的命令：文件 > 保存（标题栏、后台视图中的“保存”项、移动端工具栏以及 Vanilla/Svelte 的 `downloadPptx()`）为 `'save'`，所有另存为条目（包括另存为 > PowerPoint 演示文稿 (.pptx)）为 `'saveAs'`。

保存失败（宿主的 `save()` 被拒绝，或序列化失败）在五个绑定中的处理方式相同：绑定的 `error` 事件（`onError`、`@error`、`(error)`、`onerror`）会收到 `Save failed: <reason>`，用户会在查看器的通知栈中看到“Save failed”提示，并且保留自动恢复副本（只有保存成功后才会丢弃该副本，选项 > 保存中要求丢弃时除外）。保存方法总是解析（resolve），不会拒绝（reject）。

写出的字节与 `getContent()` 返回的相同，因此受密码保护的演示文稿会以加密形式交给宿主。

## 恢复副本 {#recovery-copies}

恢复自动保存（以 `filePath` 为键的 `autosave` 和 `autosaveIntervalMs` 属性）通常写入库自己的 IndexedDB 数据库。当 `storage` 提供 `readRecovery`、`writeRecovery` 和 `clearRecovery` 时，所有恢复路径都会改用它们：自动保存写入器、加载时显示的恢复提示（及其“丢弃”按钮）、保存成功后的清理、版本历史、文件 > 打开 > 最近使用、账户 > 存储与隐私，以及 `restoreSessionDeck(storage)`。条目 id 为 `filePath` 键，`savedAt` 为毫秒时间戳。如果存储只提供了这三个方法中的部分，则恢复功能会忽略它，仍使用 IndexedDB。

列表功能（最近使用、账户用量和版本历史）需要 `listRecovery`，没有它这些列表为空。选项 > 保存中的清理功能（“删除缓存文件”、“关闭时清除缓存”以及“缓存保留”清扫）只有在宿主提供 `listRecovery` 时才会清除宿主的副本。没有它，查看器不会处理宿主的副本，保留策略由宿主负责。

## 实时更改 {#live-changes}

带有 `live` 的存储会在其他人保存所打开的文件时通知查看器。OneDrive 提供程序通过
`createOneDriveFileProvider({ live: true })` 启用；您自己的存储可以实现 `DocumentStorage.live`。没有它时，本页的其他内容不变。

- 其他人保存的内容以更改的形式出现在幻灯片上：选择、当前幻灯片、缩放和撤消步骤都会保留，撤消不会收回其他人的内容。正在编辑文本框、裁剪图片、拖动、打开菜单或对话框时，不会有任何变化。放映期间，更改会在没有效果或切换运行时出现，观众窗口会跟随演示者；“保持幻灯片更新”（`advanced.slideShowKeepUpdated`，默认打开）关闭后，由“更新幻灯片”按钮显示新版本。
- 在查看器中所做的编辑会自动通过 `storage.save()` 保存，并带有 `meta.isAutomatic: true`。这样的保存不会询问用户。如果您和其他人更改了同一内容，功能区下方的提示栏会说明，用户可通过“文件 > 保存”进行选择。文件被锁定时，编辑保留在查看器中，稍后再保存。
- 只读、已签名或会以其他格式保存（`.ppt`）的演示文稿会显示其他人的更改，但不会自动保存。受密码保护或处于协作会话中的演示文稿没有实时更改。
- 您的 `storage` 保存的是您传入的演示文稿。新建的演示文稿，以及用户通过“文件 > 打开”从设备或“最近”中选择的演示文稿，是另一个演示文稿：在用户自己通过“文件 > 保存”将其存入您的存储之前，它没有实时更改，也不会自动保存。恢复副本同样没有实时更改；“文件 > 保存”会将其另存为单独的副本。
- 请将下一个文件的存储与其内容一起设置。如果在演示文稿打开期间用另一个存储替换当前存储，则在其内容加载完成或“文件 > 保存”将演示文稿保存到其中之前，查看器不会跟踪该存储，也不会自动向其中保存任何内容。重新设置原来的存储会继续其实时更改。
- 标题栏的“自动保存”开关同时控制实时更改和恢复副本。它是用户的一项首选项，默认打开。`autosave: false` 只禁止恢复副本：实时更改仍会运行，开关仍可使用。查看器的 `setLiveEnabled(isEnabled)` 与该开关作用相同。
- 状态每次改变时，实时状态事件（`onLiveStatus`、`@live-status`、`(liveStatus)`、`onlivestatus`）都会收到 `LiveStatus`。每个包都导出该类型。

## 没有 `file-command` 事件 {#no-file-command-event}

Word、Excel 和 Visio 元素会在保存、打开和新建之前触发可取消的 `file-command` 事件。PowerPoint 绑定没有此事件：若要接管保存，请传入 `storage`；若要接管文件 > 打开，请使用 `onOpenFile`（Vue 和 Angular 为 `onOpenFile` 输入属性）。
