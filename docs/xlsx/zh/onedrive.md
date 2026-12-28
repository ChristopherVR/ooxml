# OneDrive 集成

如需分步设置（Microsoft Entra 注册、登录和完整示例），请先阅读
[OneDrive 快速入门](https://github.com/ChristopherVR/ooxml/blob/main/docs/suite/onedrive-quickstart.md)。

## 文件 > 打开 > OneDrive {#file-open-onedrive}

将提供方作为 `fileProviders` 传入，“文件 > 打开”就会在“此设备”旁边显示一个 OneDrive 位置：

```ts
import { createOneDriveFileProvider } from 'ooxml-core/embedding/onedrive';
import { mergeWorkbookSnapshots } from 'ooxml-core/xlsx/collab';

editor.fileProviders = [
	createOneDriveFileProvider({
		getAccessToken, // your sign-in owns the token
		signIn,
		canWrite: async (file) => file.driveId === (await myDriveId()),
		mergers: {
			xlsx: ({ base, local, remote, choices }) =>
				mergeWorkbookSnapshots(base.bytes, local, remote.bytes, { choices }),
		},
	}),
];
```

该位置会列出最近的文件和“我的文件”，支持搜索，并可打开共享链接。所选工作簿的加载方式与其他工作簿相同，通过“保存”会保存回同一项目（“另存为”则保存为副本）；只有在上传成功完成后才会被标记为已保存，上传失败则保持未保存状态。`canWrite` 拒绝的文件（其他驱动器或共享文件）会以只读方式打开。`fileProviders` 是每个框架绑定的属性（React、Vue、Solid、Svelte、Angular 和原生 JavaScript 中均为 `fileProviders`）。演示应用（`demos/xlsx`）默认传入演示用的 OneDrive 提供方；可通过 `demos/xlsx/demo-vanilla/.env.local` 中的 `VITE_ONEDRIVE_CLIENT_ID` 进行配置，或在其登录对话框中粘贴 Graph Explorer 令牌。下面较底层的 `storage` 配置适用于自行构建打开界面的宿主。

同一存储契约也支持自定义提供方。有关 `createStorageSession`、按格式的合并覆盖以及套件引导设置，请参见
[与提供方无关的存储和合并配置](https://github.com/ChristopherVR/ooxml/blob/main/docs/suite/storage-integrations.md)。
所有 Excel 框架软件包都可以使用这些扩展点。

Excel 使用共享的 `ooxml-core/embedding/onedrive` 连接。请在宿主中解析共享链接，验证项目特定的权限，并将下载的 XLSX 字节交给现有编辑器：

```ts
// opened and session come from createOneDriveClient / createOneDriveSession.
editor.storage = session.storage;
editor.readOnly = opened.file.access !== 'write';
await editor.load(opened.bytes, opened.file.name);
```

元素和框架句柄提供 `saveBytes('xlsx')`、`load(bytes, fileName?)` 和 `markClean()`。宿主自定义保存时调用 `session.save(await editor.saveBytes('xlsx'))`；只有在持久化成功且之后没有更新的编辑时，才能标记为已保存。请使用常规的编辑器保存路径来提交活动单元格的编辑。CSV 是单独的导出格式，绝不能替换已连接的 XLSX 项目。
除非宿主阻止了可取消的 `file-command` 事件，否则原生的“保存”会委托给 `storage`。

同一套 `storage` 和 `readOnly` 契约同样适用于 `@christophervr/xlsx-react-viewer`、
`xlsx-vue-viewer`、`xlsx-angular-viewer`、`xlsx-svelte-viewer`、`xlsx-solid-viewer` 和
`xlsx-vanilla-viewer`，以及普通的 `ooxml-ui/xlsx` 元素。`@christophervr/xlsx-core` 是模型门面，而非身份验证服务。

有关身份验证、共享以及同时保留本地和远程版本的恢复方法，请参见
[Office OneDrive 软件包参考](https://github.com/ChristopherVR/ooxml/blob/main/docs/suite/onedrive-integration.md#excel-xlsx)。
[测试指南](https://github.com/ChristopherVR/ooxml/blob/main/docs/suite/onedrive-integration.md#testing)说明了无需凭据的测试夹具和真实账户验收测试；本项目不提供任何模拟界面或服务。

将 `ooxml-core/xlsx/collab` 中的 `mergeWorkbookSnapshots` 注册为会话的 `merge` 回调，即可在保存时合并受支持的独立工作簿编辑。套件会自动启用它；如果编辑发生重叠，它会询问在该处保留哪个版本。这并不会将工作簿协作会话连接到 Microsoft Excel 的共同创作，也不会刷新外部数据，或更改[功能限制](/zh/features)。

## 账户 > 已连接的服务 {#account-connected-services}

同一个 `fileProviders` 还会在文件视图的**账户**页面中填充“已连接的服务”列表（共享的 `<office-ui-connected-services>`）：每个提供方对应一行，显示已登录的账户以及“连接”或“断开连接”按钮，分别调用提供方自身的 `signIn` 和 `signOut`。未提供 `signOut` 的提供方会显示由宿主管理其会话。该列表会跟随提供方的 `subscribe`，因此在“文件 > 打开”中登录也会更新它，其文字来自各语言的 Excel 词典。没有 `fileProviders` 时则不会有账户页面。

## 从自己的界面打开云端文件 {#open-a-cloud-file-from-your-own-ui}

只有打开文档之后，才能访问“文件 > 打开”。若要从起始页或自己的选择器打开文件，请从任意 `CloudFileProvider` 获取 `CloudOpenedFile`（共享的 `<office-ui-cloud-files>` 浏览器会在 `office-cloud-file-open` 中发出它），然后在 `<xlsx-editor>` 上将其传给 `editor.openCloudFile(file)`（每个绑定的句柄也都提供此方法）。它的运行路径与“文件 > 打开 > OneDrive”相同：使用文件名；当 `canEdit` 为 false 时以只读方式打开；在另一份文档加载之前，“保存”会路由到该文件自身的存储。

## 实时更改

开启 `live` 后，打开的工作簿会显示其他人保存到文件中的内容，并自动保存你的编辑：参见[实时更改](https://github.com/ChristopherVR/ooxml/blob/main/docs/suite/onedrive-integration.md#live-changes)。

- 从本设备选择或拖入的工作簿不会被跟踪，也不会自动保存。只有你自己将其保存到存储中之后才会。
- 已签名的工作簿不会自动保存，因为那会移除签名。在你保存之前，它会一直显示为未保存的更改。
- 当有人在看起来相同的行或列（例如空行）之间插入或删除行和列时，无法判断哪些行发生了移动。涉及它们的撤消步骤以及之前的步骤会被丢弃。单元格本身是正确的。
- 这些行的选区也没有自己的标识：选区之后可能停在该行原来位置的旁边。

## 当其他人更改了文件时 {#save-conflicts}

保存时，编辑器会读取较新的版本，并使用 Excel 自带的合并器合并双方的更改；对于从某个位置打开的文件或 `session.storage`，无需注册合并器。随后编辑器会显示合并后的文件（撤消历史记录重新开始）并给出提示。如果两个版本更改了同一处，则暂不保存任何内容，而是在对话框中询问：**逐项选择更改**、**保存副本**、**放弃我的更改并打开最新版本**（会先下载你的版本）、下载完整版本，或**继续编辑**（文件保持未保存状态）。

传入自己的 `mergers` 或 `merge` 可替换合并器（请将 `choices` 传给它，否则选择无法生效）；`merge: false` 则始终询问。请参阅[冲突对话框](https://github.com/ChristopherVR/ooxml/blob/main/docs/suite/onedrive-integration.md#the-conflict-dialog)。
