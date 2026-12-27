---
title: SVG 导出
description: 使用无需浏览器 DOM 的 SvgExporter 将幻灯片导出为独立 SVG 字符串，作为位图导出的矢量替代方案。
---

# SVG 导出 {#svg-export}

`SvgExporter` 无需浏览器 DOM，即可将解析后的幻灯片渲染为 **SVG XML 字符串**。输出通过字符串拼接构建，不需额外依赖，可在 Node、Bun、Deno、Workers 和服务端流程等 JavaScript 环境中运行。

::: tip 矢量输出
这是无需界面和额外依赖的逐页矢量导出方式。各框架组件的 PNG、PDF、GIF 和视频导出通过 html2canvas 栅格化当前 DOM，需要浏览器；`SvgExporter` 无需浏览器。参见 [React 组件](/zh/react/)。
:::

## 导出整份演示文稿：`exportDeckSvg`

`exportDeckSvg(data, options)` 是异步函数，CLI 和 MCP 工具都使用它。它会带上演示文稿的表格样式、主题字体、字段值和图表绘制器，并返回 `{ svgs, slideIndices, warnings }`。`warnings` 列出已知被省略或简化的内容及其幻灯片编号（从 1 开始）。加载时请传入 `eagerDecodeImages: true`，否则图片显示为占位框。选项与限制见[英文文档](/core/svg-export)。

## API {#api}

`SvgExporter` 包含两个静态方法，对应 `src/core/pptx/converter/SvgExporter.ts`：

```ts
class SvgExporter {
	static exportSlide(
		slide: PptxSlide,
		width: number,
		height: number,
		options?: SvgExportOptions,
	): string;

	static exportAll(data: PptxData, options?: SvgExportOptions): string[];
}
```

- `exportSlide`：将一页渲染为完整 `<svg>` 文档，包含 `xmlns`、`xmlns:xlink`、`viewBox` 和明确的 `width`/`height`。视口使用像素，通常传入 `data.width` / `data.height`。
- `exportAll`：遍历 `data.slides`，按 `slideIndices` 过滤，默认跳过隐藏页，除非设置 `includeHidden`，每个输出页返回一个 SVG 字符串。过滤**只在 exportAll 中生效**，`exportSlide` 始终渲染传入的页。

## `SvgExportOptions` {#svgexportoptions}

| 字段                      | 类型                               | 默认值         | 用途                                                                    |
| ------------------------- | ---------------------------------- | -------------- | ----------------------------------------------------------------------- |
| `includeHidden`           | `boolean`                          | `false`        | 批量导出时包含隐藏页。                                                  |
| `slideIndices`            | `number[]`                         | -              | 从 0 开始的索引，仅对 `exportAll` 有效，省略表示全部。                  |
| `defaultFontFamily`       | `string`                           | `'Arial'`      | 元素未指定字体时的回退字体。                                            |
| `defaultFontSize`         | `number`                           | `18`           | 元素未指定字号时的回退值，单位为 CSS 像素。                             |
| `transparentBackground`   | `boolean`                          | `false`        | 省略幻灯片背景，用于透明的 Zoom 预览。                                  |
| `backgroundPictureTiling` | `boolean`                          | `false`        | 将背景图片平铺块写成独立元素，与 PDF 写入器的预期一致。                 |
| `tileSize`                | `SvgTileSize`                      | `undefined`    | 提供 PDF 写入器中图片的尺寸；只有设置后，平铺的图片和图片填充才会重复。 |
| `hyperlinkColor`          | `string`                           | 主题颜色       | 没有显式颜色覆盖的超链接文本所用的颜色。                                |
| `wrapSmartArtLabels`      | `boolean`                          | `false`        | 当宿主提供演示文稿字体时，在 SmartArt 原有框内重新排列文本。            |
| `physicalTextSize`        | `boolean`                          | `false`        | 应用文本框的内边距和缩小以适应，用于物理尺寸导出。                      |
| `textPaths`               | `boolean`                          | `true`         | 设为 `false` 可禁用艺术字文本路径和变形，供只理解定位文本的使用方使用。 |
| `measureText`             | `SvgTextMeasurer`                  | 已测量的字体表 | 宿主提供的字体度量。无头导出会回退到已测量的字体表。                    |
| `hasSymbolGlyph`          | `(family, character) => boolean`   | -              | 判断输出能否用原生符号字体绘制项目符号。                                |
| `substituteTextWidth`     | `SvgTextWidthOverride`             | -              | 当一段文字使用替代字体绘制时，保留的原始字符宽度。                      |
| `fieldText`               | `(segment) => string`              | -              | 为该幻灯片解析一个已写入的文本字段（例如幻灯片编号）。                  |
| `chartSvg`                | `(element) => string \| undefined` | 默认绘制       | 提供图表自身的 SVG 标记。返回 `undefined` 时使用默认绘制。              |
| `onPlaceholder`           | `(kind) => void`                   | -              | 报告每个绘制回退为占位符的元素。                                        |

## 渲染内容 {#what-gets-rendered}

模型中的每类元素都有对应处理，特殊内容不会导致异常：

| 元素                                             | 渲染方式                                                             |
| ------------------------------------------------ | -------------------------------------------------------------------- |
| `text`、`shape`                                  | 通过预设几何绘制填充、边框，再布局文本段。                           |
| `connector`                                      | 路径和箭头 `<marker>`，在 `<defs>` 中按颜色去重标记。                |
| `image`、`picture`                               | `<image>` 元素，PowerPoint 图片效果转换为 SVG `<filter>`。           |
| `table`                                          | 矩形网格和文本段。                                                   |
| `group`                                          | 在带变换的 `<g>` 中递归渲染子元素。                                  |
| `ink`                                            | 墨迹笔画路径。                                                       |
| `chart`                                          | 完整内联图表，数据不完整时回退到带名称的占位符。                     |
| `smartArt`                                       | SmartArt 形状，必要时回退到占位符。                                  |
| `ole`、`media`、`model3d`、`contentPart`、`zoom` | 预览图片，必要时回退到占位符。                                       |
| `unknown`                                        | 带名称的占位框。                                                     |
| 幻灯片背景                                       | 纯色矩形，或使用 `preserveAspectRatio="xMidYMid slice"` 的背景图片。 |

跳过 `el.hidden` 元素，在外层 `<g>` 上应用不透明度、翻转和旋转。渐变填充目前尽力降级为第一个色标的颜色。

## 导出全部幻灯片 {#export-all-slides}

```ts
import { PptxHandler, SvgExporter } from 'pptx-viewer-core';

const handler = new PptxHandler();
const data = await handler.load(buffer);

const svgs = SvgExporter.exportAll(data, { includeHidden: false });
console.log(`${svgs.length} slides exported`); // string[]
```

## 导出单页 {#export-a-single-slide}

```ts
const svg = SvgExporter.exportSlide(data.slides[0], data.width, data.height, {
	defaultFontFamily: 'Inter',
});
```

## 写入磁盘（Node / Bun） {#write-svg-files-to-disk-node-bun}

::: code-group

```ts [Node fs]
import { readFile, writeFile } from 'node:fs/promises';

import { PptxHandler, SvgExporter } from 'pptx-viewer-core';

const file = await readFile('deck.pptx');
const buffer = file.buffer.slice(file.byteOffset, file.byteOffset + file.byteLength);

const handler = new PptxHandler();
const data = await handler.load(buffer as ArrayBuffer);

const svgs = SvgExporter.exportAll(data);
await Promise.all(svgs.map((svg, i) => writeFile(`slide_${i + 1}.svg`, svg, 'utf8')));
```

```ts [Bun]
import { PptxHandler, SvgExporter } from 'pptx-viewer-core';

const buffer = await Bun.file('deck.pptx').arrayBuffer();

const handler = new PptxHandler();
const data = await handler.load(buffer);

const svgs = SvgExporter.exportAll(data);
await Promise.all(svgs.map((svg, i) => Bun.write(`slide_${i + 1}.svg`, svg)));
```

```ts [From raw bytes (no handler juggling)]
// The CLI command handler wraps load + export in one call:
import { handleExportSvg } from 'pptx-viewer-core/cli';

const { slideCount, svgs } = await handleExportSvg(bytes, {
	includeHidden: true,
	slideIndices: [0, 2],
});
```

:::

::: info 在浏览器中使用
SVG 是字符串，可以插入 DOM（`el.innerHTML = svg`）、包装为 `image/svg+xml` 类型的 `Blob` 下载，或转换为 data URL。`exportDeckSvg` 会嵌入图片，因此输出是自包含的。浏览器中的 `SvgExporter` 会保留 `blob:` 地址，这些地址在页面之外无效。
:::

## 相关内容 {#see-also}

- [CLI](/zh/core/cli) 的 `export-svg` 封装 `exportDeckSvg`，可用 `pptx export-svg deck.pptx ./out` 一次导出文件。
- [几何引擎](/zh/core/geometry)提供形状轮廓所需的预设路径计算。
