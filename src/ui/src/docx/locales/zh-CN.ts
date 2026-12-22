import { compareLabels } from './compare';
import { zhEquations } from './equations';
import { zhArrange } from './arrange';
import { viewsStrings } from './document-views';
import { zhDesign } from './design';
import { tableTabBase } from './table-tab-base';
import { zhCNStyleDialog } from './style-dialog';
import { zhSplitCells } from './split-cells';
import { zhCellsDialog } from './cells-dialog';
import { zhOptions } from './options';
import { zhColumns } from './columns';
import { zhMultilevelList } from './multilevel-list';
import { zhFontAdvanced } from './font-advanced';
import { zhLigatures } from './ligatures';
import { zhNavigation } from './navigation';
import { zhLineNumbers } from './line-numbers';
import { zhDropCap } from './drop-cap';
import { zhFindStories } from './find-stories';
import { zhPasteOptions } from './paste-options';
import { aspectRatioLabels } from './picture';
import { zhPicture } from './picture-translations';
import { zhPictureWatermark } from './picture-watermark';
import { zhConvertNotes } from './convert-notes';
import { zhDocumentInspector } from './document-inspector';
import { zhObjects } from './objects';
import { zhShapes } from '../../ribbon/shape-names';
import { zhSmartArt } from './smartart-translations';
import { zhCharts } from './charts';
import { zhChartGalleries } from './chart-galleries';
import type { BaseLocaleStrings } from './en';
import { zhCNApp } from './zh-CN-app';
import { zhTableProperties } from './table-properties';
import { zhCNRibbon } from './zh-CN-ribbon';
import { zhCNRibbonNames } from './ribbon-names';

export const zhCN: BaseLocaleStrings = {
	...zhEquations,
	...zhArrange,
	...viewsStrings['zh-CN'],
	...tableTabBase['zh-CN'],
	...zhDesign,
	...zhCNStyleDialog,
	...zhOptions,
	...zhCNRibbon,
	...zhCNRibbonNames,
	...zhCNApp,
	...zhTableProperties,
	...zhLineNumbers,
	...compareLabels(3),
	...zhDropCap,
	...zhFindStories,
	...zhPasteOptions,
	...zhPicture,
	...aspectRatioLabels,
	...zhPictureWatermark,
	...zhConvertNotes,
	...zhDocumentInspector,
	...zhNavigation,
	...zhColumns,
	...zhSplitCells,
	...zhCellsDialog,
	...zhMultilevelList,
	...zhFontAdvanced,
	...zhLigatures,
	...zhObjects,
	...zhShapes,
	...zhSmartArt,
	...zhCharts,
	...zhChartGalleries,
};
