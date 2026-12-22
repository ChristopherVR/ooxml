import { compareLabels } from './compare';
import { koEquations } from './equations';
import { koArrange } from './arrange';
import { viewsStrings } from './document-views';
import { koDesign } from './design';
import { tableTabBase } from './table-tab-base';
import { koStyleDialog } from './style-dialog';
import { koSplitCells } from './split-cells';
import { koCellsDialog } from './cells-dialog';
import { koOptions } from './options';
import { koColumns } from './columns';
import { koMultilevelList } from './multilevel-list';
import { koFontAdvanced } from './font-advanced';
import { koLigatures } from './ligatures';
import { koNavigation } from './navigation';
import { koLineNumbers } from './line-numbers';
import { koDropCap } from './drop-cap';
import { koFindStories } from './find-stories';
import { koPasteOptions } from './paste-options';
import { aspectRatioLabels } from './picture';
import { koPicture } from './picture-translations';
import { koPictureWatermark } from './picture-watermark';
import { koConvertNotes } from './convert-notes';
import { koDocumentInspector } from './document-inspector';
import { koObjects } from './objects';
import { koShapes } from '../../ribbon/shape-names';
import { koSmartArt } from './smartart-translations';
import { koCharts } from './charts';
import { koChartGalleries } from './chart-galleries';
import type { BaseLocaleStrings } from './en';
import { koApp } from './ko-app';
import { koTableProperties } from './table-properties';
import { koRibbon } from './ko-ribbon';
import { koRibbonNames } from './ribbon-names';

export const ko: BaseLocaleStrings = {
	...koEquations,
	...koArrange,
	...viewsStrings['ko'],
	...tableTabBase['ko'],
	...koDesign,
	...koStyleDialog,
	...koOptions,
	...koRibbon,
	...koRibbonNames,
	...koApp,
	...koTableProperties,
	...koLineNumbers,
	...compareLabels(5),
	...koDropCap,
	...koFindStories,
	...koPasteOptions,
	...koPicture,
	...aspectRatioLabels,
	...koPictureWatermark,
	...koConvertNotes,
	...koDocumentInspector,
	...koNavigation,
	...koColumns,
	...koSplitCells,
	...koCellsDialog,
	...koMultilevelList,
	...koFontAdvanced,
	...koLigatures,
	...koObjects,
	...koShapes,
	...koSmartArt,
	...koCharts,
	...koChartGalleries,
};
