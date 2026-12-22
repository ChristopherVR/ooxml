import { compareLabels } from './compare';
import { jaEquations } from './equations';
import { jaArrange } from './arrange';
import { viewsStrings } from './document-views';
import { jaDesign } from './design';
import { tableTabBase } from './table-tab-base';
import { jaStyleDialog } from './style-dialog';
import { jaSplitCells } from './split-cells';
import { jaCellsDialog } from './cells-dialog';
import { jaOptions } from './options';
import { jaColumns } from './columns';
import { jaMultilevelList } from './multilevel-list';
import { jaFontAdvanced } from './font-advanced';
import { jaLigatures } from './ligatures';
import { jaNavigation } from './navigation';
import { jaLineNumbers } from './line-numbers';
import { jaDropCap } from './drop-cap';
import { jaFindStories } from './find-stories';
import { jaPasteOptions } from './paste-options';
import { aspectRatioLabels } from './picture';
import { jaPicture } from './picture-translations';
import { jaPictureWatermark } from './picture-watermark';
import { jaConvertNotes } from './convert-notes';
import { jaDocumentInspector } from './document-inspector';
import { jaObjects } from './objects';
import { jaShapes } from '../../ribbon/shape-names';
import { jaSmartArt } from './smartart-translations';
import { jaCharts } from './charts';
import { jaChartGalleries } from './chart-galleries';
import type { BaseLocaleStrings } from './en';
import { jaApp } from './ja-app';
import { jaTableProperties } from './table-properties';
import { jaRibbon } from './ja-ribbon';
import { jaRibbonNames } from './ribbon-names';

export const ja: BaseLocaleStrings = {
	...jaEquations,
	...jaArrange,
	...viewsStrings['ja'],
	...tableTabBase['ja'],
	...jaDesign,
	...jaStyleDialog,
	...jaOptions,
	...jaRibbon,
	...jaRibbonNames,
	...jaApp,
	...jaTableProperties,
	...jaLineNumbers,
	...compareLabels(4),
	...jaDropCap,
	...jaFindStories,
	...jaPasteOptions,
	...jaPicture,
	...aspectRatioLabels,
	...jaPictureWatermark,
	...jaConvertNotes,
	...jaDocumentInspector,
	...jaNavigation,
	...jaColumns,
	...jaSplitCells,
	...jaCellsDialog,
	...jaMultilevelList,
	...jaFontAdvanced,
	...jaLigatures,
	...jaObjects,
	...jaShapes,
	...jaSmartArt,
	...jaCharts,
	...jaChartGalleries,
};
