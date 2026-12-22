import { compareLabels } from './compare';
import { deEquations } from './equations';
import { deArrange } from './arrange';
import { viewsStrings } from './document-views';
import { deDesign } from './design';
import { tableTabBase } from './table-tab-base';
import { deStyleDialog } from './style-dialog';
import { deSplitCells } from './split-cells';
import { deCellsDialog } from './cells-dialog';
import { deOptions } from './options';
import { deColumns } from './columns';
import { deMultilevelList } from './multilevel-list';
import { deFontAdvanced } from './font-advanced';
import { deLigatures } from './ligatures';
import { deNavigation } from './navigation';
import { deDropCap } from './drop-cap';
import { deFindStories } from './find-stories';
import { dePasteOptions } from './paste-options';
import { aspectRatioLabels } from './picture';
import { dePicture } from './picture-translations';
import { dePictureWatermark } from './picture-watermark';
import { deConvertNotes } from './convert-notes';
import { deDocumentInspector } from './document-inspector';
import { deLineNumbers } from './line-numbers';
import { deObjects } from './objects';
import { deShapes } from '../../ribbon/shape-names';
import { deSmartArt } from './smartart-translations';
import { deCharts } from './charts';
import { deChartGalleries } from './chart-galleries';
import type { BaseLocaleStrings } from './en';
import { deApp } from './de-app';
import { deTableProperties } from './table-properties';
import { deRibbon } from './de-ribbon';
import { deRibbonNames } from './ribbon-names';

export const de: BaseLocaleStrings = {
	...deEquations,
	...deArrange,
	...viewsStrings['de'],
	...tableTabBase['de'],
	...deDesign,
	...deStyleDialog,
	...deOptions,
	...deRibbon,
	...deRibbonNames,
	...deApp,
	...deTableProperties,
	...deLineNumbers,
	...compareLabels(1),
	...deDropCap,
	...deFindStories,
	...dePasteOptions,
	...dePicture,
	...aspectRatioLabels,
	...dePictureWatermark,
	...deConvertNotes,
	...deDocumentInspector,
	...deNavigation,
	...deColumns,
	...deSplitCells,
	...deCellsDialog,
	...deMultilevelList,
	...deFontAdvanced,
	...deLigatures,
	...deObjects,
	...deShapes,
	...deSmartArt,
	...deCharts,
	...deChartGalleries,
};
