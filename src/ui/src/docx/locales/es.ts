import { compareLabels } from './compare';
import { esEquations } from './equations';
import { esArrange } from './arrange';
import { viewsStrings } from './document-views';
import { esDesign } from './design';
import { tableTabBase } from './table-tab-base';
import { esStyleDialog } from './style-dialog';
import { esSplitCells } from './split-cells';
import { esCellsDialog } from './cells-dialog';
import { esOptions } from './options';
import { esColumns } from './columns';
import { esMultilevelList } from './multilevel-list';
import { esFontAdvanced } from './font-advanced';
import { esLigatures } from './ligatures';
import { esNavigation } from './navigation';
import { esDropCap } from './drop-cap';
import { esFindStories } from './find-stories';
import { esPasteOptions } from './paste-options';
import { aspectRatioLabels } from './picture';
import { esPicture } from './picture-translations';
import { esPictureWatermark } from './picture-watermark';
import { esConvertNotes } from './convert-notes';
import { esDocumentInspector } from './document-inspector';
import { esLineNumbers } from './line-numbers';
import { esObjects } from './objects';
import { esShapes } from '../../ribbon/shape-names';
import { esSmartArt } from './smartart-translations';
import { esCharts } from './charts';
import { esChartGalleries } from './chart-galleries';
import type { BaseLocaleStrings } from './en';
import { esApp } from './es-app';
import { esTableProperties } from './table-properties';
import { esRibbon } from './es-ribbon';
import { esRibbonNames } from './ribbon-names';

export const es: BaseLocaleStrings = {
	...esEquations,
	...esArrange,
	...viewsStrings['es'],
	...tableTabBase['es'],
	...esDesign,
	...esStyleDialog,
	...esOptions,
	...esRibbon,
	...esRibbonNames,
	...esApp,
	...esTableProperties,
	...esLineNumbers,
	...compareLabels(2),
	...esDropCap,
	...esFindStories,
	...esPasteOptions,
	...esPicture,
	...aspectRatioLabels,
	...esPictureWatermark,
	...esConvertNotes,
	...esDocumentInspector,
	...esNavigation,
	...esColumns,
	...esSplitCells,
	...esCellsDialog,
	...esMultilevelList,
	...esFontAdvanced,
	...esLigatures,
	...esObjects,
	...esShapes,
	...esSmartArt,
	...esCharts,
	...esChartGalleries,
};
