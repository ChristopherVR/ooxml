import { enCompare } from './en-compare';
import { enEquations } from './en-equations';
import { enArrange } from './en-arrange';
import { enDocumentViews } from './en-document-views';
import { enDesign } from './en-design';
import { enTableTab } from './en-table-tab';
import { enTableTabBase } from './en-table-tab-base';
import { enStyleDialog } from './en-style-dialog';
import { enSplitCells } from './en-split-cells';
import { enCellsDialog } from './en-cells-dialog';
import { enObjects } from './en-objects';
import { enShapes } from '../../ribbon/shape-names-en';
import { enSmartArt } from './smartart';
import { enCharts } from './en-charts';
import { enChartGalleries } from './en-chart-galleries';
import { enOptions } from './en-options';
import { enColumns } from './en-columns';
import { enMultilevelList } from './en-multilevel-list';
import { enFontAdvanced } from './en-font-advanced';
import { enLigatures } from './ligatures';
import { enNavigation } from './en-navigation';
import { enDropCap } from './en-drop-cap';
import { enFindStories } from './en-find-stories';
import { enPasteOptions } from './en-paste-options';
import { aspectRatioLabels, enPicture } from './picture';
import { enPictureWatermark } from './en-picture-watermark';
import { enConvertNotes } from './en-convert-notes';
import { enDocumentInspector } from './en-document-inspector';
import { enLineNumbers } from './en-line-numbers';
import { enApp } from './en-app';
import { enTableProperties } from './en-table-properties';
import { enRibbon } from './en-ribbon';
import { enRibbonNames } from './en-ribbon-names';

/**
 * English display strings, the source of truth for the key set. Keys are the English UI text the
 * localizer looks up (or dotted ids for templates); every other locale must define every key.
 */
export const en = {
	...enEquations,
	...enArrange,
	...enDocumentViews,
	...enTableTabBase,
	...enTableTab,
	...enDesign,
	...enStyleDialog,
	...enOptions,
	...enRibbon,
	...enRibbonNames,
	...enApp,
	...enTableProperties,
	...enLineNumbers,
	...enCompare,
	...enDropCap,
	...enFindStories,
	...enPasteOptions,
	...enPicture,
	...aspectRatioLabels,
	...enPictureWatermark,
	...enConvertNotes,
	...enDocumentInspector,
	...enNavigation,
	...enColumns,
	...enSplitCells,
	...enCellsDialog,
	...enMultilevelList,
	...enFontAdvanced,
	...enLigatures,
	...enObjects,
	...enShapes,
	...enSmartArt,
	...enCharts,
	...enChartGalleries,
} as const;

export type LocalizationKey = keyof typeof en;
/** A complete locale: adding a key to `en` without translating it is a compile error. */
export type LocaleStrings = Record<LocalizationKey, string>;
export type BaseLocaleStrings = Omit<LocaleStrings, keyof typeof enTableTab>;
export type RibbonStrings = Record<keyof typeof enRibbon, string>;
export type AppStrings = Record<keyof typeof enApp, string>;
