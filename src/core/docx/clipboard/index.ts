/** Reading the HTML Word puts on the clipboard (see `word-html.ts`). */
export {
	normalizeWordClipboardHtml,
	type WordClipboardOptions,
	type WordPasteMode,
} from './word-html';
export { clipboardFragment, isWordClipboardHtml } from './word-fragment';
export {
	wordClipboardPictures,
	wordClipboardPicture,
	clipboardPictureLimit,
} from './word-pictures';
export type { WordClipboardList } from './word-list-scan';
export { styleIdForName, styleNameFromClass } from './word-styles';
export { WordPasteStyles } from './clipboard-styles';
export { readTablesOfHtml } from './page-tables';
export { pastedTable, type PastedCell, type PastedRow, type PastedTable } from './pasted-table';
export {
	CELL_DATA,
	ROW_DATA,
	TABLE_DATA,
	parseClipboardData,
	readClipboardCell,
	readClipboardRow,
	readClipboardTable,
	type ClipboardCell,
	type ClipboardRow,
	type ClipboardTable,
} from './table-data';
