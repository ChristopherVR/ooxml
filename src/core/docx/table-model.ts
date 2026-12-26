import type { StTextDirection } from './generated/wml-simple-types';
import type { StyleMetadata } from './style-metadata';
// Canonical modern DOCX implementation; legacy CFB codecs live in ole2.
import type { Block, Paragraph, ParagraphFormatting } from './model';
import type { RunFormatting } from './run-style-model';
import type { ThemeColorReference, ThemeColorToken } from './theme-model';
import type { StBorder, StVerticalJc } from './generated/wml-simple-types';
import type { EighthPoints, SignedTwips, Twips } from './units';

export interface TableBorderSide {
	style?: StBorder;
	/** Border width in eighths of a point (`w:sz`). */
	sizeEighthPoints?: EighthPoints;
	color?: string;
	themeColor?: ThemeColorToken;
	/** `w:themeTint` / `w:themeShade` of the theme colour, as 0..1 fractions of the byte. */
	themeTint?: number;
	themeShade?: number;
	/** Border spacing (`w:space`), in points. */
	spacePoints?: number;
	/** The border casts a shadow to the right and below (`w:shadow`). */
	shadow?: boolean;
	/** Page borders only: a Word art border (`w:art`); drawn as a plain line. */
	art?: string;
}
/** Paragraph borders (`w:pBdr`); `between` separates paragraphs that share the same borders. */
export interface ParagraphBorders {
	top?: TableBorderSide;
	bottom?: TableBorderSide;
	left?: TableBorderSide;
	right?: TableBorderSide;
	between?: TableBorderSide;
}
export interface TableBorders {
	top?: TableBorderSide;
	bottom?: TableBorderSide;
	left?: TableBorderSide;
	right?: TableBorderSide;
	insideH?: TableBorderSide;
	insideV?: TableBorderSide;
}
export interface TableCellMargins {
	top?: SignedTwips;
	bottom?: SignedTwips;
	left?: SignedTwips;
	right?: SignedTwips;
}
/** `w:tblPr/w:tblpPr`: a floating table's position and the distance kept from wrapped text. */
export interface TableFloatingPosition {
	/** `w:tblOverlap`: may this table overlap another floating table? */
	allowOverlap?: boolean;
	/** `w:horzAnchor`: `text` is the text column. */
	horizontalAnchor?: 'margin' | 'page' | 'text';
	/** `w:vertAnchor`: `text` is the paragraph that follows the table. */
	verticalAnchor?: 'margin' | 'page' | 'text';
	/** `w:tblpX`/`w:tblpY`: offsets from the anchor; `w:tblpXSpec`/`w:tblpYSpec` win over them. */
	xTwips?: SignedTwips;
	yTwips?: SignedTwips;
	xAlign?: 'left' | 'center' | 'right' | 'inside' | 'outside';
	yAlign?: 'top' | 'center' | 'bottom' | 'inside' | 'outside' | 'inline';
	/** `w:leftFromText`, `w:rightFromText`, `w:topFromText`, `w:bottomFromText`. */
	leftFromTextTwips?: Twips;
	rightFromTextTwips?: Twips;
	topFromTextTwips?: Twips;
	bottomFromTextTwips?: Twips;
}
/** Row-level properties (`w:trPr`): height, keep-together and repeat-as-header. */
export interface TableRowProperties {
	/** Edge-region hints from source `w:cnfStyle`, used when the table leaves a flag unspecified. */
	conditionalEdges?: TableConditionalEdges;
	/** The row's table property exceptions. */
	tableOverrides?: Pick<
		import('./model').Table,
		'layout' | 'indentTwips' | 'borders' | 'cellMargins'
	> & {
		/** The attributes of the exceptions' `w:tblCellSpacing` (see cell-spacing.ts). */
		cellSpacing?: Record<string, string>;
	};
	/** The `w:sdt` around this row: saving patches what changed, and wraps or unwraps the row. */
	contentControl?: import('./content-control-model').ContentControl;
	/** The row-level controls around `contentControl` (a repeating section around its item). */
	outerContentControls?: import('./content-control-model').ContentControl[];
	/** `w:gridBefore`: grid columns left empty before the row's first cell. */
	gridBefore?: number;
	/** `w:gridAfter`: grid columns left empty after the row's last cell. */
	gridAfter?: number;
	/**
	 * `w:wBefore` and `w:wAfter` in twips (`type="dxa"`): the widths of those empty columns. 0 is
	 * also `type="auto"`; without a width Word keeps that of the grid columns.
	 */
	widthBeforeTwips?: Twips;
	widthAfterTwips?: Twips;
	/** The same as shares of the table (`type="pct"`), when they are not in twips. */
	widthBeforePercent?: number;
	widthAfterPercent?: number;
	heightTwips?: Twips;
	/** `exact` fixes the height; `atLeast` (Word's `atLeast` and `auto`) is a minimum. */
	heightRule?: 'atLeast' | 'exact';
	/** `w:cantSplit`: the row is never split across pages. */
	cantSplit?: boolean;
	/** `w:tblHeader`: the row repeats at the top of each page the table continues onto. */
	header?: boolean;
	/** `w:trPr` children kept as written: cell spacing, alignment (`w:jc`) and `w:hidden`. */
	writtenProperties?: import('./table-written-properties').WrittenProperties;
	/** `w:trPr/w:ins` or `w:trPr/w:del`: the whole row is a tracked insertion or deletion. */
	revision?: import('./model-run').Revision;
	/** The tracked insertion of a row whose `revision` then deletes it (`w:ins` beside `w:del`). */
	insertion?: import('./model-run').Revision;
	/** `w:trPr/w:trPrChange`: a tracked row-property formatting change. */
	formatRevision?: import('./model-run').Revision;
	/** `w:tblPrEx/w:tblPrExChange`: a tracked change of the row's table-property exceptions. */
	exceptionsRevision?: import('./model-run').Revision;
}
/** A read-only preview of a nested table's text, rendered but not independently editable. */
export interface NestedTablePreview {
	rows: { text: string }[][];
}
export interface TableCell {
	paragraphs: Paragraph[];
	/** Edge-region hints from source `w:cnfStyle`, used when the table leaves a flag unspecified. */
	conditionalEdges?: TableConditionalEdges;
	/** The `w:sdt` around this cell: saving patches what changed, and wraps or unwraps the cell. */
	contentControl?: import('./content-control-model').ContentControl;
	/** `w:gridSpan`; number of grid columns this cell occupies (horizontal merge). */
	gridSpan?: number;
	/** `w:vMerge`; `restart` begins a vertical merge, `continue` extends the cell above. */
	verticalMerge?: 'restart' | 'continue';
	widthTwips?: Twips;
	/** A percentage `w:tcW` (`type="pct"`) as a fraction of the table width; read-only layout input. */
	widthPercent?: number;
	verticalAlign?: StVerticalJc;
	textDirection?: StTextDirection;
	/** Layout input from `w:hideMark`: ignore the final cell mark when sizing the row. */
	hideMark?: boolean;
	/** Layout input from `w:noWrap`: keep cell text on one line in AutoFit tables without a fixed width (#592). */
	noWrap?: boolean;
	shadingFill?: string;
	percentageShading?: import('./percentage-shading').PercentageShading;
	shadingThemeFill?: ThemeColorReference;
	borders?: TableBorders;
	margins?: TableCellMargins;
	/** `w:tcPr` children kept as written: `w:tcFitText`. */
	writtenProperties?: import('./table-written-properties').WrittenProperties;
	/** Tables nested directly in this cell's XML, preserved but read-only in the editor. */
	nestedTables?: NestedTablePreview[];
	/** Parsed OOXML child order for cells containing nested tables. Read-only source content. */
	sourceBlocks?: Block[];
	/** `w:tcPr/w:tcPrChange`: a tracked cell-property formatting change. */
	formatRevision?: import('./model-run').Revision;
	/**
	 * `w:cellIns`, `w:cellDel` or `w:cellMerge`: the cell's tracked insertion, deletion or merge
	 * (a merge keeps the prior `verticalMerge` in `previousProperties`).
	 */
	cellRevision?: import('./model-run').Revision;
}
/** Which `tblStyle` conditional formatting regions apply, from `w:tblLook`. */
export interface TableLook {
	firstRow?: boolean;
	lastRow?: boolean;
	firstColumn?: boolean;
	lastColumn?: boolean;
	noHBand?: boolean;
	noVBand?: boolean;
}
export type TableConditionalEdges = Pick<
	TableLook,
	'firstRow' | 'lastRow' | 'firstColumn' | 'lastColumn'
>;
export type TableConditionalRegion =
	| 'wholeTable'
	| 'firstRow'
	| 'lastRow'
	| 'firstCol'
	| 'lastCol'
	| 'band1Horz'
	| 'band2Horz'
	| 'band1Vert'
	| 'band2Vert'
	| 'nwCell'
	| 'neCell'
	| 'swCell'
	| 'seCell';
/** A conditional-formatting region (`w:tblStylePr`) within a table style. */
export interface TableStyleConditionalFormatting {
	paragraph?: ParagraphFormatting;
	borders?: TableBorders;
	/** Cell-level `w:tblStylePr/w:tcPr/w:tcBorders` applied directly to each side of matching cells (#598). */
	cellBorders?: TableBorders;
	shadingFill?: string;
	percentageShading?: import('./percentage-shading').PercentageShading;
	shadingThemeFill?: ThemeColorReference;
	run?: RunFormatting;
	/** `w:tcPr/w:vAlign` of the region. */
	verticalAlign?: StVerticalJc;
	/** `w:tcPr/w:tcMar` of the region: cell margins that win over the table's. */
	margins?: TableCellMargins;
	/** `w:trPr/w:tblHeader` of the region: its rows repeat at the top of each page. */
	header?: boolean;
	/**
	 * `w:tblPr/w:tblCellMar` of the region: default cell margins of the cells it covers, over the
	 * style's and under the table's own `w:tblCellMar`.
	 */
	cellMargins?: TableCellMargins;
}
/** A table style's own `w:tcPr`: what every cell of the table takes before any region. */
export type TableStyleCellFormatting = Pick<
	TableStyleConditionalFormatting,
	'shadingFill' | 'shadingThemeFill' | 'percentageShading' | 'verticalAlign' | 'margins'
>;
export interface TableStyleDefinition extends StyleMetadata {
	paragraphFormatting?: import('./model-paragraph').ParagraphFormatting;
	runFormatting?: RunFormatting;
	shadingThemeFill?: ThemeColorReference;
	borders?: TableBorders;
	shadingFill?: string;
	percentageShading?: import('./percentage-shading').PercentageShading;
	/** `w:tblPr/w:tblCellMar`: default cell margins of tables with this style. */
	cellMargins?: TableCellMargins;
	/** `w:tblPr/w:tblInd`: the indent of tables with this style that set none. */
	indentTwips?: SignedTwips;
	/** `w:tblPr/w:jc`, as on a table: the alignment of tables with this style that set none. */
	alignment?: 'left' | 'center' | 'right';
	justification?: import('./generated/wml-simple-types').StJcTable;
	/** `w:tblStyleRowBandSize` / `w:tblStyleColBandSize`: rows and columns per band. */
	rowBandSize?: number;
	colBandSize?: number;
	/** `w:tblCellSpacing` of the style's `w:tblPr` and `w:trPr`. */
	cellSpacing?: import('./cell-spacing').StyleCellSpacing;
	/** The style's own `w:tcPr`. */
	cellFormatting?: TableStyleCellFormatting;
	conditional: Partial<Record<TableConditionalRegion, TableStyleConditionalFormatting>>;
}
/**
 * Parsed `styles.xml` table styles with conditional formatting. Like the
 * paragraph catalog, it is a value: an edit replaces the `styles` record.
 */
export interface TableStyleCatalog {
	styles: Record<string, TableStyleDefinition>;
	warnings: string[];
}
