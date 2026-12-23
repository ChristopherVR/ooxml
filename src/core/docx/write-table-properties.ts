import type { Table, TableCell } from './model';
import type { TableBorders, TableCellMargins, TableRowProperties } from './table-model';
import { buildCellProperties, buildRowProperties } from './table-cell-write';
import { patchBorderSide } from './table-defaults';
import { patchMarginProperties } from './write-table-margins';
import { orderChildren } from './element-order';
import { patchWrittenProperties, ROW_WRITTEN } from './table-written-properties';
import { children, first, makeW, WORD_NS, type XmlDocument, type XmlElement } from './xml';
import { isStVerticalJc } from './generated/wml-simple-types';

export const ROW_ORDER = [
	'cnfStyle',
	'divId',
	'gridBefore',
	'gridAfter',
	'wBefore',
	'wAfter',
	'cantSplit',
	'trHeight',
	'tblHeader',
	'tblCellSpacing',
	'jc',
	'hidden',
	'ins',
	'del',
	'trPrChange',
];
export const TABLE_ORDER = [
	'tblStyle',
	'tblpPr',
	'tblOverlap',
	'bidiVisual',
	'tblStyleRowBandSize',
	'tblStyleColBandSize',
	'tblW',
	'jc',
	'tblCellSpacing',
	'tblInd',
	'tblBorders',
	'shd',
	'tblLayout',
	'tblCellMar',
	'tblLook',
	'tblCaption',
	'tblDescription',
	'tblPrChange',
];

const tracked = (row: TableRowProperties | undefined): string =>
	JSON.stringify([row?.revision, row?.insertion]);

/** Changes only modeled row fields, preserving unmodeled trPr children and attributes. */
export function patchRowProperties(
	doc: XmlDocument,
	tr: XmlElement,
	next: TableRowProperties | undefined,
	base: TableRowProperties | undefined,
): void {
	// The row's content control is written around the row (write-table-controls), not in w:trPr.
	const { contentControl: _next, ...nextProperties } = next ?? {};
	const { contentControl: _base, ...baseProperties } = base ?? {};
	if (JSON.stringify(nextProperties) === JSON.stringify(baseProperties)) return;
	let props = first(tr, 'trPr');
	if (!props) {
		props = makeW(doc, 'trPr');
		// CT_Row: w:tblPrEx, then w:trPr, then the cells.
		tr.insertBefore(props, first(tr, 'tblPrEx')?.nextSibling ?? tr.firstChild);
	}
	const built = buildRowProperties(doc, next, 0);
	for (const [name, changed] of [
		['gridBefore', next?.gridBefore !== base?.gridBefore],
		['gridAfter', next?.gridAfter !== base?.gridAfter],
		[
			'wBefore',
			next?.widthBeforeTwips !== base?.widthBeforeTwips ||
				next?.widthBeforePercent !== base?.widthBeforePercent ||
				next?.gridBefore !== base?.gridBefore,
		],
		[
			'wAfter',
			next?.widthAfterTwips !== base?.widthAfterTwips ||
				next?.widthAfterPercent !== base?.widthAfterPercent ||
				next?.gridAfter !== base?.gridAfter,
		],
		['cantSplit', Boolean(next?.cantSplit) !== Boolean(base?.cantSplit)],
		['tblHeader', next?.header !== base?.header],
		['trHeight', next?.heightTwips !== base?.heightTwips || next?.heightRule !== base?.heightRule],
		['ins', tracked(next) !== tracked(base)],
		['del', tracked(next) !== tracked(base)],
	] as const) {
		if (!changed) continue;
		for (const old of children(props, name)) props.removeChild(old);
		const replacement = built && first(built, name);
		if (replacement) props.appendChild(replacement);
	}
	patchWrittenProperties(
		doc,
		tr,
		'trPr',
		ROW_ORDER,
		ROW_WRITTEN,
		next?.writtenProperties,
		base?.writtenProperties,
	);
	if (props.parentNode) orderChildren(props, ROW_ORDER);
}

/** Updates table defaults without replacing borders, style, look or extension XML. */
export function patchTableMargins(
	doc: XmlDocument,
	table: Table,
	node: XmlElement,
	base?: Table,
): void {
	patchMarginProperties(
		doc,
		node,
		'tblPr',
		'tblCellMar',
		TABLE_ORDER,
		table.cellMargins,
		base?.cellMargins,
	);
}

export const CELL_ORDER = [
	'cnfStyle',
	'tcW',
	'gridSpan',
	'hMerge',
	'vMerge',
	'tcBorders',
	'shd',
	'noWrap',
	'tcMar',
	'textDirection',
	'tcFitText',
	'vAlign',
	'hideMark',
	'headers',
	'cellIns',
	'cellDel',
	'cellMerge',
	'tcPrChange',
];
export const CELL_BORDER_ORDER = [
	'top',
	'start',
	'left',
	'bottom',
	'end',
	'right',
	'insideH',
	'insideV',
];
const CELL_SIDES = ['top', 'left', 'bottom', 'right', 'insideH', 'insideV'] as const;

/** Patches only vertical alignment; undefined restores table/style default inheritance. */
export function patchCellVerticalAlignment(
	doc: XmlDocument,
	tc: XmlElement,
	next: TableCell['verticalAlign'],
	base: TableCell['verticalAlign'],
): void {
	if (next !== undefined && !isStVerticalJc(next))
		throw new Error('Cell vertical alignment must be a valid ST_VerticalJc value.');
	patchCellChoice(doc, tc, 'vAlign', next, base);
}

export function patchCellTextDirection(
	doc: XmlDocument,
	tc: XmlElement,
	next: TableCell['textDirection'],
	base: TableCell['textDirection'],
): void {
	patchCellChoice(doc, tc, 'textDirection', next, base);
}

function patchCellChoice(
	doc: XmlDocument,
	tc: XmlElement,
	name: 'vAlign' | 'textDirection',
	next: string | undefined,
	base: string | undefined,
): void {
	if (next === base) return;
	let props = first(tc, 'tcPr');
	if (!props) {
		if (next === undefined) return;
		props = makeW(doc, 'tcPr');
		tc.insertBefore(props, tc.firstChild);
	}
	const alignment = first(props, name) ?? makeW(doc, name);
	for (const old of children(props, name)) props.removeChild(old);
	if (next !== undefined) {
		alignment.setAttributeNS(WORD_NS, 'w:val', next);
		props.appendChild(alignment);
	}
	orderChildren(props, CELL_ORDER);
	if (!Array.from(props.childNodes).some((node) => node.nodeType === 1) && !props.attributes.length)
		tc.removeChild(props);
}

/** Changes individual cell overrides; deleting an override restores table/default inheritance. */
export function patchCellMargins(
	doc: XmlDocument,
	tc: XmlElement,
	next: TableCellMargins | undefined,
	base: TableCellMargins | undefined,
): void {
	patchMarginProperties(doc, tc, 'tcPr', 'tcMar', CELL_ORDER, next, base);
}

/**
 * Changes only the cell border sides that differ from `base`, keeping every other `tcPr` child
 * (width, shading, margins, extensions) and untouched sides exactly as they were.
 */
export function patchCellBorders(
	doc: XmlDocument,
	tc: XmlElement,
	next: TableBorders | undefined,
	base: TableBorders | undefined,
): void {
	const changed = CELL_SIDES.filter(
		(side) => JSON.stringify(next?.[side]) !== JSON.stringify(base?.[side]),
	);
	if (!changed.length) return;
	let props = first(tc, 'tcPr');
	if (!props) {
		props = makeW(doc, 'tcPr');
		tc.insertBefore(props, tc.firstChild);
	}
	let borders = first(props, 'tcBorders');
	if (!borders) {
		borders = makeW(doc, 'tcBorders');
		props.appendChild(borders);
	}
	for (const side of changed) patchBorderSide(doc, borders, side, next?.[side]);
	if (!Array.from(borders.childNodes).some((node) => node.nodeType === 1))
		props.removeChild(borders);
	else orderChildren(borders, CELL_BORDER_ORDER);
	orderChildren(props, CELL_ORDER);
	if (!Array.from(props.childNodes).some((node) => node.nodeType === 1)) tc.removeChild(props);
}

/** Replaces only changed cell shading, preserving widths, borders, margins and extension XML. */
export function patchCellShading(
	doc: XmlDocument,
	tc: XmlElement,
	next: TableCell,
	base?: TableCell,
): void {
	const samePattern =
		JSON.stringify(next.percentageShading) === JSON.stringify(base?.percentageShading);
	if (
		next.shadingFill === base?.shadingFill &&
		JSON.stringify(next.shadingThemeFill) === JSON.stringify(base?.shadingThemeFill) &&
		samePattern
	)
		return;
	if (next.shadingFill && next.shadingFill !== 'auto' && !/^#?[0-9a-f]{6}$/i.test(next.shadingFill))
		throw new Error('Cell shading must be a six-digit RGB color or auto.');
	let props = first(tc, 'tcPr');
	if (!props) {
		props = makeW(doc, 'tcPr');
		tc.insertBefore(props, tc.firstChild);
	}
	for (const old of children(props, 'shd')) props.removeChild(old);
	// Setting a different fill replaces the existing shade unless its pattern was also set.
	const shading = { ...next };
	if (samePattern) delete shading.percentageShading;
	const built = buildCellProperties(doc, shading);
	const replacement = built && first(built, 'shd');
	if (replacement) props.appendChild(replacement);
	orderChildren(props, CELL_ORDER);
	if (!Array.from(props.childNodes).some((node) => node.nodeType === 1)) tc.removeChild(props);
}
