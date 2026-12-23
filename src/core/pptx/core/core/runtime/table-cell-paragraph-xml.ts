/**
 * The spacing, indents and direction of a table cell's paragraphs, written into their `a:pPr`.
 *
 * An edit writes them at once ({@link updateCellParagraphsInRawXml}); the save
 * ({@link writeCellParagraphLayout}) adds what the markup does not say yet, for a table made in
 * the editor or a cell a co-author laid out.
 *
 * @module runtime/table-cell-paragraph-xml
 */
import { EMU_PER_PIXEL } from '../../../../units/index';
import type { PptxTableCell, PptxTableCellParagraph, XmlObject } from '../../types';
import { mergeOrderedXml } from '../../utils/ordered-xml-merge';
import { objectTextSpacing } from '../../utils/paragraph-properties-neutral';
import {
	clampLineSpacingMultiplier,
	parseLineSpacingExactPt,
	parseLineSpacingMultiplier,
} from '../../utils/paragraph-properties-parser';
import { ensureXmlChildOrCreate, ensureXmlChildren, xmlChild } from '../../utils/xml-access';
import { extractTableCellParagraphs } from '../builders/table-cell-paragraphs';
import { PARAGRAPH_CHILD_ORDER } from './notes-paragraph-edits';
import { ensureArray, getTblFromRawXml } from './table-structural-helpers';

/** The spacing, indents and direction of a cell's paragraph. */
export const TABLE_CELL_LAYOUT_KEYS = [
	'paragraphMarginLeft',
	'paragraphIndent',
	'lineSpacing',
	'lineSpacingExactPt',
	'paragraphSpacingBefore',
	'paragraphSpacingAfter',
	'rtl',
] as const satisfies readonly (keyof PptxTableCellParagraph)[];

type LayoutKey = (typeof TABLE_CELL_LAYOUT_KEYS)[number];
/** All but the direction are numbers. */
type LengthKey = Exclude<LayoutKey, 'rtl'>;

/** The ones an edit sets; a key that is there without a value takes the paragraph's own off. */
export type TableCellParagraphLayout = Pick<PptxTableCellParagraph, LayoutKey>;

/** ST_TextMargin and ST_TextIndentLevel, in EMU. */
const MAX_INDENT_EMU = 51_206_400;
/** ST_TextSpacingPoint, in points. */
const MAX_SPACING_PT = 1584;
const PT_PER_PX = 72 / 96;

const clamp = (value: number, min: number, max: number) => Math.min(max, Math.max(min, value));
const pointsXml = (points: number) =>
	objectTextSpacing({ unit: 'points', value: clamp(points, 0, MAX_SPACING_PT) });

/** The new `a:lnSpc`, `null` to take it off, `undefined` to leave what the paragraph has. */
function lineSpacingXml(
	current: XmlObject | undefined,
	edits: ReadonlyMap<LengthKey, number | undefined>,
): XmlObject | null | undefined {
	const exact = edits.get('lineSpacingExactPt');
	if (exact !== undefined) {
		return pointsXml(exact);
	}
	const multiple = edits.get('lineSpacing');
	if (multiple !== undefined) {
		return objectTextSpacing({ unit: 'percent', value: clampLineSpacingMultiplier(multiple) });
	}
	// Taking off the kind of line spacing the paragraph does not have leaves the one it has.
	const clears =
		(edits.has('lineSpacingExactPt') && parseLineSpacingExactPt(current) !== undefined) ||
		(edits.has('lineSpacing') && parseLineSpacingMultiplier(current) !== undefined);
	return clears ? null : undefined;
}

/** The paragraph properties `pPr` with `layout` written over them; everything else is kept. */
export function withParagraphLayoutXml(pPr: unknown, layout: TableCellParagraphLayout): XmlObject {
	const source = pPr && typeof pPr === 'object' ? (pPr as XmlObject) : undefined;
	const edits = new Map<LengthKey, number | undefined>();
	for (const key of TABLE_CELL_LAYOUT_KEYS) {
		if (key === 'rtl') continue;
		const value = layout[key];
		// A shared room can send anything; what is no number is no edit.
		if (key in layout && (value === undefined || Number.isFinite(value))) {
			edits.set(key, value);
		}
	}
	const attributes: Record<string, string | null> = {};
	const attribute = (key: LengthKey, name: string, min: number) => {
		if (edits.has(key)) {
			const px = edits.get(key);
			attributes[name] =
				px === undefined
					? null
					: String(clamp(Math.round(px * EMU_PER_PIXEL), min, MAX_INDENT_EMU));
		}
	};
	attribute('paragraphMarginLeft', 'marL', 0);
	attribute('paragraphIndent', 'indent', -MAX_INDENT_EMU);
	const { rtl } = layout;
	if ('rtl' in layout && (rtl === undefined || typeof rtl === 'boolean')) {
		attributes.rtl = rtl === undefined ? null : rtl ? '1' : '0';
	}

	const children = new Map<string, XmlObject | null>();
	const lineSpacing = lineSpacingXml(xmlChild(source, 'a:lnSpc'), edits);
	if (lineSpacing !== undefined) {
		children.set('a:lnSpc', lineSpacing);
	}
	const spacing = (key: LengthKey, name: string) => {
		if (edits.has(key)) {
			const px = edits.get(key);
			children.set(name, px === undefined ? null : pointsXml(px * PT_PER_PX));
		}
	};
	spacing('paragraphSpacingBefore', 'a:spcBef');
	spacing('paragraphSpacingAfter', 'a:spcAft');
	return mergeOrderedXml(source, attributes, children, PARAGRAPH_CHILD_ORDER);
}

/** Gives a paragraph the layout, with its properties first as CT_TextParagraph wants them. */
function layOutParagraph(paragraph: XmlObject, layout: TableCellParagraphLayout): void {
	const pPr = ensureXmlChildOrCreate(paragraph, 'a:pPr', 'first');
	paragraph['a:pPr'] = withParagraphLayoutXml(pPr, layout);
}

/**
 * A table's markup with `layout` on every paragraph of `cells`, or `undefined` when it holds no
 * table. The given markup is not changed.
 */
export function updateCellParagraphsInRawXml(
	rawXml: XmlObject,
	cells: ReadonlyArray<{ row: number; col: number }>,
	layout: TableCellParagraphLayout,
): XmlObject | undefined {
	const next = structuredClone(rawXml);
	const table = getTblFromRawXml(next);
	if (!table) {
		return undefined;
	}
	const rows = ensureArray(table['a:tr'] as XmlObject | XmlObject[] | undefined);
	for (const { row, col } of cells) {
		const cell = ensureArray(rows[row]?.['a:tc'] as XmlObject | XmlObject[] | undefined)[col];
		const body = xmlChild(cell, 'a:txBody');
		for (const paragraph of body ? ensureXmlChildren(body, 'a:p') : []) {
			layOutParagraph(paragraph, layout);
		}
	}
	return next;
}

/**
 * Write the layout of a cell's paragraphs that its markup does not say. Spacing the
 * file gives as a share of the line is left: the model holds what it came to, not the share.
 */
export function writeCellParagraphLayout(
	xmlCell: XmlObject,
	paragraphs: PptxTableCell['paragraphs'],
): void {
	const body = xmlChild(xmlCell, 'a:txBody');
	if (!body || !paragraphs?.some((entry) => TABLE_CELL_LAYOUT_KEYS.some((key) => key in entry))) {
		return;
	}
	const written = extractTableCellParagraphs(xmlCell, { ensureArray: (value) => asArray(value) });
	for (const [index, paragraph] of ensureXmlChildren(body, 'a:p').entries()) {
		const pPr = xmlChild(paragraph, 'a:pPr');
		const isShare = (name: string) => xmlChild(xmlChild(pPr, name), 'a:spcPct') !== undefined;
		const layout: Partial<Record<LayoutKey, number | boolean>> = {};
		for (const key of TABLE_CELL_LAYOUT_KEYS) {
			const value = paragraphs[index]?.[key];
			if (value !== undefined && value !== written?.[index]?.[key]) {
				layout[key] = value;
			}
		}
		if (isShare('a:spcBef')) {
			delete layout.paragraphSpacingBefore;
		}
		if (isShare('a:spcAft')) {
			delete layout.paragraphSpacingAfter;
		}
		if (Object.keys(layout).length > 0) {
			layOutParagraph(paragraph, layout as TableCellParagraphLayout);
		}
	}
}

const asArray = (value: unknown): XmlObject[] =>
	ensureArray(value as XmlObject | XmlObject[] | undefined);
