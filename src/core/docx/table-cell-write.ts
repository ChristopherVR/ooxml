// Canonical modern DOCX implementation; legacy CFB codecs live in ole2.
// Serializes cell (`w:tcPr`) and row (`w:trPr`) properties for tables the editor creates, so
// nothing the model records about a new table is silently dropped.
import type { TableCell } from './model';
import type { TableRowProperties } from './table-model';
import { fractionToThemeByte } from './theme-color';
import { buildBorders, buildMargins } from './table-defaults';
import { percentWidthValue } from './table-width';
import { isUnsignedInteger } from './validate-issues';
import { rowRevisionElement } from './write-revisions';
import { appendWrittenProperties, CELL_WRITTEN, ROW_WRITTEN } from './table-written-properties';
import { makeW, WORD_NS, type XmlDocument, type XmlElement } from './xml';

const setW = (element: XmlElement, name: string, value: string): void =>
	element.setAttributeNS(WORD_NS, `w:${name}`, value);

function withVal(doc: XmlDocument, name: string, value: string): XmlElement {
	const element = makeW(doc, name);
	setW(element, 'val', value);
	return element;
}

/**
 * Builds `w:tcPr` in CT_TcPr order (wml.xsd): tcW, gridSpan, vMerge, tcBorders, shd, noWrap,
 * tcMar, textDirection, tcFitText, vAlign, hideMark.
 */
export function buildCellProperties(doc: XmlDocument, cell: TableCell): XmlElement | undefined {
	const tcPr = makeW(doc, 'tcPr');
	const percent = percentWidthValue(cell.widthPercent);
	if (cell.widthTwips !== undefined) {
		const width = makeW(doc, 'tcW');
		setW(width, 'w', String(cell.widthTwips));
		setW(width, 'type', 'dxa');
		tcPr.appendChild(width);
	} else if (percent !== undefined) {
		// Transitional `ST_MeasurementOrPercent`: fiftieths of a percent.
		const width = makeW(doc, 'tcW');
		setW(width, 'w', percent);
		setW(width, 'type', 'pct');
		tcPr.appendChild(width);
	}
	if (cell.gridSpan !== undefined && cell.gridSpan > 1)
		tcPr.appendChild(withVal(doc, 'gridSpan', String(cell.gridSpan)));
	if (cell.verticalMerge) tcPr.appendChild(withVal(doc, 'vMerge', cell.verticalMerge));
	if (cell.borders) {
		const borders = buildBorders(doc, cell.borders, 'tcBorders');
		if (borders.childNodes.length) tcPr.appendChild(borders);
	}
	if (cell.shadingFill || cell.shadingThemeFill || cell.percentageShading) {
		const shd = makeW(doc, 'shd');
		setW(shd, 'val', cell.percentageShading?.pattern ?? 'clear');
		setW(shd, 'color', cell.percentageShading?.color?.replace(/^#/, '') ?? 'auto');
		setW(shd, 'fill', cell.shadingFill ? cell.shadingFill.replace(/^#/, '') : 'auto');
		const theme = cell.shadingThemeFill;
		if (theme) {
			setW(shd, 'themeFill', theme.token);
			if (theme.tint !== undefined) setW(shd, 'themeFillTint', fractionToThemeByte(theme.tint));
			if (theme.shade !== undefined) setW(shd, 'themeFillShade', fractionToThemeByte(theme.shade));
		}
		tcPr.appendChild(shd);
	}
	if (cell.noWrap !== undefined) tcPr.appendChild(withVal(doc, 'noWrap', cell.noWrap ? '1' : '0'));
	const margins = cell.margins && buildMargins(doc, cell.margins, 'tcMar');
	if (margins) tcPr.appendChild(margins);
	if (cell.textDirection) tcPr.appendChild(withVal(doc, 'textDirection', cell.textDirection));
	appendWrittenProperties(doc, tcPr, CELL_WRITTEN, cell.writtenProperties);
	if (cell.verticalAlign) tcPr.appendChild(withVal(doc, 'vAlign', cell.verticalAlign));
	if (cell.hideMark !== undefined)
		tcPr.appendChild(withVal(doc, 'hideMark', cell.hideMark ? '1' : '0'));
	return tcPr.childNodes.length ? tcPr : undefined;
}

/**
 * Builds `w:trPr`; `gridAfter` records grid columns a short row leaves unused when the row
 * properties do not say.
 */
export function buildRowProperties(
	doc: XmlDocument,
	row: TableRowProperties | undefined,
	gridAfter: number,
): XmlElement | undefined {
	const trPr = makeW(doc, 'trPr');
	if (row?.gridBefore) trPr.appendChild(withVal(doc, 'gridBefore', String(row.gridBefore)));
	const after = row?.gridAfter ?? gridAfter;
	if (after > 0) trPr.appendChild(withVal(doc, 'gridAfter', String(after)));
	for (const [name, columns, widthTwips, fraction] of [
		['wBefore', row?.gridBefore, row?.widthBeforeTwips, row?.widthBeforePercent],
		['wAfter', after, row?.widthAfterTwips, row?.widthAfterPercent],
	] as const) {
		const inTwips = isUnsignedInteger(widthTwips);
		const width = inTwips ? String(widthTwips) : percentWidthValue(fraction);
		if (!columns || width === undefined) continue;
		const element = makeW(doc, name);
		setW(element, 'w', width);
		setW(element, 'type', inTwips ? 'dxa' : 'pct');
		trPr.appendChild(element);
	}
	if (row?.cantSplit) trPr.appendChild(makeW(doc, 'cantSplit'));
	if (row?.heightTwips !== undefined) {
		const height = makeW(doc, 'trHeight');
		setW(height, 'val', String(row.heightTwips));
		setW(height, 'hRule', row.heightRule ?? 'atLeast');
		trPr.appendChild(height);
	}
	if (row?.header !== undefined) {
		const header = makeW(doc, 'tblHeader');
		// Use Word's explicit "off" value. Omitting the element would inherit the table style.
		if (!row.header) setW(header, 'val', 'off');
		trPr.appendChild(header);
	}
	appendWrittenProperties(doc, trPr, ROW_WRITTEN, row?.writtenProperties);
	if (row?.insertion) trPr.appendChild(rowRevisionElement(doc, row.insertion));
	if (row?.revision) trPr.appendChild(rowRevisionElement(doc, row.revision));
	return trPr.childNodes.length ? trPr : undefined;
}
