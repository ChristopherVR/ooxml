/**
 * Describes tracked table, row, cell and section property changes (`w:tblPrChange`,
 * `w:trPrChange`, `w:tcPrChange`, `w:sectPrChange`) the way Word's markup balloons word them.
 */
import { parseXml } from '../xml/index';
import type { SectionProperties, Table, TableCell } from './model';
import type { TableRowProperties } from './table-model';
import { first, getW, type XmlElement } from './xml';
import { onOffElement, parseSignedTwips, parseTwips } from './simple-types';
import { parseShadingFill, parseTableBorders } from './table-borders';
import { parseCellMargins } from './table-margins';
import { wordColorName } from './format-change-description';
import { priorSectionProperties } from './property-revisions';

const same = (a: unknown, b: unknown) => JSON.stringify(a) === JSON.stringify(b);
const number = (value: number) => String(Number(value.toFixed(2)));
const inches = (twips: number) => `${number(twips / 1440)}"`;
const title = (value: string) =>
	value.replace(/([a-z])([A-Z])/g, '$1 $2').replace(/^./, (c) => c.toUpperCase());

function parsePrior(xml: string | undefined): XmlElement | undefined {
	if (!xml) return undefined;
	try {
		return parseXml(xml).documentElement;
	} catch {
		return undefined;
	}
}

/** Word's balloon and Reviewing pane text for every property change of a table. */
export const FORMATTED_TABLE = 'Formatted Table';

/** The items of a table's property change (`w:tblPrChange`), or undefined when it has none. */
export function describeTableFormatChange(table: Table): string[] | undefined {
	if (table.formatRevision?.kind !== 'tableChange') return undefined;
	const prior = parsePrior(table.formatRevision.previousPropertiesXml);
	const items: string[] = [];
	if (prior) {
		const priorW = first(prior, 'tblW');
		const priorWidth =
			(getW(priorW, 'type') ?? 'dxa') === 'dxa' ? parseTwips(getW(priorW, 'w')) : undefined;
		if (priorWidth !== table.widthTwips)
			items.push(
				table.widthTwips !== undefined
					? `Table width: ${inches(table.widthTwips)}`
					: 'Table width: Auto',
			);
		const direction = (rtl: boolean | undefined) => (rtl ? 'Right-to-left' : 'Left-to-right');
		if ((onOffElement(first(prior, 'bidiVisual')) ?? false) !== Boolean(table.rightToLeft))
			items.push(`Table direction: ${direction(table.rightToLeft)}`);
		const priorJc = getW(first(prior, 'jc'), 'val');
		if (priorJc !== table.justification)
			items.push(`Table alignment: ${title(table.justification ?? 'left')}`);
		const priorInd = parseSignedTwips(getW(first(prior, 'tblInd'), 'w'));
		if (priorInd !== table.indentTwips)
			items.push(`Table indent: ${inches(table.indentTwips ?? 0)}`);
		const priorLayout = getW(first(prior, 'tblLayout'), 'type') === 'fixed' ? 'fixed' : 'autofit';
		if (priorLayout !== (table.layout ?? 'autofit'))
			items.push(`Table layout: ${table.layout === 'fixed' ? 'Fixed' : 'AutoFit'}`);
		const priorStyle = getW(first(prior, 'tblStyle'), 'val');
		if (priorStyle !== table.style) items.push(`Table style: ${table.style ?? 'None'}`);
		const priorBorders = parseTableBorders(first(prior, 'tblBorders'));
		if (!same(priorBorders, table.borders))
			items.push(table.borders ? 'Table borders' : 'No table borders');
		const priorMargins = parseCellMargins(first(prior, 'tblCellMar'));
		if (!same(priorMargins, table.cellMargins)) items.push('Table cell margins');
	}
	return items.length ? items : ['Table properties'];
}

/** The items of a row's property change (`w:trPrChange`), or undefined when it has none. */
export function describeRowFormatChange(row: TableRowProperties): string[] | undefined {
	if (row.formatRevision?.kind !== 'rowChange') return undefined;
	const prior = parsePrior(row.formatRevision.previousPropertiesXml);
	const items: string[] = [];
	if (prior) {
		const priorHeight = first(prior, 'trHeight');
		const priorTwips = parseTwips(getW(priorHeight, 'val'));
		const priorRule =
			priorTwips !== undefined
				? getW(priorHeight, 'hRule') === 'exact'
					? 'exact'
					: 'atLeast'
				: undefined;
		if (priorTwips !== row.heightTwips || priorRule !== row.heightRule)
			items.push(
				row.heightTwips !== undefined
					? `Row height: ${row.heightRule === 'exact' ? 'Exactly ' : 'At least '}${inches(row.heightTwips)}`
					: 'Row height: Auto',
			);
		const priorCantSplit = Boolean(onOffElement(first(prior, 'cantSplit')));
		if (priorCantSplit !== Boolean(row.cantSplit))
			items.push(row.cantSplit ? 'Prevent row from splitting' : 'Allow row to split');
		const priorHeader = Boolean(onOffElement(first(prior, 'tblHeader')));
		if (priorHeader !== Boolean(row.header))
			items.push(row.header ? 'Repeat as header row' : 'Not header row');
	}
	return items.length ? items : ['Row properties'];
}

/** The items of a cell's property change (`w:tcPrChange`), or undefined when it has none. */
export function describeCellFormatChange(cell: TableCell): string[] | undefined {
	if (cell.formatRevision?.kind !== 'cellChange') return undefined;
	const prior = parsePrior(cell.formatRevision.previousPropertiesXml);
	const items: string[] = [];
	if (prior) {
		const priorW = first(prior, 'tcW');
		const priorWidth =
			(getW(priorW, 'type') ?? 'dxa') === 'dxa' ? parseTwips(getW(priorW, 'w')) : undefined;
		if (priorWidth !== cell.widthTwips)
			items.push(
				cell.widthTwips !== undefined
					? `Cell width: ${inches(cell.widthTwips)}`
					: 'Cell width: Auto',
			);
		const priorVAlign = getW(first(prior, 'vAlign'), 'val');
		if (priorVAlign !== cell.verticalAlign)
			items.push(`Vertical alignment: ${title(cell.verticalAlign ?? 'top')}`);
		const priorShd = parseShadingFill(first(prior, 'shd'));
		if (priorShd !== cell.shadingFill)
			items.push(
				cell.shadingFill
					? `Shading: ${wordColorName(cell.shadingFill, cell.shadingThemeFill)}`
					: 'No shading',
			);
		const priorBorders = parseTableBorders(first(prior, 'tcBorders'));
		if (!same(priorBorders, cell.borders))
			items.push(cell.borders ? 'Cell borders' : 'No cell borders');
		const priorMargins = parseCellMargins(first(prior, 'tcMar'));
		if (!same(priorMargins, cell.margins)) items.push('Cell margins');
	}
	return items.length ? items : ['Cell properties'];
}

/** Section lengths in the order Word's FormatDescription names them. */
const SECTION_LENGTHS: [keyof SectionProperties, string][] = [
	['marginTopTwips', 'Top'],
	['marginBottomTwips', 'Bottom'],
	['marginLeftTwips', 'Left'],
	['marginRightTwips', 'Right'],
	['gutterTwips', 'Gutter'],
	['headerDistanceTwips', 'Header distance'],
	['footerDistanceTwips', 'Footer distance'],
	['pageWidthTwips', 'Width'],
	['pageHeightTwips', 'Height'],
];

/**
 * The items of a section's property change (`w:sectPrChange`) in Word's wording ("Top: 1.39\"",
 * "Width: 11\"", "Vertical Alignment: Center"), or undefined when it has none. Word's snapshot
 * holds only the properties it changed, so only those are compared.
 */
export function describeSectionFormatChange(section: SectionProperties): string[] | undefined {
	if (section.formatRevision?.kind !== 'sectionChange') return undefined;
	const prior = priorSectionProperties(section.formatRevision);
	const items: string[] = [];
	if (prior) {
		const changed = (key: keyof SectionProperties) =>
			key in prior && !same(prior[key] ?? null, section[key] ?? null);
		for (const [key, label] of SECTION_LENGTHS)
			if (changed(key)) items.push(`${label}: ${inches(Number(section[key] ?? 0))}`);
		if (changed('type')) items.push(`Section start: ${title(section.type)}`);
		if (changed('columns')) items.push(`Columns: ${section.columns.count}`);
		if (changed('verticalAlign'))
			items.push(`Vertical Alignment: ${title(section.verticalAlign ?? 'top')}`);
		if (changed('titlePage'))
			items.push(section.titlePage ? 'Different first page' : 'Same first page');
		if (changed('lineNumbering'))
			items.push(section.lineNumbering ? 'Line numbers' : 'No line numbers');
		if (changed('pageNumbering')) items.push('Page numbering');
		if (changed('pageBorders')) items.push(section.pageBorders ? 'Page border' : 'No page border');
	}
	return items;
}
