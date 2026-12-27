// Canonical modern DOCX implementation; legacy CFB codecs live in ole2.
/**
 * Tracked table, row, cell, grid and section property changes (`w:tblPrChange`, `w:trPrChange`,
 * `w:tcPrChange`, `w:tblGridChange`, `w:sectPrChange`): the prior properties their snapshots hold,
 * and accepting or rejecting them in the model. Word lists every property change of one table as a
 * single "Formatted Table" revision (`wdRevisionTableProperty`), so they resolve together.
 */
import type { Block, Revision, SectionProperties, Table, TableCell } from './model';
import type { TableRowProperties } from './table-model';
import { parseTable } from './parse-table';
import { parseRawSections } from './sections';
import { isElement, parseXml, WORD_NS, type XmlElement } from './xml';

/** Table-level fields a `w:tblPr` snapshot restores. */
export const TABLE_PROPERTY_KEYS = [
	'widthTwips',
	'widthPercent',
	'layout',
	'floating',
	'rightToLeft',
	'alignment',
	'justification',
	'indentTwips',
	'borders',
	'style',
	'look',
	'cellMargins',
	'writtenProperties',
] as const satisfies readonly (keyof Table)[];
/** Row fields a `w:trPr` snapshot restores. */
export const ROW_PROPERTY_KEYS = [
	'heightTwips',
	'heightRule',
	'cantSplit',
	'header',
	'writtenProperties',
] as const satisfies readonly (keyof TableRowProperties)[];
/** Cell fields a `w:tcPr` snapshot restores; merges and widths of the grid stay as they are. */
export const CELL_PROPERTY_KEYS = [
	'widthTwips',
	'widthPercent',
	'verticalAlign',
	'textDirection',
	'hideMark',
	'noWrap',
	'shadingFill',
	'percentageShading',
	'shadingThemeFill',
	'borders',
	'margins',
	'writtenProperties',
] as const satisfies readonly (keyof TableCell)[];

/**
 * Word writes only the section properties it changed into `w:sectPrChange` (and restores only
 * those on rejection), so a section snapshot restores the fields of the elements it holds.
 */
export const SECTION_ELEMENT_KEYS: Record<string, readonly (keyof SectionProperties)[]> = {
	type: ['type'],
	pgSz: ['pageWidthTwips', 'pageHeightTwips', 'orientation'],
	pgMar: [
		'marginTopTwips',
		'marginRightTwips',
		'marginBottomTwips',
		'marginLeftTwips',
		'headerDistanceTwips',
		'footerDistanceTwips',
		'gutterTwips',
	],
	paperSrc: ['paperSource'],
	pgBorders: ['pageBorders'],
	lnNumType: ['lineNumbering', 'lineNumberSettings'],
	pgNumType: ['pageNumbering'],
	cols: ['columns'],
	formProt: ['formProtection'],
	vAlign: ['verticalAlign'],
	titlePg: ['titlePage'],
	rtlGutter: ['rtlGutter'],
	docGrid: ['documentLineGrid', 'documentGrid'],
	footnoteColumns: ['footnoteColumns'],
};

/**
 * The `w:pgMar` attributes of the margin keys above, in their order: a margin the snapshot leaves
 * out is not restored.
 */
const MARGIN_ATTRIBUTES = ['top', 'right', 'bottom', 'left', 'header', 'footer', 'gutter'];
const marginKeys = (element: XmlElement) =>
	(SECTION_ELEMENT_KEYS.pgMar ?? []).filter((_key, index) =>
		element.hasAttributeNS(WORD_NS, MARGIN_ATTRIBUTES[index]!),
	);

const withoutDeclaration = (xml: string) => xml.replace(/^<\?xml[^>]*\?>\s*/, '');
const EMPTY_CELL = '<w:tc><w:p/></w:tc>';

/** Parses `inner` as the content of a `w:tbl` with the ordinary table reader. */
function snapshotTable(inner: string): Table | undefined {
	try {
		const node = parseXml(`<w:tbl xmlns:w="${WORD_NS}">${inner}</w:tbl>`).documentElement;
		if (!node) return undefined;
		return parseTable(node, 'snapshot', (_element, id) => ({ type: 'paragraph', id, runs: [] }));
	} catch {
		return undefined;
	}
}

function pick<T extends object>(source: T, keys: readonly (keyof T)[]): Partial<T> {
	const result: Partial<T> = {};
	for (const key of keys) if (source[key] !== undefined) result[key] = structuredClone(source[key]);
	return result;
}

/** Sets every key from `prior`, deleting those it lacks (a recorded `null` means unset). */
function assign<T extends object>(target: T, keys: readonly (keyof T)[], prior: Partial<T>): void {
	for (const key of keys)
		if (prior[key] === undefined || prior[key] === null) delete target[key];
		else target[key] = structuredClone(prior[key]) as T[keyof T];
}

const recorded = <T>(revision: Revision | undefined) =>
	revision?.previousProperties
		? (structuredClone(revision.previousProperties) as Partial<T>)
		: undefined;

/** Reads a snapshot with the ordinary table reader, `wrap` placing it in a table. */
function fromSnapshot<T>(
	revision: Revision | undefined,
	wrap: (xml: string) => string,
	read: (table: Table) => T | undefined,
): T | undefined {
	const xml = revision?.previousPropertiesXml;
	const table = xml ? snapshotTable(wrap(withoutDeclaration(xml))) : undefined;
	return table && read(table);
}
const inTable = (xml: string) => `${xml}<w:tr>${EMPTY_CELL}</w:tr>`;
const inRow = (xml: string) => `<w:tr>${xml}${EMPTY_CELL}</w:tr>`;
const firstRow = (table: Table): TableRowProperties => table.rowProperties?.[0] ?? {};

/** The table-level properties before a `w:tblPrChange`, or undefined when unreadable. */
export const priorTableProperties = (revision: Revision | undefined) =>
	recorded<Table>(revision) ??
	fromSnapshot(revision, inTable, (table) => pick(table, TABLE_PROPERTY_KEYS));

/** The row properties before a `w:trPrChange`. */
export const priorRowProperties = (revision: Revision | undefined) =>
	recorded<TableRowProperties>(revision) ??
	fromSnapshot(revision, inRow, (table) => pick(firstRow(table), ROW_PROPERTY_KEYS));

/** The row's table-property exceptions before a `w:tblPrExChange`. */
export const priorRowExceptions = (revision: Revision | undefined) =>
	fromSnapshot(revision, inRow, (table) => pick(firstRow(table), ['tableOverrides']));

/** The cell properties before a `w:tcPrChange`. */
export const priorCellProperties = (revision: Revision | undefined) =>
	recorded<TableCell>(revision) ??
	fromSnapshot(
		revision,
		(xml) => `<w:tr><w:tc>${xml}<w:p/></w:tc></w:tr>`,
		(table) => table.rows[0]?.[0] && pick(table.rows[0][0], CELL_PROPERTY_KEYS),
	);

/** The grid widths before a `w:tblGridChange`. */
export const priorGrid = (revision: Revision | undefined) =>
	recorded<Table>(revision)?.grid ?? fromSnapshot(revision, inTable, (table) => table.grid);

/** The section fields a `w:sectPrChange` restores, keyed as the model holds them. */
export function priorSectionProperties(
	revision: Revision | undefined,
): Partial<SectionProperties> | undefined {
	const fields = recorded<SectionProperties>(revision);
	if (fields) return fields;
	const xml = revision?.previousPropertiesXml;
	if (!xml) return undefined;
	try {
		const body = parseXml(
			`<w:body xmlns:w="${WORD_NS}">${withoutDeclaration(xml)}</w:body>`,
		).documentElement;
		const sectPr = body && Array.from(body.childNodes).find(isElement);
		if (!body || !sectPr) return undefined;
		const blocks: Block[] = [{ type: 'paragraph', id: 'snapshot', runs: [] }];
		const parsed = parseRawSections(body, blocks)[0] as SectionProperties | undefined;
		if (!parsed) return undefined;
		const keys = Array.from(sectPr.childNodes)
			.filter(isElement)
			.flatMap((element) =>
				element.localName === 'pgMar'
					? marginKeys(element)
					: Object.hasOwn(SECTION_ELEMENT_KEYS, element.localName)
						? (SECTION_ELEMENT_KEYS[element.localName] ?? [])
						: [],
			);
		const prior: Record<string, unknown> = {};
		// A key the snapshot names but the parse leaves out is restored as unset.
		for (const key of keys) prior[key] = structuredClone(parsed[key]);
		// Word states an unset alignment as `top` in the snapshot.
		if (prior.verticalAlign === 'top') prior.verticalAlign = undefined;
		// A bare "default" snapshot records no grid. An explicit pitch or character spacing
		// still belongs to the original settings and must survive rejection.
		const grid = parsed.documentGrid;
		if (
			grid?.type === 'default' &&
			grid.linePitchTwips === undefined &&
			grid.charSpace === undefined
		)
			prior.documentGrid = undefined;
		return prior as Partial<SectionProperties>;
	} catch {
		return undefined;
	}
}

/** The section keys a snapshot restores: those named in it, present or explicitly unset. */
const sectionKeys = (prior: Partial<SectionProperties>) =>
	Object.keys(prior) as (keyof SectionProperties)[];

/** Every tracked property change of a table, in document order: table, grid, rows, then cells. */
export function tablePropertyRevisions(table: Table): Revision[] {
	const revisions: Revision[] = [];
	if (table.formatRevision) revisions.push(table.formatRevision);
	if (table.gridRevision) revisions.push(table.gridRevision);
	table.rows.forEach((row, index) => {
		const properties = table.rowProperties?.[index];
		if (properties?.formatRevision) revisions.push(properties.formatRevision);
		if (properties?.exceptionsRevision) revisions.push(properties.exceptionsRevision);
		for (const cell of row) if (cell.formatRevision) revisions.push(cell.formatRevision);
	});
	return revisions;
}

const gridColumns = (table: Table) =>
	Math.max(
		0,
		...table.rows.map((row, index) => {
			const { gridBefore = 0, gridAfter = 0 } = table.rowProperties?.[index] ?? {};
			return row.reduce((sum, cell) => sum + (cell.gridSpan ?? 1), gridBefore + gridAfter);
		}),
	);

/**
 * Accepts (keeps the current properties) or rejects (restores each snapshot) every property change
 * of `table` in place. A prior grid that no longer fits the cells is kept as it is now.
 */
export function resolveTablePropertyRevisions(table: Table, mode: 'accept' | 'reject'): void {
	if (mode === 'reject') {
		const prior = priorTableProperties(table.formatRevision);
		if (prior) assign(table, TABLE_PROPERTY_KEYS, prior);
		const grid = table.gridRevision && priorGrid(table.gridRevision);
		if (grid?.length && grid.length === gridColumns(table)) table.grid = grid;
	}
	delete table.formatRevision;
	delete table.gridRevision;
	table.rows.forEach((row, index) => {
		const properties = table.rowProperties?.[index];
		if (properties?.formatRevision || properties?.exceptionsRevision) {
			// A row Word records only through its exceptions had no row properties of its own before:
			// rejecting it clears them, as Word does.
			const prior =
				mode === 'reject' &&
				(properties.formatRevision ? priorRowProperties(properties.formatRevision) : {});
			if (prior) assign(properties, ROW_PROPERTY_KEYS, prior);
			const exceptions = mode === 'reject' && priorRowExceptions(properties.exceptionsRevision);
			if (exceptions) assign(properties, ['tableOverrides'], exceptions);
			delete properties.formatRevision;
			delete properties.exceptionsRevision;
		}
		for (const cell of row) {
			if (!cell.formatRevision) continue;
			const prior = mode === 'reject' && priorCellProperties(cell.formatRevision);
			if (prior) assign(cell, CELL_PROPERTY_KEYS, prior);
			delete cell.formatRevision;
		}
	});
}

/** Accepts or rejects a section's property change in place. */
export function resolveSectionPropertyRevision(
	section: SectionProperties,
	mode: 'accept' | 'reject',
): void {
	const prior = mode === 'reject' ? priorSectionProperties(section.formatRevision) : undefined;
	if (prior) assign(section, sectionKeys(prior), prior);
	delete section.formatRevision;
}
