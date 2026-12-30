import type { VisioForeignVector } from './foreign-vector';
import type { VisioDiagnostic, VisioEmbeddedObject, VisioImage, VisioOleObject } from './model';
import { metadata, metadataAttributes } from './metadata';

export const VISIO_NS = 'http://schemas.microsoft.com/office/visio/2012/main';
export const VISIO_LEGACY_NS = 'http://schemas.microsoft.com/office/visio/2011/1/core';
export const isVisioElement = (node: ChildNode): node is Element =>
	node.nodeType === 1 &&
	((node as Element).namespaceURI === VISIO_NS ||
		(node as Element).namespaceURI === VISIO_LEGACY_NS);
/** What follows the sections of a shape, the Data texts included, in either order Visio files have. */
const AFTER_SECTIONS = ['Text', 'Data1', 'Data2', 'Data3', 'ForeignData', 'Shapes'];

/** Where a new last section of a shape goes: before its texts and members. */
export const afterSections = (shape: Element): Element | null =>
	(Array.from(shape.childNodes).find(
		(node) => node.nodeType === 1 && AFTER_SECTIONS.includes((node as Element).localName),
	) as Element | undefined) ?? null;

export function children(node: Element | undefined, name: string): Element[] {
	if (!node) return [];
	const result: Element[] = [];
	const list = node.childNodes;
	for (let i = 0; i < list.length; i++) {
		const cur = list[i]!;
		if (isVisioElement(cur) && cur.localName === name) result.push(cur);
	}
	return result;
}
export function child(node: Element | undefined, name: string): Element | undefined {
	if (!node) return undefined;
	for (const cur of node.childNodes) {
		if (isVisioElement(cur) && cur.localName === name) return cur;
	}
	return undefined;
}
export const attribute = (node: Element | undefined, name: string): string | undefined =>
	node?.getAttribute(name) ?? undefined;
export const yes = (value: string | undefined) => value === '1' || value === 'true';
export interface Cell {
	value?: string;
	formula?: string;
	/** For a cached value marked `Inh`: the formula of the master or style it was computed with. */
	inheritedFormula?: string;
	unit?: string;
	error?: string;
}
export type Cells = Map<string, Cell>;
export interface Row {
	index: string;
	name?: string;
	type: string;
	cells: Cells;
	deleted: boolean;
}
export interface Section {
	name: string;
	index: string;
	cells: Cells;
	rows: Map<string, Row>;
	deleted: boolean;
}
export interface Sheet {
	cells: Cells;
	sections: Map<string, Section>;
}
export interface RawShape extends Sheet {
	id: string;
	attributes: Map<string, string>;
	text?: Element;
	/**
	 * The text of the master, when the shape has its own text or its own fields for the text of the
	 * master. Then it is `text` as well.
	 */
	masterText?: Element;
	/** The rows of `Field` that the shape has a value of its own for, when it has a `masterText`. */
	ownFields?: ReadonlySet<string>;
	/** The Data1, Data2 and Data3 texts by their number. */
	data?: Readonly<Record<string, string>>;
	children: RawShape[];
	foreign: boolean;
	foreignData?: Element;
	image?: VisioImage;
	embeddedObject?: VisioEmbeddedObject;
	oleObject?: VisioOleObject;
	foreignVector?: VisioForeignVector;
	/** A notice already says why its picture is not drawn. */
	leftOut?: true;
	deleted: boolean;
}
export type Report = (code: string, message: string, context?: Partial<VisioDiagnostic>) => void;
/**
 * The text in a cell, which is its value where `V` is empty or missing: Visio saves a value with line
 * breaks or tabs there (`cell-text-native.md`). White space around child elements is only layout.
 */
export function cellText(cell: Element): string {
	let text = '';
	let nested = false;
	for (const node of cell.childNodes) {
		// The read-only XML tree keeps text and CDATA as strings.
		if (typeof node === 'string') text += node;
		else if (node.nodeType === 3 || node.nodeType === 4) text += node.nodeValue ?? '';
		else if (node.nodeType === 1) nested = true;
	}
	return nested && !text.trim() ? '' : text;
}
function addCell(cells: Cells, cell: Element): void {
	const saved = attribute(cell, 'V');
	const value = saved || cellText(cell) || saved;
	const formula = attribute(cell, 'F');
	const unit = attribute(cell, 'U');
	const error = attribute(cell, 'E');
	if (unit !== undefined) metadata(unit, 128, 'Cell unit');
	if (error !== undefined) metadata(error, 1024, 'Cell error');
	const name = metadata(attribute(cell, 'N') ?? '', 256, 'Cell name');
	if (value !== undefined) {
		if (name === 'Font' || name === 'BulletFont') metadata(value, 1024, 'Font name');
		else if (name === 'Name' || name === 'NameUniv' || name === 'BulletStr')
			metadata(value, 4096, 'Display label');
		else if (name === 'LayerMember') metadata(value, 8192, 'Cached layer membership');
	}
	const entry: Cell = {};
	if (value !== undefined) entry.value = value;
	if (formula !== undefined) entry.formula = formula;
	if (unit !== undefined) entry.unit = unit;
	if (error !== undefined) entry.error = error;
	cells.set(name, entry);
}
export function readCells(node: Element): Cells {
	const cells: Cells = new Map();
	for (const cur of node.childNodes) {
		if (isVisioElement(cur) && cur.localName === 'Cell') addCell(cells, cur);
	}
	return cells;
}
function readSection(section: Element): [string, Section] {
	const name = metadata(attribute(section, 'N') ?? '', 256, 'Section name');
	const index = metadata(attribute(section, 'IX') ?? '0', 256, 'Section index');
	const sectionCells: Cells = new Map();
	const rows = new Map<string, Row>();
	for (const cur of section.childNodes) {
		if (!isVisioElement(cur)) continue;
		if (cur.localName === 'Cell') {
			addCell(sectionCells, cur);
		} else if (cur.localName === 'Row') {
			const rowName = attribute(cur, 'N');
			if (rowName !== undefined) metadata(rowName, 256, 'Row name');
			const rowIndex = metadata(attribute(cur, 'IX') ?? rowName ?? '0', 256, 'Row index');
			rows.set(rowIndex, {
				index: rowIndex,
				...(rowName === undefined ? {} : { name: rowName }),
				type: metadata(attribute(cur, 'T') ?? '', 128, 'Geometry row type'),
				cells: readCells(cur),
				deleted: yes(attribute(cur, 'Del')),
			});
		}
	}
	return [
		`${name}:${index}`,
		{
			name,
			index,
			cells: sectionCells,
			rows,
			deleted: yes(attribute(section, 'Del')),
		},
	];
}
export function readSheet(node: Element | undefined): Sheet {
	if (!node) return { cells: new Map(), sections: new Map() };
	const cells: Cells = new Map();
	const sections = new Map<string, Section>();
	for (const cur of node.childNodes) {
		if (!isVisioElement(cur)) continue;
		if (cur.localName === 'Cell') {
			addCell(cells, cur);
		} else if (cur.localName === 'Section') {
			const [key, value] = readSection(cur);
			sections.set(key, value);
		}
	}
	return { cells, sections };
}
/** Read all the shapes in a container, or just the outer shapes needed for a cell lookup. */
export function readShapeElements(nodes: Iterable<ChildNode>): RawShape[] {
	const shapes: RawShape[] = [];
	for (const cur of nodes) {
		if (!isVisioElement(cur) || cur.localName !== 'Shape') continue;
		const cells: Cells = new Map();
		const sections = new Map<string, Section>();
		let text: Element | undefined;
		let foreignData: Element | undefined;
		let childShapesContainer: Element | undefined;
		let data: Record<string, string> | undefined;
		for (const sCur of cur.childNodes) {
			if (!isVisioElement(sCur)) continue;
			const local = sCur.localName;
			if (local === 'Cell') {
				addCell(cells, sCur);
			} else if (local === 'Section') {
				const [key, value] = readSection(sCur);
				sections.set(key, value);
			} else if (local === 'Text' && text === undefined) {
				text = sCur;
			} else if (local === 'Data1' || local === 'Data2' || local === 'Data3') {
				(data ??= {})[local[4]!] ??= sCur.textContent ?? '';
			} else if (local === 'ForeignData' && foreignData === undefined) {
				foreignData = sCur;
			} else if (local === 'Shapes' && childShapesContainer === undefined) {
				childShapesContainer = sCur;
			}
		}
		shapes.push({
			cells,
			sections,
			id: metadata(attribute(cur, 'ID') ?? '', 256, 'Shape ID'),
			attributes: metadataAttributes(cur),
			...(text ? { text } : {}),
			...(data ? { data } : {}),
			children: childShapesContainer ? readShapeElements(childShapesContainer.childNodes) : [],
			foreign: !!foreignData,
			...(foreignData ? { foreignData } : {}),
			deleted: yes(attribute(cur, 'Del')),
		});
	}
	return shapes;
}
export function readShapes(node: Element | undefined): RawShape[] {
	const container = child(node, 'Shapes');
	return container ? readShapeElements(container.childNodes) : [];
}
export function mergeCells(base: Cells, local: Cells, field = false): Cells {
	const result = new Map(base);
	for (const [key, value] of local) {
		if (value.formula === 'Inh' && value.value === undefined && value.error === undefined) continue;
		const from = base.get(key);
		// Visio writes the unit of a field's own value also when it is the master's: without, it has none.
		const unitless = field && key === 'Value' && value.value !== undefined;
		const unit = value.unit ?? (unitless ? undefined : from?.unit);
		const formula = value.formula === 'Inh' ? (from?.inheritedFormula ?? from?.formula) : undefined;
		result.set(key, {
			...value,
			...(unit === undefined ? {} : { unit }),
			...(formula === undefined || formula === 'Inh' ? {} : { inheritedFormula: formula }),
		});
	}
	return result;
}
const NEW_TEXT_ROWS: Readonly<Record<string, Cells>> = {
	Character: new Map([
		['Font', { value: 'Calibri' }],
		['Size', { value: String(12 / 72) }],
	]),
	Paragraph: new Map([['HorzAlign', { value: '0' }]]),
};
/**
 * What a text row has that no master or style knows: a row after the first takes nothing from row
 * zero. Visio 16 reads a cell it leaves out as zero, and draws that as here (`partial-formats-native.md`).
 */
const newTextRow = (section: string, index: string): Cells =>
	(index === '0' ? undefined : NEW_TEXT_ROWS[section]) ?? new Map();
export function mergeSheets(base: Sheet, local: Sheet): Sheet {
	const sections = new Map(base.sections);
	for (const [key, section] of local.sections) {
		if (section.deleted) {
			sections.delete(key);
			continue;
		}
		const previous = sections.get(key);
		const rows = new Map(previous?.rows);
		for (const [index, row] of section.rows) {
			if (row.deleted) {
				rows.delete(index);
				continue;
			}
			const old = previous?.rows.get(index);
			rows.set(index, {
				...row,
				...(row.name === undefined && old?.name !== undefined ? { name: old.name } : {}),
				type: row.type || old?.type || '',
				cells: mergeCells(
					old?.cells ?? newTextRow(section.name, index),
					row.cells,
					section.name === 'Field',
				),
			});
		}
		sections.set(key, {
			...section,
			cells: mergeCells(previous?.cells ?? new Map(), section.cells),
			rows,
		});
	}
	return { cells: mergeCells(base.cells, local.cells), sections };
}
/** Only numeric cached results are used. Formula text is never evaluated. */
export function number(cells: Cells, name: string, fallback: number, report?: Report): number {
	const cell = cells.get(name);
	if (!cell) return fallback;
	const raw = cell.value?.trim();
	if (raw && raw.length <= 128 && /^[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:e[+-]?\d+)?$/i.test(raw)) {
		const value = Number(raw);
		if (Number.isFinite(value) && Math.abs(value) <= 1e9) return value;
	}
	report?.(
		'missing-cached-value',
		`Cell ${name} has no usable cached numeric value; a default was used.`,
	);
	return fallback;
}
export const sectionRows = (sheet: Sheet, name: string) =>
	[...sheet.sections.values()]
		.filter((s) => s.name === name && !s.deleted)
		.flatMap((s) => [...s.rows.values()].filter((r) => !r.deleted));
export const emptySheet = (): Sheet => ({ cells: new Map(), sections: new Map() });
/** E is the current formula error; V remains the last valid saved value. */
export function reportCachedErrors(sheet: Sheet, report: Report): void {
	const visit = (cells: Cells) => {
		for (const [name, cell] of cells) {
			if (cell.error !== undefined)
				report(
					'cached-cell-error',
					`Cell ${name} records a formula error; only its last valid cached value is available.`,
				);
		}
	};
	visit(sheet.cells);
	for (const section of sheet.sections.values()) {
		visit(section.cells);
		for (const row of section.rows.values()) visit(row.cells);
	}
}
