import { executableCellFormula } from './cell-formula';
import { cellUnit } from './edit-recalculate-types';
import { visioUnitSize } from './formula';
import { VisioPackage } from './package';
import { fail, VisioPackageError } from './package-common';
import { parseVsdxWithSheets } from './parser';
import { related, visioXml } from './parts';
import { rowReferenceNames } from './row-reference-names';
import { child, readSheet, type Cell, type Cells, type Sheet } from './sheet';
import { storedSheetElement } from './shape-sheet-list';
import {
	OTHER_CELLS,
	VISIO_EVENT_CELLS,
	VISIO_CELL_PLACES,
	VISIO_CELL_SECTIONS,
	VISIO_SECTION_TITLES,
} from './shape-sheet-names';

/**
 * Whose sheet to read: a shape on a page, the page itself, the document, a style sheet, or the
 * page or a shape of a master. Of a style and a master only the cells they store are shown.
 */
export type VisioShapeSheetTarget =
	| { pageId: string; shapeId: string }
	| { pageId: string }
	| { document: true }
	| { styleId: string }
	| { masterId: string; shapeId?: string };

export interface VisioShapeSheetCell {
	/** The cell's name in its row or section. */
	name: string;
	/** How a formula names the cell (`Geometry1.X2`). */
	reference: string;
	/** The Formulas view: the formula, or the constant with its unit. */
	formula: string;
	/** The Values view: the result in the cell's unit. */
	value: string;
	/** True when the value comes from the master or a style and is not local. */
	inherited: boolean;
	/** The saved error, when the formula failed. */
	error?: string;
}
export interface VisioShapeSheetRow {
	label: string;
	/** The geometry row type (`LineTo`), when it has one. */
	type?: string;
	cells: VisioShapeSheetCell[];
}
export interface VisioShapeSheetSection {
	title: string;
	/** Tells Geometry 1 from Geometry 2. */
	number?: number;
	/** Cells of the section itself. */
	cells: VisioShapeSheetCell[];
	rows: VisioShapeSheetRow[];
}
export interface VisioShapeSheet {
	sections: VisioShapeSheetSection[];
}

/** A sheet larger than this is refused instead of filling the window's memory. */
const MAX_CELLS = 50_000;

const rounded = (value: number, digits: number) => String(Number(value.toPrecision(digits)));
const numeric = (value: string) => value.trim() !== '' && Number.isFinite(Number(value));

/** Cached values are in inches and radians; the window shows them in the cell's own unit. */
function shown(cell: Cell, reference: string, relative: boolean, digits: number): string {
	const { value, unit } = cell;
	if (value === undefined) return '';
	if (unit === 'STR' || (!numeric(value) && !value.startsWith('#') && unit !== 'DATE'))
		return `"${value.replaceAll('"', '""')}"`;
	if (!numeric(value)) return value;
	if (unit === 'BOOL') return Number(value) ? 'TRUE' : 'FALSE';
	const size = unit === undefined ? undefined : visioUnitSize(unit);
	if (size && size.unit !== 'scalar')
		return `${rounded(Number(value) / size.size, digits)} ${size.name}`;
	const plain = cellUnit(reference, relative);
	if (plain === 'length') return `${rounded(Number(value), digits)} in`;
	if (plain === 'angle') return `${rounded((Number(value) * 180) / Math.PI, digits)} deg`;
	return rounded(Number(value), digits);
}

function sheetSections(
	effective: Sheet,
	own: Sheet | undefined,
	/** Show the events a shape can have although nobody has set them, as Visio does. */
	events = false,
): VisioShapeSheetSection[] {
	let budget = MAX_CELLS;
	const cellsOf = (
		cells: Cells,
		local: Cells | undefined,
		reference: (name: string) => string,
		relative = false,
	): VisioShapeSheetCell[] =>
		[...cells].map(([name, cell]) => {
			if (--budget < 0) fail('LIMIT_FORMULA_CELLS', 'This ShapeSheet has too many cells to show.');
			const source = local?.get(name);
			const full = reference(name);
			return {
				name,
				reference: full,
				formula:
					executableCellFormula(cell.inheritedFormula ?? cell.formula) ??
					shown(cell, full, relative, 12),
				value: cell.error ?? shown(cell, full, relative, 5),
				inherited: !source || source.formula === 'Inh',
				...(cell.error === undefined ? {} : { error: cell.error }),
			};
		});
	const top = new Map<string, VisioShapeSheetCell[]>();
	for (const cell of cellsOf(effective.cells, own?.cells, (name) => name)) {
		const title = VISIO_CELL_PLACES.get(cell.name)?.[0] ?? OTHER_CELLS;
		const list = top.get(title);
		if (list) list.push(cell);
		else top.set(title, [cell]);
	}
	if (events) {
		const list = top.get('Events') ?? [];
		const known = new Set(list.map((cell) => cell.name));
		for (const name of VISIO_EVENT_CELLS)
			if (!known.has(name))
				list.push({ name, reference: name, formula: '', value: '0', inherited: true });
		top.set('Events', list);
	}
	const order = (cell: VisioShapeSheetCell) => VISIO_CELL_PLACES.get(cell.name)?.[1] ?? 0;
	const sections: VisioShapeSheetSection[] = VISIO_CELL_SECTIONS.flatMap((title) => {
		const cells = top.get(title);
		return cells ? [{ title, cells: cells.sort((a, b) => order(a) - order(b)), rows: [] }] : [];
	});
	for (const [key, section] of effective.sections) {
		if (section.deleted) continue;
		const local = own?.sections.get(key);
		const geometry = section.name === 'Geometry';
		const number = Number(section.index) + 1;
		const prefix = geometry ? `Geometry${number}` : section.name;
		sections.push({
			title: Object.hasOwn(VISIO_SECTION_TITLES, section.name)
				? VISIO_SECTION_TITLES[section.name]!
				: section.name,
			...(geometry && Number.isFinite(number) ? { number } : {}),
			cells: cellsOf(section.cells, local?.cells, (name) => `${prefix}.${name}`),
			rows: [...section.rows].flatMap(([index, row]) => {
				if (row.deleted) return [];
				const ix = row.index === row.name ? undefined : row.index;
				const first = (name: string) =>
					rowReferenceNames(section.name, section.index, ix, row.name, name)[0] ?? name;
				return [
					{
						label: row.name ?? String(Number.isFinite(Number(row.index)) ? Number(row.index) : ''),
						...(row.type ? { type: row.type } : {}),
						cells: cellsOf(
							row.cells,
							local?.rows.get(index)?.cells,
							first,
							row.type.startsWith('Rel'),
						),
					},
				];
			}),
		});
	}
	return sections;
}

/** Read every section of one ShapeSheet, inherited cells included. Nothing of the file is kept. */
export async function readVisioShapeSheet(
	input: Uint8Array | ArrayBuffer,
	target: VisioShapeSheetTarget,
): Promise<VisioShapeSheet> {
	if ('document' in target) {
		const pkg = await VisioPackage.openReadOnly(input);
		const path = await related(pkg, '', 'document');
		const root = path && (await visioXml(pkg, path, 'VisioDocument'));
		const sheet = readSheet(root ? child(root, 'DocumentSheet') : undefined);
		return { sections: sheetSections(sheet, sheet) };
	}
	if ('styleId' in target || 'masterId' in target) {
		const pkg = await VisioPackage.openReadOnly(input);
		const sheet = readSheet(await storedSheetElement(pkg, target));
		return { sections: sheetSections(sheet, sheet) };
	}
	let found: VisioShapeSheetSection[] | undefined;
	const shapeId = 'shapeId' in target ? target.shapeId : undefined;
	await parseVsdxWithSheets(
		input,
		{ pages: [target.pageId] },
		(id, effective, own) => {
			if (id === shapeId) found ??= sheetSections(effective, own, shapeId !== undefined);
		},
		{ shapeId },
	);
	if (!found) throw new VisioPackageError('EDIT_TARGET_NOT_FOUND', 'The shape has no ShapeSheet.');
	return { sections: found };
}
