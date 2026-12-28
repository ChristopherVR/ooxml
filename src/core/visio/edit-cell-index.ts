import { attribute, VISIO_LEGACY_NS, VISIO_NS } from './sheet';
import { fail } from './package-common';
import { shapeDataFormulaSection } from './cell-formula';
import { DEFAULT_SHAPE_CELLS } from './edit-recalculate-stored';
import { cellUnit, type IndexedCell } from './edit-recalculate-types';

/** One sheet of a page as the index knows it: its element, and what holds for each of its cells. */
export interface IndexedSheet {
	node: Element;
	pageId: string;
	shapeId: string;
	unsafe: boolean;
	/** The cells of this sheet are only read. */
	inputOnly?: boolean;
	stored?: 'pages' | 'document';
	/** A group the local group-resize path has proven. */
	localGroup?: boolean;
	/** A cell of this sheet no edit reaches is a plain input (`VisioRecalculationOptions.follow`). */
	follow?: boolean;
}
/** One cell element of a sheet with the name formulas read it by. */
export interface NamedCell {
	node: Element;
	cell: string;
	/** In a row of relative geometry, whose coordinates have no unit. */
	relative: boolean;
	/** In a deleted row or section. */
	deleted: boolean;
}

const isVisioEl = (node: ChildNode): node is Element =>
	[VISIO_NS, VISIO_LEGACY_NS].includes((node as Element).namespaceURI!);

const isDeleted = (node: Element) => /^(1|true)$/.test(attribute(node, 'Del') ?? '');

/** Every cell of a sheet, sections and named rows included, in document order. */
export function forEachSheetCell(sheet: Element, visit: (cell: NamedCell) => void): void {
	for (let cur = sheet.firstChild; cur; cur = cur.nextSibling) {
		if (!isVisioEl(cur)) continue;
		if (cur.localName === 'Cell') {
			visit({ node: cur, cell: attribute(cur, 'N') ?? '', relative: false, deleted: false });
		} else if (cur.localName === 'Section') {
			// VSDX stores Shape Data as Property; ShapeSheet formulas address it as Prop.
			const name = shapeDataFormulaSection(attribute(cur, 'N') ?? '');
			const prefix =
				name === 'Geometry' ? `Geometry${Number(attribute(cur, 'IX') ?? '0') + 1}` : name;
			const deleted = isDeleted(cur);
			const indexedRow =
				name === 'Geometry' || name === 'Controls' || name === 'Scratch' || name === 'Connection';
			const namedValueSection = name === 'User' || name === 'Prop';
			for (let sCur = cur.firstChild; sCur; sCur = sCur.nextSibling) {
				if (!isVisioEl(sCur)) continue;
				if (sCur.localName === 'Cell') {
					const cell = `${prefix}.${attribute(sCur, 'N') ?? ''}`;
					visit({ node: sCur, cell, relative: false, deleted });
				} else if (sCur.localName === 'Row') {
					const rowName = attribute(sCur, 'N');
					const ix = attribute(sCur, 'IX') ?? '0';
					const rowDeleted = deleted || isDeleted(sCur);
					const relative = (attribute(sCur, 'T') ?? '').startsWith('Rel');
					const rowLabel = rowName ?? ix;
					// Visio's own masters name their connection points and save them without IX.
					const byName = rowName !== undefined && !sCur.hasAttribute('IX');
					for (let rCur = sCur.firstChild; rCur; rCur = rCur.nextSibling) {
						if (!isVisioEl(rCur) || rCur.localName !== 'Cell') continue;
						const n = attribute(rCur, 'N') ?? '';
						const cell =
							indexedRow && !byName
								? `${prefix}.${n}${ix}`
								: n === 'Value' && namedValueSection
									? `${prefix}.${rowLabel}`
									: `${prefix}.${rowLabel}.${n}`;
						visit({ node: rCur, cell, relative, deleted: rowDeleted });
					}
				}
			}
		}
	}
}

/** The index entry of a cell before its formula, if it has one that counts, is read. */
export const plainCell = (
	{ pageId, shapeId, unsafe, localGroup, follow }: IndexedSheet,
	{ node, cell, relative, deleted }: NamedCell,
): IndexedCell => ({
	pageId,
	shapeId,
	cell,
	node,
	unsafe: unsafe || deleted || attribute(node, 'F') === 'Inh',
	...(localGroup && !deleted ? { localGroup: true as const } : {}),
	...(follow && unsafe && !deleted && attribute(node, 'F') !== 'Inh' ? { fixedInput: true } : {}),
	dependencies: [],
	unit: cellUnit(cell, relative),
});

interface SheetEntry extends IndexedSheet {
	/** Its place among the sheets, in the order they were added. */
	order: number;
	/** Every cell by its lower-case name, made when the first of them is asked for. */
	cells?: Map<string, IndexedCell>;
}

/**
 * The ShapeSheet cells of the pages an edit works on, by key. Only the cells whose formula was read
 * are kept from the start: they are the ones that can depend on an edited cell. The others, nine of
 * ten in most drawings, are made the first time a cell of their sheet is asked for, so an index
 * costs what the edit reaches and not what the drawing holds.
 */
export class VisioCellIndex implements Iterable<[string, IndexedCell]> {
	readonly #sheets = new Map<string, SheetEntry[]>();
	readonly #reading = new Map<string, IndexedCell>();
	/** The names of the sheet being added, to find a name that is used twice. */
	#names = new Set<string>();
	#prefix: string | undefined;
	#order = 0;
	#size = 0;
	constructor(private readonly maxCells: number) {}

	/** The cells of all sheets, also those not made yet. */
	get size(): number {
		return this.#size;
	}
	#count(): void {
		if (++this.#size > this.maxCells)
			fail(
				'LIMIT_FORMULA_CELLS',
				`This drawing is too large to edit: an edit follows at most ${this.maxCells} ShapeSheet cells.`,
			);
	}
	/**
	 * Adds a sheet. `read` gets each of its cells and returns the entry of one whose formula
	 * counts. The sheets that share a key (the page's) have to follow each other.
	 */
	addSheet(sheet: IndexedSheet, read: (cell: NamedCell) => IndexedCell | undefined): void {
		const prefix = `${sheet.pageId}\0${sheet.shapeId}\0`;
		if (prefix !== this.#prefix) {
			this.#prefix = prefix;
			this.#names = new Set();
		}
		const names = this.#names;
		const entries = this.#sheets.get(prefix) ?? [];
		if (!entries.length) this.#sheets.set(prefix, entries);
		entries.push({ ...sheet, order: this.#order++ });
		forEachSheetCell(sheet.node, (cell) => {
			const name = cell.cell.toLowerCase();
			const item = read(cell);
			if (names.has(name)) fail('EDIT_AMBIGUOUS_CELL', 'Duplicate local ShapeSheet cell.');
			names.add(name);
			this.#count();
			if (item) this.#reading.set(prefix + name, item);
		});
		if (sheet.shapeId)
			for (const { cellLower } of DEFAULT_SHAPE_CELLS) if (!names.has(cellLower)) this.#count();
	}
	#cellsOf(prefix: string, entry: SheetEntry): Map<string, IndexedCell> {
		if (entry.cells) return entry.cells;
		const cells = new Map<string, IndexedCell>();
		forEachSheetCell(entry.node, (cell) => {
			const name = cell.cell.toLowerCase();
			cells.set(name, this.#reading.get(prefix + name) ?? plainCell(entry, cell));
		});
		const { pageId, shapeId, unsafe } = entry;
		if (shapeId)
			for (const { cell, cellLower, dimLower, formula } of DEFAULT_SHAPE_CELLS)
				if (!cells.has(cellLower))
					cells.set(cellLower, {
						pageId,
						shapeId,
						cell,
						unsafe,
						unit: 'length',
						dependencies: [prefix + dimLower],
						formula,
					});
		return cells;
	}
	/** The sheets with the key of `id`, and what follows it: the lower-case name of the cell. */
	#place(id: string): { prefix: string; name: string; entries: readonly SheetEntry[] } {
		const end = id.indexOf('\0', id.indexOf('\0') + 1) + 1;
		const prefix = id.slice(0, end);
		return { prefix, name: id.slice(end), entries: this.#sheets.get(prefix) ?? [] };
	}
	get(id: string): IndexedCell | undefined {
		const known = this.#reading.get(id);
		if (known) return known;
		const { prefix, name, entries } = this.#place(id);
		for (const entry of entries) {
			entry.cells ??= this.#cellsOf(prefix, entry);
			const found = entry.cells.get(name);
			if (found) return found;
		}
		return undefined;
	}
	has(id: string): boolean {
		return this.get(id) !== undefined;
	}
	/** Puts another entry in the place of one the index has. */
	replace(id: string, item: IndexedCell): void {
		if (this.#reading.has(id)) this.#reading.set(id, item);
		const { name, entries } = this.#place(id);
		for (const { cells } of entries) if (cells?.has(name)) cells.set(name, item);
	}
	/** The cells whose formula was read, in document order: all that can depend on another sheet. */
	reading(): ReadonlyMap<string, IndexedCell> {
		return this.#reading;
	}
	/** Every cell in document order. What was not asked for before is made and not kept. */
	*[Symbol.iterator](): Iterator<[string, IndexedCell]> {
		for (const [prefix, entries] of this.#sheets)
			for (const entry of entries)
				for (const [name, item] of this.#cellsOf(prefix, entry)) yield [prefix + name, item];
	}
	/**
	 * What reads each cell: a lookup of the cells whose formula names `id`, in document order. A
	 * size cell also has the sizing cells the shape leaves to their defaults (`LocPinX` and the like).
	 */
	readers(): (id: string) => readonly string[] {
		const named = new Map<string, string[]>();
		for (const [id, { dependencies }] of this.#reading)
			for (const dependency of dependencies) {
				const readers = named.get(dependency);
				if (readers) readers.push(id);
				else named.set(dependency, [id]);
			}
		return (id) => {
			const readers = named.get(id) ?? [];
			const { prefix, name, entries } = this.#place(id);
			const own = DEFAULT_SHAPE_CELLS.filter(
				({ cellLower, dimLower }) => dimLower === name && !this.get(prefix + cellLower)?.node,
			);
			const sheet = entries[0];
			if (!own.length || !sheet?.shapeId) return readers;
			const before = readers.filter((id) => this.#place(id).entries[0]!.order <= sheet.order);
			return [
				...before,
				...own.map(({ cellLower }) => prefix + cellLower),
				...readers.slice(before.length),
			];
		};
	}
}
