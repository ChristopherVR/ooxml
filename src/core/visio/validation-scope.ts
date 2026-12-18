import { relationTerms } from './container-relationships';
import type { VisioConnection, VisioDocument } from './model';
import { parseVsdxWithSheets } from './parser';
import { visitSheetCells } from './sheet-lookup';
import { decodeVisioPlainText } from './plain-text';
import { number, sectionRows, type Cell, type RawShape, type Sheet } from './sheet';
import type { VisioPackageLimits } from './package-common';

/** ShapeSheet cells a check keeps for its rules, as many as the cell lookup of one page. */
const MAX_RULE_CELLS = 250_000;
/** Longer text is not handed to the text functions. */
const MAX_RULE_TEXT = 8192;

/** A foreground page, with what the rules read of it. */
export interface RulePage {
	id: string;
	name: string;
	nameU?: string;
	/** Its place among the foreground pages, from 1. */
	number: number;
	cells: Map<string, Cell>;
	/** Layer row index to its names: the local one, and the universal one when it differs. */
	layers: Map<string, string[]>;
	shapes: Map<string, RuleShape>;
	/** The shapes a check looks at: all but the members of a group that only selects as a whole. */
	targets: RuleShape[];
	connections: VisioConnection[];
}
export interface RuleShape {
	id: string;
	page: RulePage;
	parent?: RuleShape;
	/** Written on the page, so an issue can name it; false for a part only the master has. */
	saved: boolean;
	type: string;
	oneD: boolean;
	/** The ShapeSheet User.msvStructureType, '' for none; undefined when it cannot be read. */
	structure: string | undefined;
	/** ObjType, 0 when the shape has none. */
	objType: number;
	/** The text as Visio gives it; undefined for text known only not to be blank. */
	text: string | undefined | null;
	attributes: ReadonlyMap<string, string>;
	layerMember: Cell | undefined;
	categories: Cell | undefined;
	relationships: Cell | undefined;
	/** Formulas of the pin that read another sheet: a 2-D shape glued to something. */
	follows: string[];
	/** Cells the rules name, by lower-case reference. An empty cell is a row without a value. */
	cells: Map<string, Cell>;
	/** A Shape Data or User row has no name, so a missing name proves nothing. */
	unnamedRows: boolean;
}
export interface RuleScope {
	pages: RulePage[];
	document: VisioDocument;
	/** False when the drawing has more of the cells the rules read than a check keeps. */
	cellsComplete: boolean;
}

/** Plain text: `undefined` when it has fields, several paragraphs or special characters. */
function shapeText(node: Element | undefined): RuleShape['text'] {
	if (!node) return '';
	const marks = Array.from(node.childNodes).filter((part): part is Element => part.nodeType === 1);
	const field = marks.some((mark) => mark.localName === 'fld');
	if (marks.some((mark) => mark.localName !== 'fld' && mark.childNodes.length)) return null;
	const plain = node.textContent ?? '';
	const text = decodeVisioPlainText(plain.replace(/\r\n/g, '\n'));
	if (!field && text.length <= MAX_RULE_TEXT && /^[^\p{C}\p{Zl}\p{Zp}]*$/u.test(text)) return text;
	return /[\p{L}\p{N}\p{P}\p{S}]/u.test(text) ? undefined : null;
}

/** The last dimension or pin formulas that place a 2-D shape by another one. */
const FOLLOWERS = ['PinX', 'PinY', 'Angle'];

function ruleShape(
	id: string,
	page: RulePage,
	sheet: Sheet,
	source: { shape: RawShape; own: RawShape },
	parent: RuleShape | undefined,
): RuleShape {
	const user = new Map(sectionRows(sheet, 'User').map((row) => [row.name, row.cells.get('Value')]));
	const structure = user.get('msvStructureType');
	return {
		id,
		page,
		...(parent ? { parent } : {}),
		saved: !id.includes(':master:'),
		type: source.shape.attributes.get('Type') ?? 'Shape',
		oneD:
			number(sheet.cells, 'OneD', 0) !== 0 ||
			(sheet.cells.has('BeginX') && sheet.cells.has('EndX')),
		structure: !user.has('msvStructureType')
			? ''
			: structure?.error === undefined
				? structure?.value
				: undefined,
		objType: number(sheet.cells, 'ObjType', 0),
		text: shapeText(source.shape.text),
		attributes: source.own.attributes,
		layerMember: sheet.cells.get('LayerMember'),
		categories: user.has('msvShapeCategories') ? (user.get('msvShapeCategories') ?? {}) : undefined,
		relationships: sheet.cells.get('Relationships'),
		follows: FOLLOWERS.flatMap((name) => {
			const formula = sheet.cells.get(name)?.formula;
			return formula?.includes('!') ? [formula] : [];
		}),
		cells: new Map(),
		unnamedRows: ['User', 'Property'].some((name) =>
			sectionRows(sheet, name).some((row) => row.name === undefined),
		),
	};
}

/**
 * Reads what rules need of every foreground page in one bounded read of the drawing: the named
 * cells (`wanted`, lower case), and each shape's structure, layers, text and relationships.
 */
export async function readRuleScope(
	input: Uint8Array | ArrayBuffer,
	wanted: ReadonlySet<string>,
	limits?: Partial<VisioPackageLimits>,
): Promise<RuleScope> {
	const visited: RulePage[] = [];
	let cellCount = 0,
		cellsComplete = true;
	const collect = (into: Map<string, Cell>, sheet: Sheet) => {
		if (wanted.size)
			visitSheetCells(sheet, undefined, (cells, _local, names) => {
				for (const [key, cell] of cells)
					for (const alias of names(key)) {
						const name = alias.toLowerCase();
						if (!wanted.has(name)) continue;
						if (++cellCount > MAX_RULE_CELLS) cellsComplete = false;
						else into.set(name, cell);
					}
			});
		for (const [section, prefix] of [
			['User', 'user'],
			['Property', 'prop'],
		] as const)
			for (const row of sectionRows(sheet, section)) {
				const name = `${prefix}.${row.name?.toLowerCase()}`;
				for (const alias of [name, `${name}.value`])
					if (wanted.has(alias) && !into.has(alias)) into.set(alias, {});
			}
	};
	const parents = new Map<string, RuleShape>();
	const inClosedGroup = new Set<string>();
	const document = await parseVsdxWithSheets(
		input,
		limits ? { limits } : {},
		(id, sheet, _local, source) => {
			if (id === undefined) {
				parents.clear();
				inClosedGroup.clear();
				const page: RulePage = {
					id: '',
					name: '',
					number: 0,
					cells: new Map(),
					layers: new Map(
						sectionRows(sheet, 'Layer').map((row) => {
							const names = [row.cells.get('Name')?.value, row.cells.get('NameUniv')?.value];
							return [row.index, [...new Set(names.filter((name) => name !== undefined))]];
						}),
					),
					shapes: new Map(),
					targets: [],
					connections: [],
				};
				visited.push(page);
				collect(page.cells, sheet);
				return;
			}
			const page = visited.at(-1)!;
			const parent = parents.get(id);
			const shape = ruleShape(id, page, sheet, source!, parent);
			collect(shape.cells, sheet);
			page.shapes.set(id, shape);
			for (const member of source!.shape.children) parents.set(member.id, shape);
			// SelectMode 0 selects the group only: Visio then checks the group and not its members.
			const closed = number(sheet.cells, 'SelectMode', 1) === 0;
			const skipped = inClosedGroup.has(id);
			if (!skipped) page.targets.push(shape);
			if (closed || skipped)
				for (const member of source!.shape.children) inClosedGroup.add(member.id);
		},
	);
	let pageNumber = 0;
	const pages = visited.filter((page, index) => {
		const read = document.pages[index]!;
		if (read.isBackground) return false;
		page.id = read.id;
		page.name = read.name;
		if (read.nameU !== undefined) page.nameU = read.nameU;
		page.number = ++pageNumber;
		page.connections = read.connectors;
		return true;
	});
	return { pages, document, cellsComplete };
}

const relations = new WeakMap<RuleShape, ReadonlyMap<number, ReadonlySet<string>> | null>();
const NO_SHEETS: ReadonlySet<string> = new Set();
/** Related sheets of one kind in a shape's Relationships cell; undefined when it says more. */
export function relatedSheets(shape: RuleShape, kind: number): ReadonlySet<string> | undefined {
	let kinds: ReadonlyMap<number, ReadonlySet<string>> | null | undefined = relations.get(shape);
	if (kinds === undefined) {
		const cell = shape.relationships;
		const formula = cell?.formula;
		const terms = formula ? relationTerms(formula) : [];
		const read = new Map<number, Set<string>>();
		for (const term of terms ?? []) {
			let ids = read.get(term.kind);
			if (!ids) read.set(term.kind, (ids = new Set()));
			for (const id of term.ids) ids.add(id);
		}
		kinds = cell?.error !== undefined || !terms ? null : read;
		relations.set(shape, kinds);
	}
	return kinds ? (kinds.get(kind) ?? NO_SHEETS) : undefined;
}
