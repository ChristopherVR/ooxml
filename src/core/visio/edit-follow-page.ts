import { executableCellFormula } from './cell-formula';
import { isRelationshipsOnly } from './container-relationships';
import { isConnectedGlueCell } from './edit-connector-glue';
import { asksForSheet, followedFormula, PAGE_ID } from './edit-follow-lookups';
import { looksUp, mayName, pageLookups, type PageLookup } from './edit-follow-members';
import { canonicalCell } from './edit-formatting-lookups';
import { instanceScope, localScope, type InstanceScope } from './edit-instance-scope';
import { effectiveFormula, instanceSheet, type InstanceSheet } from './edit-instance-sheet';
import { visioRecalculationContext } from './edit-recalculate-context';
import type { MasterTemplate } from './edit-text-instance';
import { analyzeVisioFormula, parseVisioFormula, type VisioFormulaAst } from './formula';
import { framesBetween, readsOne, sheetsNamed, unnamedReads } from './formula-unnamed-reads';
import { fail } from './package-common';
import { attribute, children } from './sheet';

// The page an edit was made on, as the shapes that follow it see it (`edit-follow.ts`): its sheets,
// and the formulas written on it that read another shape.
/** Cells, by canonical name, that changed on a page, by shape ID. */
export type ChangedCells = Map<string, Set<string>>;

/** Shapes worked out in one edit. */
const MAX_UNITS = 2_000;
/** The page sheet, as the formulas of the page name it once they are read. */
export const PAGE_SHEET = `${PAGE_ID}page`;

/** A top-level shape with what is in it. */
export interface Unit {
	readonly id: string;
	readonly top: Element;
	readonly scope: InstanceScope;
	visits: number;
}
interface Source {
	readonly node: Element;
	readonly shape: Element;
	readonly unit: string;
	readonly text: string;
	/** Looks a sheet up through the containers and lists: what it reads is worked out when asked. */
	readonly lookup: boolean;
	/** The formula cannot be read, or asks for a sheet that is not known here. */
	readonly vague: boolean;
}
/** A formula that reads a changed cell of another shape. */
export type Reader = Pick<Source, 'node' | 'shape' | 'unit'>;
export const refuse = (why: string): never => fail('EDIT_UNSUPPORTED_DEPENDENCY', why);
const members = (shape: Element): Element[] =>
	children(shape, 'Shapes').flatMap((container) => children(container, 'Shape'));
export const closestShape = (node: Element): Element | undefined => {
	let parent = node.parentNode as Element | null;
	while (parent && parent.localName !== 'Shape') parent = parent.parentNode as Element | null;
	return parent ?? undefined;
};
/** Adds cells to `changed` by every name a formula or an edit gives them. */
export const addChanged = (changed: ChangedCells, id: string, names: Iterable<string>) => {
	const set = changed.get(id) ?? new Set<string>();
	for (const name of names) set.add(name.toLowerCase()).add(canonicalCell(name));
	changed.set(id, set);
};

/** Reads the page `edited` was made on. */
export async function followPage(
	roots: ReadonlyMap<string, Element>,
	pageId: string,
	template: MasterTemplate,
	check: () => void,
) {
	const root = roots.get(pageId)!;
	const tops = new Map<string, Element>();
	const shapes = new Map<string, Element>();
	const pending = members({ childNodes: root.childNodes } as unknown as Element).map(
		(node) => [node, node] as const,
	);
	for (const [node, top] of pending) {
		check();
		const id = attribute(node, 'ID');
		if (id === undefined || shapes.has(id)) fail('INVALID_SHAPE_ID', 'Shape IDs must be unique.');
		shapes.set(id, node);
		tops.set(id, top);
		for (const member of members(node)) pending.push([member, top]);
	}
	const units = new Map<string, Unit>();
	const load = async (shapeId: string): Promise<Unit | undefined> => {
		const top = tops.get(shapeId);
		if (!top) return undefined;
		const id = attribute(top, 'ID')!;
		let unit = units.get(id);
		if (!unit) {
			check();
			if (units.size >= MAX_UNITS) fail('LIMIT_FORMULA_CELLS', 'Too many shapes follow this edit.');
			const scope = top.hasAttribute('Master')
				? await instanceScope(root, id, template, 'EDIT_UNSUPPORTED_DEPENDENCY')
				: localScope(top, check);
			unit = { id, top, scope: scope!, visits: 0 };
			units.set(id, unit);
		}
		return unit;
	};
	const lookups = pageLookups(
		new Map([...shapes].filter(([id, shape]) => tops.get(id) === shape)),
		template,
		check,
	);
	/** A shape that is worked out, or the sheet of one that only answers a lookup. */
	const sheetOf = (id: string): InstanceSheet | undefined => {
		const top = tops.get(id);
		const unit = top && units.get(attribute(top, 'ID')!);
		return unit
			? unit.scope.sheets.find((sheet) => attribute(sheet.instance, 'ID') === id)
			: lookups.sheet(id);
	};
	const topSheet = (id: string) => (tops.get(id) === shapes.get(id) ? sheetOf(id) : undefined);
	const pageNode = visioRecalculationContext(roots)?.pageSheets.get(pageId);
	const pageSheet =
		pageNode &&
		instanceSheet(
			pageNode,
			pageNode.ownerDocument!.createElementNS(pageNode.namespaceURI, 'Shape'),
		);
	/** A formula of the page, read as it is worked out; throws for one that cannot be read. */
	const parse = (text: string, shape: Element): VisioFormulaAst => {
		const id = attribute(shape, 'ID')!;
		const plain = (node: VisioFormulaAst): VisioFormulaAst => {
			if (node.kind === 'unary') return { ...node, operand: plain(node.operand) };
			if (node.kind === 'binary')
				return { ...node, left: plain(node.left), right: plain(node.right) };
			if (node.kind === 'call') return { ...node, args: node.args.map(plain) };
			if (node.kind !== 'reference' || !(node.reference.sheet || node.reference.page)) return node;
			if (node.reference.sheet !== 'page' || node.reference.page !== undefined)
				throw new Error('Another page or the document');
			return { kind: 'reference', reference: { cell: node.reference.cell, shapeId: PAGE_SHEET } };
		};
		const part = shape.hasAttribute('MasterShape') || tops.get(id) !== shape;
		return plain(followedFormula(parseVisioFormula(text, { qualified: true }), id, part, topSheet));
	};

	const pageIdOf = (shapeId: string) =>
		shapeId.startsWith(PAGE_ID) ? shapeId.slice(PAGE_ID.length) : shapeId;
	// The formulas written on the page that read another shape, or look one up.
	const glue = new WeakMap<Element, ReadonlySet<string>>();
	const sources: Source[] = [];
	const byUnit = new Map<string, Set<string>>();
	const byRead = new Map<string, { source: Source; cell: string }[]>();
	/** What reads a shape without naming the cell. */
	const unnamedBy = new Map<string, { node: Element; reads: (cell: string) => boolean }[]>();
	const addUnnamed = (node: Element, text: string, shape: Element, top: Element) => {
		const unnamed = unnamedReads(text);
		if (!unnamed) return;
		const named = [...sheetsNamed(text)].flatMap((id) => shapes.get(id) ?? []);
		for (const sheet of framesBetween([...named, shape])) {
			const id = attribute(sheet, 'ID')!;
			// What a shape reads of itself is judged as it is worked out.
			if (tops.get(id) === top) continue;
			if (!unnamedBy.has(id)) unnamedBy.set(id, []);
			unnamedBy.get(id)!.push({
				node,
				reads: named.includes(sheet) ? unnamed.named : unnamed.around,
			});
		}
	};
	for (const node of Array.from(root.getElementsByTagName('*'))) {
		check();
		const text = executableCellFormula(attribute(node, 'F'));
		if (!text?.includes('!') || isConnectedGlueCell(node, text, glue)) continue;
		if (attribute(node, 'N') === 'Relationships' && isRelationshipsOnly(text)) continue;
		const shape = closestShape(node);
		const top = shape && tops.get(attribute(shape, 'ID') ?? '');
		if (!top) continue;
		const unit = attribute(top, 'ID')!;
		// A callout is never found here, so a formula that asks for one too is judged by its names.
		const lookup = looksUp(text) && !/\bCALLOUTTARGETREF\s*\(/i.test(text);
		let ast: VisioFormulaAst | undefined;
		try {
			ast = parse(text, shape);
		} catch {
			// Judged by the names it holds.
		}
		const source = { node, shape, unit, text, lookup, vague: !ast || asksForSheet(ast) };
		sources.push(source);
		addUnnamed(node, text, shape, top);
		for (const { shapeId, cell } of ast ? analyzeVisioFormula(ast).references : []) {
			if (shapeId === undefined || shapeId === PAGE_SHEET) continue;
			const id = pageIdOf(shapeId);
			if (!byUnit.has(unit)) byUnit.set(unit, new Set());
			byUnit.get(unit)!.add(id);
			if (tops.get(id) === top) continue;
			if (!byRead.has(id)) byRead.set(id, []);
			byRead.get(id)!.push({ source, cell: canonicalCell(cell) });
		}
	}
	const mayRead = (node: Element): never =>
		refuse(`A formula of another shape (${attribute(node, 'N') ?? 'a cell'}) may read this cell.`);
	/** The formulas that read one of `changed` on another shape than their own. */
	const readersOf = async (changed: ChangedCells): Promise<ReadonlySet<Reader>> => {
		const names = new Set([...changed.values()].flatMap((set) => [...set]));
		const members = lookups.membersOf(changed.keys());
		const readers = new Set<Reader>();
		const found: PageLookup[] = [...(await lookups.inherited(members, names))];
		for (const source of sources) {
			check();
			if (source.lookup ? !members.has(source.unit) : !source.vague) continue;
			if (!mayName(source.text, names)) continue;
			if (source.lookup) found.push(source);
			else mayRead(source.node);
		}
		for (const { node, shape, text } of found) {
			check();
			const unit = attribute(tops.get(attribute(shape, 'ID')!)!, 'ID')!;
			await lookups.relate(unit);
			let ast: VisioFormulaAst;
			try {
				ast = parse(text, shape);
			} catch {
				return mayRead(node);
			}
			if (asksForSheet(ast)) mayRead(node);
			// Only what a lookup found: a plain shape ID in a formula of the master is the master's.
			const unnamed = unnamedReads(text);
			for (const { shapeId, cell } of analyzeVisioFormula(ast).references) {
				if (!shapeId?.startsWith(PAGE_ID)) continue;
				const cells = changed.get(pageIdOf(shapeId));
				if (readsOne(unnamed?.named, cells)) mayRead(node);
				if (cells?.has(canonicalCell(cell))) readers.add({ node, shape, unit });
			}
		}
		for (const [id, set] of changed) {
			for (const { node, reads } of unnamedBy.get(id) ?? [])
				if (readsOne(reads, set)) mayRead(node);
			for (const { source, cell } of byRead.get(id) ?? []) if (set.has(cell)) readers.add(source);
		}
		return readers;
	};
	return {
		tops,
		load,
		parse,
		sheetOf: (shapeId: string) => sheetOf(pageIdOf(shapeId)),
		pageSheet,
		readersOf,
		/** Loads what the lookups of a top-level shape are answered from, before it is worked out. */
		relate: async ({ id, scope }: Unit): Promise<void> => {
			if (scope.root.cells.some((cell) => looksUp(effectiveFormula(cell))))
				await lookups.relate(id);
		},
		/** The sheets of the page that the formulas of a top-level shape read. */
		readBy: (unit: Unit): Iterable<string> => byUnit.get(unit.id) ?? [],
	};
}
