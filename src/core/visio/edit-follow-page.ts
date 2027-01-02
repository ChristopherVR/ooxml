import { executableCellFormula } from './cell-formula';
import { relationTerms, isRelationshipsOnly } from './container-relationships';
import { isConnectedGlueCell } from './edit-connector-glue';
import { asksForSheet, followedFormula, PAGE_ID } from './edit-follow-lookups';
import { canonicalCell, namesCell } from './edit-formatting-lookups';
import { instanceScope, localScope, type InstanceScope } from './edit-instance-scope';
import { effectiveFormula, instanceSheet, type InstanceSheet } from './edit-instance-sheet';
import { visioRecalculationContext } from './edit-recalculate-context';
import type { MasterTemplate } from './edit-text-instance';
import { analyzeVisioFormula, parseVisioFormula, type VisioFormulaAst } from './formula';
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
	readonly ast: VisioFormulaAst | undefined;
	/** Taken from the master: a shape ID it names is the master's, except the one a lookup found. */
	readonly inherited: boolean;
}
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

const relationsOf = (shape: Element | undefined): string | undefined =>
	attribute(
		children(shape, 'Cell').find((cell) => attribute(cell, 'N') === 'Relationships'),
		'F',
	);

/** Reads the page `edited` was made on. */
export async function followPage(
	roots: ReadonlyMap<string, Element>,
	pageId: string,
	edited: ChangedCells,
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
	const sheetOf = (id: string): InstanceSheet | undefined => {
		const top = tops.get(id);
		const unit = top && units.get(attribute(top, 'ID')!);
		return unit?.scope.sheets.find((sheet) => attribute(sheet.instance, 'ID') === id);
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

	// The formulas written on the page that read another shape, or look one up.
	const glue = new WeakMap<Element, ReadonlySet<string>>();
	const found: {
		node: Element;
		shape: Element;
		text: string;
		lookup: boolean;
		inherited?: true;
	}[] = [];
	for (const node of Array.from(root.getElementsByTagName('*'))) {
		check();
		const text = executableCellFormula(attribute(node, 'F'));
		if (!text?.includes('!') || isConnectedGlueCell(node, text, glue)) continue;
		if (attribute(node, 'N') === 'Relationships' && isRelationshipsOnly(text)) continue;
		const shape = closestShape(node);
		if (shape && tops.has(attribute(shape, 'ID') ?? ''))
			found.push({ node, shape, text, lookup: /SHEETREF\s*\(/i.test(text) });
	}
	/** The shapes a shape is related to, two steps away: a lane, its list, the chart. */
	const relate = async (id: string) => {
		let next = [id];
		for (let step = 0; step < 3; step++) {
			const ids: string[] = [];
			for (const each of next) {
				const cell = (await load(each)) && topSheet(each)?.byName.get('relationships');
				for (const term of relationTerms(cell && effectiveFormula(cell)) ?? [])
					if (term.kind === 4 || term.kind === 5) ids.push(...term.ids);
			}
			next = ids;
		}
	};
	// Lookups a member inherits from its master stand nowhere on the page.
	const editedLists = [...edited.keys()].some((id) =>
		relationTerms(relationsOf(shapes.get(id)))?.some((term) => term.kind === 1 || term.kind === 2),
	);
	if (editedLists)
		for (const [id, top] of tops) {
			if (shapes.get(id) !== top || !top.hasAttribute('Master')) continue;
			if (!relationTerms(relationsOf(top))?.some(({ kind }) => kind === 4 || kind === 5)) continue;
			for (const cell of (await load(id))?.scope.root.cells ?? []) {
				const text = effectiveFormula(cell);
				const own = attribute(cell.local, 'F');
				if (text && (!own || own === 'Inh') && /SHEETREF\s*\(/i.test(text) && text.includes('!'))
					found.push({ node: cell.local ?? top, shape: top, text, lookup: true, inherited: true });
			}
		}
	const sources: Source[] = [];
	for (const { node, shape, text, lookup, inherited } of found) {
		check();
		const id = attribute(shape, 'ID')!;
		if (lookup) await relate(attribute(tops.get(id)!, 'ID')!);
		let ast: VisioFormulaAst | undefined;
		try {
			ast = parse(text, shape);
		} catch {
			// Judged by the names it holds.
		}
		sources.push({
			node,
			shape,
			unit: attribute(tops.get(id)!, 'ID')!,
			text,
			ast,
			inherited: !!inherited,
		});
	}
	const pageIdOf = (shapeId: string) =>
		shapeId.startsWith(PAGE_ID) ? shapeId.slice(PAGE_ID.length) : shapeId;
	const byUnit = new Map<string, Set<string>>();
	const byRead = new Map<string, { source: Source; cell: string }[]>();
	const vague: Source[] = [];
	for (const source of sources) {
		if (!source.ast || asksForSheet(source.ast)) vague.push(source);
		if (!source.ast) continue;
		for (const { shapeId, cell } of analyzeVisioFormula(source.ast).references) {
			check();
			if (shapeId === undefined || shapeId === PAGE_SHEET) continue;
			// A shape ID in a formula of the master is the master's, except the one a lookup found.
			if (source.inherited && !shapeId.startsWith(PAGE_ID)) continue;
			const id = pageIdOf(shapeId);
			if (!byUnit.has(source.unit)) byUnit.set(source.unit, new Set());
			byUnit.get(source.unit)!.add(id);
			if (tops.get(id) === tops.get(source.unit)) continue;
			if (!byRead.has(id)) byRead.set(id, []);
			byRead.get(id)!.push({ source, cell: canonicalCell(cell) });
		}
	}
	/** The sources that read one of `changed` on another shape than their own. */
	const readersOf = (changed: ChangedCells): Set<Source> => {
		const names = new Set([...changed.values()].flatMap((set) => [...set]));
		for (const { node, text } of vague) {
			check();
			if (namesCell(text, names))
				refuse(
					`A formula of another shape (${attribute(node, 'N') ?? 'a cell'}) may read this cell.`,
				);
		}
		const readers = new Set<Source>();
		for (const [id, set] of changed)
			for (const { source, cell } of byRead.get(id) ?? []) if (set.has(cell)) readers.add(source);
		return readers;
	};
	return {
		tops,
		load,
		parse,
		sheetOf: (shapeId: string) => sheetOf(pageIdOf(shapeId)),
		pageSheet,
		readersOf,
		/** The sheets of the page that the formulas of a top-level shape read. */
		readBy: (unit: Unit): Iterable<string> => byUnit.get(unit.id) ?? [],
	};
}
