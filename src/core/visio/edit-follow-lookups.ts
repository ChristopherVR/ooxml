import {
	relationTerms,
	VISIO_RELATIONSHIP_LIST_MEMBER_OF,
	VISIO_RELATIONSHIP_LIST_MEMBERS,
	VISIO_RELATIONSHIP_MEMBER_OF,
	VISIO_RELATIONSHIP_MEMBERS,
} from './container-relationships';
import { effectiveFormula, effectiveNode, type InstanceSheet } from './edit-instance-sheet';
import type { VisioFormulaAst } from './formula';
import { attribute } from './sheet';

// Which shape `CONTAINERSHEETREF(...)!` and `LISTSHEETREF()!` find, as Visio 16 answers in
// `__fixtures__/cross-functional-native-lookups.vsdx`. Only what was recorded is answered.

/** The sheet of a top-level shape of the page, or nothing for a part of one or a missing shape. */
export type TopSheet = (id: string) => InstanceSheet | undefined;
/** A page shape ID in a rewritten formula, whatever numbers the other references count in. */
export const PAGE_ID = '@';

const NOTHING = null;
/** A shape ID, `null` when Visio finds no shape, `undefined` when that is not known here. */
type Found = string | null | undefined;

/** The one shape `sheet` belongs to in the way `kind` says, when that shape agrees (`back`). */
function belongsTo(id: string, kind: number, back: number, top: TopSheet): Found {
	const related = (from: string, wanted: number): string[] | undefined => {
		const cell = top(from)?.byName.get('relationships');
		const formula = cell && effectiveFormula(cell);
		if (!formula) return [];
		return relationTerms(formula)?.flatMap((term) => (term.kind === wanted ? term.ids : []));
	};
	const ids = related(id, kind);
	if (!ids || ids.length > 1) return undefined;
	if (!ids.length) return NOTHING;
	return related(ids[0]!, back)?.includes(id) ? ids[0] : undefined;
}
const listOf = (id: string, top: TopSheet) =>
	belongsTo(id, VISIO_RELATIONSHIP_LIST_MEMBER_OF, VISIO_RELATIONSHIP_LIST_MEMBERS, top);

function find(node: VisioFormulaAst | undefined, id: string, top: TopSheet): Found {
	if (node?.kind !== 'call') return undefined;
	if (node.name === 'LISTSHEETREF') return node.args.length ? undefined : listOf(id, top);
	if (node.name !== 'CONTAINERSHEETREF') return undefined;
	const args = [...node.args];
	let from: Found = id;
	// The container of a container was only recorded where there is none.
	const nested = args[0]?.kind === 'call' && args[0].name === 'CONTAINERSHEETREF';
	if (args[0]?.kind === 'call') from = find(args.shift(), id, top);
	const [index, category] = args;
	if (args.length > 2 || index?.kind !== 'number' || !Number.isInteger(index.value))
		return undefined;
	if (index.value < 1 || (category && (category.kind !== 'string' || category.omitted)))
		return undefined;
	if (typeof from !== 'string') return from;
	const container = belongsTo(from, VISIO_RELATIONSHIP_MEMBER_OF, VISIO_RELATIONSHIP_MEMBERS, top);
	if (typeof container !== 'string') return container;
	if (nested) return undefined;
	if (index.value > 1) return NOTHING;
	if (category?.kind !== 'string') return container;
	const cell = top(container)?.byName.get('user.msvshapecategories');
	const own = (attribute(cell && effectiveNode(cell), 'V') ?? '').split(';');
	if (own.includes(category.value)) return container;
	const same = (name: string) => name.trim().toLowerCase() === category.value.trim().toLowerCase();
	return own.some(same) ? undefined : NOTHING;
}

/**
 * `ast` as it is worked out: a lookup stands for the cell of the shape it finds, or for an error
 * when it finds none, `SETATREF` and `EVALCELL` for the cell they name and `THEMEGUARD` for its argument. A lookup
 * whose shape is not known stays. `id` is the page shape the formula belongs to.
 */
export function followedFormula(
	ast: VisioFormulaAst,
	id: string,
	/** A part of a stencil shape, which finds no container or list. */
	part: boolean,
	top: TopSheet,
): VisioFormulaAst {
	const walk = (node: VisioFormulaAst): VisioFormulaAst => {
		if (node.kind === 'unary') return { ...node, operand: walk(node.operand) };
		if (node.kind === 'binary') return { ...node, left: walk(node.left), right: walk(node.right) };
		if (node.kind !== 'call') return node;
		const [first, second] = node.args;
		if (node.name === 'THEMEGUARD' && node.args.length === 1) return walk(first!);
		if (node.name === 'SETATREF' && first?.kind === 'reference') return first;
		if (node.name === '_SHEETCELL' && second?.kind === 'string') {
			const found =
				part && find(first, '', () => undefined) !== undefined ? NOTHING : find(first, id, top);
			if (found === NOTHING) return { kind: 'call', name: 'NA', args: [] };
			if (found !== undefined)
				return {
					kind: 'reference',
					reference: { shapeId: `${PAGE_ID}${found}`, cell: second.value },
				};
			return node;
		}
		const args = node.args.map(walk);
		const cells = args.length > 0 && args.every(({ kind }) => kind === 'reference');
		// Without arguments for the formula of the cell this is the value of the cell.
		if (node.name === 'EVALCELL' && cells && args.length === 1) return args[0]!;
		// Always FALSE: it only says when to work the formula out again.
		if (node.name === 'DEPENDSON' && cells) return { kind: 'number', value: 0, unit: 'scalar' };
		return { ...node, args };
	};
	return walk(ast);
}

/** Whether a formula still asks for a sheet that could not be found here. */
export function asksForSheet(ast: VisioFormulaAst): boolean {
	if (ast.kind === 'unary') return asksForSheet(ast.operand);
	if (ast.kind === 'binary') return asksForSheet(ast.left) || asksForSheet(ast.right);
	return ast.kind === 'call' && (ast.name === '_SHEETCELL' || ast.args.some(asksForSheet));
}
