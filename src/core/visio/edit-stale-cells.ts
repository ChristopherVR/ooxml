import { executableCellFormula } from './cell-formula';
import { isConnectedGlueCell } from './edit-connector-glue';
import { closestShape, referenceNames } from './edit-cell-names';
import { analyzeVisioFormula } from './formula';
import { attribute } from './sheet';

// Cells an edit leaves with the value they had, because no formula engine here can work them out.
// The stencil writers keep them for Visio, which recalculates them when it opens the drawing; what
// they kept is remembered here and told with the result.

/** Cells by shape ID, by the name the formulas of the drawing know them by. */
type KeptCells = Map<string, Set<string>>;
const kept = new WeakMap<Element, KeptCells>();

/**
 * Remember that a cell of `shape`, its own or its master's, keeps its value. Keyed by the transaction's own copy of the page,
 * as `deferTextSize` is, so transactions never see each other's.
 */
export function keepStaleCell(shape: Element, cell: Element): void {
	const root = shape.ownerDocument?.documentElement;
	const id = attribute(shape, 'ID');
	if (!root || id === undefined) return;
	const shapes: KeptCells = kept.get(root) ?? new Map();
	shapes.set(id, (shapes.get(id) ?? new Set()).add(referenceNames(cell)[0]!));
	kept.set(root, shapes);
}

/** What a page or master kept, and the cells of it that take their value from it; forgotten once taken. */
export function takeStaleCells(
	root: Element,
	/** `page 3` or `master 4`, for the message. */
	where: string,
	check: () => void,
): { code: string; message: string }[] {
	const cells = kept.get(root);
	kept.delete(root);
	if (!cells) return [];
	const notices = [...cells].flatMap(([id, names]) =>
		[...names].map(
			(name) =>
				`Kept the cached value of ${name} on shape ${id} (${where}): its formula cannot be evaluated here, so the value may be out of date until Visio recalculates it.`,
		),
	);
	const known = new Set(
		[...cells].flatMap(([id, names]) => [...names].map((name) => key(id, name))),
	);
	const readers = pageReaders(root, check);
	// A set visits what is added to it while it is walked.
	for (const cell of known)
		for (const { id, names } of readers.get(cell) ?? []) {
			check();
			if (names.some((name) => known.has(key(id, name)))) continue;
			for (const name of names) known.add(key(id, name));
			notices.push(
				`Kept the cached value of ${names[0]} on shape ${id} (${where}): it follows a cell that cannot be evaluated here, so the value may be out of date until Visio recalculates it.`,
			);
		}
	return notices.map((message) => ({ code: 'FORMULA_STALE', message }));
}

const key = (id: string, name: string) => `${id}!${name.toLowerCase()}`;

/** The formulas written on the page, by the cells they name. */
function pageReaders(root: Element, check: () => void) {
	const readers = new Map<string, { id: string; names: string[] }[]>();
	const glue = new WeakMap<Element, ReadonlySet<string>>();
	for (const node of Array.from(root.getElementsByTagName('Cell'))) {
		check();
		const source = executableCellFormula(attribute(node, 'F'));
		const id = source && attribute(closestShape(node), 'ID');
		if (!source || id === undefined || isConnectedGlueCell(node, source, glue)) continue;
		try {
			for (const { cell, shapeId } of analyzeVisioFormula(source).references) {
				const read = key(shapeId ?? id, cell);
				if (!readers.has(read)) readers.set(read, []);
				readers.get(read)!.push({ id, names: referenceNames(node) });
			}
		} catch {
			// A formula that cannot be read is told of where it is met.
		}
	}
	return readers;
}
