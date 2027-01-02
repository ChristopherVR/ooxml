import { executableCellFormula } from './cell-formula';
import type { FormattingInstance } from './edit-instance-format';
import { isThemeLookupFormula } from './edit-formatting-cell-admission';
import { namesCell } from './edit-formatting-lookups';
import { analyzeVisioFormula } from './formula';
import { masterCells, masterShapes } from './edit-master-index';
import { attribute } from './sheet';

interface Reader {
	readonly sheetId: string;
	readonly source: string;
}
/** The master's formulas that read another sheet, found once per master. */
const readers = new WeakMap<Element, readonly Reader[]>();
function crossReaders(root: Element, check: () => void): readonly Reader[] {
	let result = readers.get(root);
	if (!result) {
		const found: Reader[] = [];
		for (const sheet of masterShapes(root))
			for (const node of masterCells(sheet, check).values()) {
				const source = executableCellFormula(attribute(node, 'F'));
				if (source?.includes('!')) found.push({ sheetId: attribute(sheet, 'ID') ?? '', source });
			}
		readers.set(root, (result = found));
	}
	return result;
}

/**
 * Whether another sheet of the stencil instance may inherit a formula that reads a formatted cell of
 * this one: the page holds only the inherited value, which has to follow (`edit-follow.ts`). A
 * swimlane's parts copy its fill in some chart styles. Formulas written on the page itself are found
 * by `assertFormattingDependencies`.
 */
export function partsFollow(
	target: FormattingInstance,
	changed: Iterable<string>,
	check: () => void,
): boolean {
	const masterRoot = target.template.ownerDocument?.documentElement;
	const editedId = attribute(target.template, 'ID');
	if (!masterRoot || editedId === undefined) return false;
	const names = new Set([...changed].map((name) => name.toLowerCase()));
	return crossReaders(masterRoot, check).some(
		(reader) => reader.sheetId !== editedId && namesCell(reader.source, names),
	);
}

/** Whether the part works this cell out from other cells, and another part may read it. */
export function worksOutForParts(
	target: FormattingInstance,
	name: string,
	cell: Element | undefined,
	check: () => void,
): boolean {
	const formula = executableCellFormula(attribute(cell, 'F'));
	if (!formula || isThemeLookupFormula(formula)) return false;
	const { references, dynamic } = analyzeVisioFormula(formula, { qualified: true });
	return (!!references.length || dynamic) && partsFollow(target, [name], check);
}
