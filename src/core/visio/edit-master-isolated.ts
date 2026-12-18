import type { VisioGeometryEdit } from './edit-commands';
import { executableCellFormula } from './cell-formula';
import { attribute } from './sheet';

/**
 * Text a formula needs to read beyond its own sheet: a sheet qualifier (`Sheet.5!`, `ThePage!`, a
 * returned sheet's `)!`, also inside a string an `INDIRECT` might read), or the transform event,
 * which follows the groups around the shape.
 */
const READS_OUTSIDE = /!|EventXFMod|INDIRECT/i;

/**
 * Finds the stencil instances no edit of `commands` can reach, so the master proof need not build
 * and walk their effective cells: neither the instance, a part of it nor a group around it is
 * edited, and no formula of its sheets, its master's or its styles reads another sheet. All its
 * formulas then read cells of sheets that stay as they are. Drawings made from stencils are mostly
 * such shapes, and they used to spend the whole proof budget.
 */
export function masterIsolation(commands: readonly VisioGeometryEdit[]) {
	const edited = new Set(
		commands.map((command) => JSON.stringify([command.pageId, command.shapeId])),
	);
	// Template and style cells are shared by the instances of a proof: each map is read once.
	const closed = new WeakMap<ReadonlyMap<string, Element>, boolean>();
	const readsItself = (cells: ReadonlyMap<string, Element>): boolean => {
		let result = closed.get(cells);
		if (result === undefined) {
			result = true;
			for (const node of cells.values()) {
				const formula = executableCellFormula(attribute(node, 'F'));
				if (formula && READS_OUTSIDE.test(formula)) {
					result = false;
					break;
				}
			}
			closed.set(cells, result);
		}
		return result;
	};
	return {
		readsItself,
		/** `locals`: the instance first, then every shape inside it. */
		untouched(pageId: string, locals: readonly Element[]): boolean {
			const isEdited = (shape: Element) =>
				edited.has(JSON.stringify([pageId, attribute(shape, 'ID')]));
			if (locals.some(isEdited)) return false;
			for (
				let parent = locals[0]?.parentNode?.parentNode;
				parent?.nodeType === 1 && (parent as Element).localName === 'Shape';
				parent = parent.parentNode?.parentNode
			)
				if (isEdited(parent as Element)) return false;
			return true;
		},
	};
}
