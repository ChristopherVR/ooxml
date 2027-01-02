import { recalculateFollowers } from './edit-follow';
import { lookedUp } from './edit-follow-members';
import type { ChangedCells } from './edit-follow-page';
import { assertPartsFollow } from './edit-instance-checks';
import { effectiveNode, type InstanceCell } from './edit-instance-sheet';
import type { VisioSheetCellEdit } from './edit-sheet-cell';
import { plainSheetCell } from './edit-sheet-cell-text';
import { assertNumberCell, numericSheetCell } from './edit-sheet-cell-number';
import { commitSheetCells } from './edit-sheet-commit';
import { memberScope, type MemberScope } from './edit-sheet-member';
import type { MasterTemplate } from './edit-text-instance';
import { fail, VisioPackageError } from './package-common';
import { attribute, children } from './sheet';
import { VISIO_EVENT_CELLS } from './shape-sheet-names';

const PLACEMENT =
	/^(pin[xy]|locpin[xy]|width|height|angle|flip[xy]|begin[xy]|end[xy]|geometry\d+\.(?!no[a-z]+$).+)$/;

function assertEditable(scope: MemberScope, root: Element, cell: InstanceCell): void {
	const name = cell.names[0]!;
	assertNumberCell(cell);
	const sheet = scope.root;
	const placed = PLACEMENT.test(name);
	// The rest of the group, and lines glued inside it, do not follow a member yet.
	if (scope.top !== sheet && (placed || cell.section?.name === 'Connection'))
		fail(
			'EDIT_UNSUPPORTED_DEPENDENCY',
			'The shapes in a group are placed, sized and drawn on the drawing.',
		);
	if (!placed) return;
	const id = attribute(sheet.instance, 'ID');
	const objType = sheet.byName.get('objtype');
	const glued = children(root, 'Connects').some((list) =>
		children(list, 'Connect').some((item) => attribute(item, 'FromSheet') === id),
	);
	if (glued || Number(attribute(objType && effectiveNode(objType), 'V')) === 2)
		fail(
			'EDIT_UNSUPPORTED_DEPENDENCY',
			'A connector is routed from its ends: move them on the drawing.',
		);
	if (sheet.byName.has('user.msvstructuretype'))
		fail(
			'EDIT_UNSUPPORTED_DEPENDENCY',
			'Containers, lists and callouts are moved and sized on the drawing.',
		);
	if (name !== 'width' && name !== 'height') return;
	const local = !sheet.instance.hasAttribute('Master');
	try {
		if (!scope.whole) fail('UNSUPPORTED_INSTANCE_EDIT', 'The group holds stencil shapes.');
		assertPartsFollow(scope);
	} catch (error) {
		if (!local || !(error instanceof VisioPackageError)) throw error;
		fail(
			'UNSUPPORTED_INSTANCE_EDIT',
			'The shapes in this group keep their own size: resize the group on the drawing.',
		);
	}
}

/** An event nobody has set: Visio saves no cell for it, though its window shows one. */
function eventCell(cell: string): InstanceCell | undefined {
	const name = VISIO_EVENT_CELLS.find((event) => event.toLowerCase() === cell.toLowerCase());
	return name && { names: [name.toLowerCase()], name, relative: false };
}

/**
 * Type a value or a formula into a ShapeSheet cell. Text goes in quotes and a colour is
 * `RGB(r,g,b)` (`edit-sheet-cell-text.ts`). The shape may be inside a group, which is then worked
 * out as a whole. A formula reads cells of the same shape; whatever follows the cell is
 * recalculated by the same writer that moves a control handle. A guarded cell, one another sheet
 * reads, a formula this editor cannot evaluate and one that would read itself are refused with the
 * reason, and nothing is written.
 */
export async function applySheetCellEdit(
	roots: ReadonlyMap<string, Element>,
	edit: VisioSheetCellEdit,
	template: MasterTemplate,
	check: () => void,
): Promise<readonly string[]> {
	const root = roots.get(edit.pageId);
	if (!root) fail('EDIT_TARGET_NOT_FOUND', 'Page does not exist.');
	const scope = await memberScope(root, edit.shapeId, template, check);
	check();
	const cell =
		scope.root.byName.get(edit.cell.toLowerCase()) ??
		eventCell(edit.cell) ??
		fail('EDIT_TARGET_NOT_FOUND', 'The shape has no such ShapeSheet cell.');
	if (/^(user|prop)\.msv/.test(cell.names[0]!))
		fail('EDIT_PROTECTED_CELL', 'This cell tells Visio what the shape is and cannot be changed.');
	const plain = plainSheetCell(scope, cell, edit.formula);
	if (!plain) assertEditable(scope, root, cell);
	const write = plain ? { cell, value: 0, plain } : numericSheetCell(scope, cell, edit.formula);
	let changed!: ChangedCells;
	let followed = false;
	const pages = commitSheetCells(
		roots,
		edit.pageId,
		edit.shapeId,
		scope,
		[write],
		check,
		(cells, read) => {
			changed = cells;
			followed = read;
		},
	);
	if (!followed && !(await lookedUp(root, changed, template, check))) return pages;
	const settledShape = attribute((scope.top ?? scope.root).instance, 'ID')!;
	const followers = await recalculateFollowers(roots, edit.pageId, changed, template, check, {
		settledShape,
	});
	return [...new Set([...pages, ...followers])];
}
