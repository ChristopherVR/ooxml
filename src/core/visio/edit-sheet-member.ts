import { pageShapes } from './edit-instance-shape';
import { besides } from './edit-instance-besides';
import { instanceScope, localScope, type InstanceScope } from './edit-instance-scope';
import type { InstanceSheet } from './edit-instance-sheet';
import { sheetScope } from './edit-sheet-cells';
import type { MasterTemplate } from './edit-text-instance';
import { fail } from './package-common';
import { attribute } from './sheet';

export interface MemberScope extends InstanceScope {
	/** The top-level shape that holds the sheet; the sheet itself (`root`) may be inside it. */
	top: InstanceSheet;
	/** False when the group drawn on the page holds stencil shapes, which the scope leaves out. */
	whole: boolean;
}

/**
 * The sheets an edit of one cell reaches, `root` being the shape edited: a shape of the page, or
 * one at any depth in a group. A group is worked out as a whole, so whatever reads the cell of a
 * member, in the group or in another member, is recalculated with it.
 */
export async function memberScope(
	root: Element,
	shapeId: string,
	template: MasterTemplate,
	check: () => void,
): Promise<MemberScope> {
	let whole = true;
	const own = (shape: Element): InstanceScope => {
		const local = localScope(shape, check);
		whole = local.whole;
		return local;
	};
	const holds = (shape: Element) =>
		Array.from(shape.getElementsByTagName('Shape')).some((node) => {
			check();
			return attribute(node, 'ID') === shapeId;
		});
	const shapes = pageShapes(root);
	const holder = shapes.some((shape) => attribute(shape, 'ID') === shapeId)
		? undefined
		: shapes.find(holds);
	if (!holder) {
		const scope = await sheetScope(root, shapeId, template, own);
		return { ...scope, top: scope.root, whole };
	}
	const scope = holder.hasAttribute('Master')
		? await instanceScope(root, attribute(holder, 'ID') ?? '', template)
		: own(holder);
	const sheets = scope?.sheets.filter((sheet) => attribute(sheet.instance, 'ID') === shapeId) ?? [];
	if (sheets.length !== 1)
		fail(
			'UNSUPPORTED_INSTANCE_EDIT',
			'A stencil shape inside a group drawn on the page cannot be changed here.',
		);
	const read = await besides(scope!, root, template);
	return { ...read, root: sheets[0]!, top: scope!.root, whole };
}
