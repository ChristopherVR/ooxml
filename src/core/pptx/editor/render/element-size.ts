/**
 * A new size for an element, with the parts that go with it: the members of a group and the rows of
 * a table. Every other element is its frame.
 */
import type { GroupPptxElement, PptxElement } from '../../core/types';
import { tableRowsAtHeight } from './table-size';

/** One or both sides of an element, in px. */
export interface ElementSize {
	readonly width?: number | undefined;
	readonly height?: number | undefined;
}

type Side = 'width' | 'height';

/** Members keep their place in the group; text and lines keep their size, as in PowerPoint. */
function scaledMember(member: PptxElement, scaleX: number, scaleY: number): PptxElement {
	const next = {
		...member,
		x: member.x * scaleX,
		y: member.y * scaleY,
		width: member.width * scaleX,
		height: member.height * scaleY,
	};
	return next.type === 'group' && next.children
		? { ...next, children: next.children.map((child) => scaledMember(child, scaleX, scaleY)) }
		: next;
}

/**
 * The file keeps the members in units of the group (`a:chExt`), and the save reads those units
 * through the extent the group was loaded with. That extent moves along, or the file would scale
 * the members a second time.
 */
function groupParts(group: GroupPptxElement, size: ElementSize): Partial<GroupPptxElement> {
	const parts: Partial<GroupPptxElement> = {};
	const scale = { width: 1, height: 1 };
	for (const side of ['width', 'height'] satisfies Side[]) {
		const value = size[side];
		if (value === undefined || value === group[side] || !(group[side] > 0)) continue;
		scale[side] = value / group[side];
		const emu = group[`${side}Emu`];
		if (emu !== undefined) parts[`${side}Emu`] = Math.round(emu * scale[side]);
	}
	return !group.children || (scale.width === 1 && scale.height === 1)
		? parts
		: {
				...parts,
				children: group.children.map((child) => scaledMember(child, scale.width, scale.height)),
			};
}

/** The patch that gives `element` the sides of `size`. It keeps its top-left corner. */
export function elementSizePatch(element: PptxElement, size: ElementSize): Partial<PptxElement> {
	const frame: Partial<Record<Side, number>> = {};
	if (size.width !== undefined) frame.width = size.width;
	if (size.height !== undefined) frame.height = size.height;
	if (element.type === 'group') {
		return { ...frame, ...groupParts(element, size) };
	}
	const rows = element.type === 'table' && size.height && tableRowsAtHeight(element, size.height);
	return element.type === 'table' && rows && rows !== element.tableData?.rows
		? ({ ...frame, tableData: { ...element.tableData, rows } } as Partial<PptxElement>)
		: frame;
}
