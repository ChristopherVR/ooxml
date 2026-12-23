/** Groups: which shapes they hold, where those are on the slide, and making and ending groups. */
import type { GroupPptxElement, PptxElement } from '../../../index';
import { hasCapturedChildSpace } from '../../../core/core/runtime/group-xfrm-preservation';
import {
	groupElements,
	isTemplateElementId,
	makeStoreAwareId,
	ungroupElements,
} from '../../../core/utils/group-ops';
import { resolveXfrmEmu, setXfrmLength } from '../../../core/utils/xfrm-emu-resolution';
import { EMU_PER_PIXEL } from '../../../../units';
import { groupingRefusal } from '../../tools/group-rules';
import { PowerPointApiError, invalid } from '../errors';
import {
	allElements,
	checkMembers,
	resizedGroups,
	setSiblings,
	siblingsOf,
	type ShapeModel,
	type ShapeOwner,
} from './shapes';

type Length = 'x' | 'y' | 'width' | 'height';

/** A model rounds what it loads to whole pixels, and keeps beside it what the file says exactly. */
const exact = (element: PptxElement, key: Length) =>
	resolveXfrmEmu(element[key], element[`${key}Emu`], EMU_PER_PIXEL) / EMU_PER_PIXEL;

/** Where the inside of the groups around a shape starts on the slide. */
const originOf = (groups: readonly GroupPptxElement[], key: 'x' | 'y') =>
	groups.reduce((sum, group, depth) => sum + (depth === 0 ? exact(group, key) : group[key]), 0);

/** A length in pixels; a place is measured from the edge of the slide, also inside a group. */
export function lengthOf({ element, groups }: ShapeModel, key: Length): number {
	if (key === 'width' || key === 'height' || groups.length === 0) return exact(element, key);
	const px = originOf(groups, key) + element[key];
	return Math.round(px * EMU_PER_PIXEL) / EMU_PER_PIXEL;
}

export function setLength({ element, groups }: ShapeModel, key: Length, px: number): void {
	if (key === 'x' || key === 'y') setXfrmLength(element, key, px - originOf(groups, key));
	else resize(element, key, px);
	for (const group of [...groups].reverse()) refit(group);
}

function resize(element: PptxElement, key: 'width' | 'height', px: number): void {
	if (element.type === 'group') {
		if (hasCapturedChildSpace(element)) resizedGroups.add(element);
		else if (element[key] > 0) {
			// A group the batch made has no units of its own yet: its members change with it.
			const factor = px / element[key];
			for (const child of element.children) {
				child[key === 'width' ? 'x' : 'y'] *= factor;
				resize(child, key, exact(child, key) * factor);
			}
		}
	}
	setXfrmLength(element, key, px);
}

/** Fits a new group around its members again. Saving does that for the groups of the file. */
function refit(group: GroupPptxElement): void {
	if (hasCapturedChildSpace(group) || group.children.length === 0) return;
	for (const [at, size] of [
		['x', 'width'],
		['y', 'height'],
	] as const) {
		let from = Infinity;
		let to = -Infinity;
		for (const child of group.children) {
			from = Math.min(from, child[at]);
			to = Math.max(to, child[at] + exact(child, size));
		}
		for (const child of group.children) child[at] -= from;
		group[at] += from;
		group[size] = to - from;
	}
}

/** Groups shapes of a slide, layout or master, in the place of the lowest one. */
export function groupShapes(
	owner: ShapeOwner,
	members: readonly PptxElement[],
	shapeId: number,
): string {
	const refused = groupingRefusal(members);
	if (refused) throw invalid(refused);
	const source = members[0]?.id ?? '';
	const id = makeStoreAwareId(isTemplateElementId(source), source);
	const { elements } = groupElements(
		allElements(owner),
		members.map((member) => member.id),
		id,
	);
	const group = elements.find((element) => element.id === id);
	if (group?.type !== 'group' || group.children.length !== members.length)
		throw invalid('The shapes are not all on this slide');
	group.shapeId = String(shapeId);
	group.name = `Group ${shapeId - 1}`;
	setSiblings({ element: group, owner, groups: [] }, elements);
	return group.shapeId;
}

export function groupOf({ element }: ShapeModel): GroupPptxElement {
	if (element.type !== 'group')
		throw new PowerPointApiError('GeneralException', 'The shape is not a group');
	return element;
}

/** Puts the members of a group in its place, where they are seen now. */
export function ungroupShape(shape: ShapeModel): void {
	const group = groupOf(shape);
	checkMembers([group]);
	if (group.locks?.noGrouping) throw invalid('The group is locked against ungrouping');
	const siblings = shape.groups.length > 0 ? siblingsOf(shape) : allElements(shape.owner);
	setSiblings(shape, ungroupElements(siblings, group.id, []).elements);
}
