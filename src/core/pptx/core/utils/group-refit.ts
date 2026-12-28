/**
 * A group that lost members, as PowerPoint leaves it: its frame wraps the members that stay, which
 * do not move, and a group left with one member gives way to it. Measured in PowerPoint through COM
 * (`GroupItems(n).Delete`): the frame is the bounding box of the members' unrotated boxes, a turned
 * group keeps the members where they are seen, and the last member takes the group's turn.
 *
 * @module group-refit
 */
import { EMU_PER_PIXEL } from '../../../units';
import { hasCapturedChildSpace } from '../core/runtime/group-xfrm-preservation';
import type { GroupPptxElement, PptxElement } from '../types';
import { exactLength, ungroupElements } from './group-ops';

/**
 * The members' extent along one axis, in pixels from the group's corner and, for a group with a
 * child space, in its units: the file's own numbers for a member that did not move since it was
 * loaded, so that the space and every member keep them.
 */
function span(children: readonly PptxElement[], group: GroupPptxElement, axis: 'x' | 'y') {
	const size = axis === 'x' ? 'width' : 'height';
	if (!hasCapturedChildSpace(group)) {
		const start = Math.min(...children.map((child) => child[axis]));
		const length = Math.max(...children.map((child) => child[axis] + child[size])) - start;
		return { start, length, childStart: 0, childLength: 0 };
	}
	const origin = axis === 'x' ? group.chOffXEmu! : group.chOffYEmu!;
	const units =
		(axis === 'x' ? group.chExtWidthEmu! : group.chExtHeightEmu!) / exactLength(group, size);
	// Loaded pixels are whole ones, so a file number within one pixel of them still stands.
	const exact = (stored: number | undefined, computed: number) =>
		stored !== undefined && Math.abs(stored - computed) <= Math.abs(units)
			? stored
			: Math.round(computed);
	const boxes = children.map((child) => {
		const from = exact(child[`${axis}Emu`], origin + child[axis] * units);
		return { from, to: from + exact(child[`${size}Emu`], child[size] * units) };
	});
	const childStart = Math.min(...boxes.map(({ from }) => from));
	const childLength = Math.max(...boxes.map(({ to }) => to)) - childStart;
	return {
		start: (childStart - origin) / units,
		length: childLength / units,
		childStart,
		childLength,
	};
}

/** `group` with `children`, the members that stay of it; undefined when none stay. */
export function refitGroup(
	group: GroupPptxElement,
	children: readonly PptxElement[],
): PptxElement | undefined {
	const [first] = children;
	if (!first) return undefined;
	if (children.length === 1) {
		return ungroupElements([{ ...group, children: [first] }], group.id, [first.id]).elements[0];
	}
	const horizontal = span(children, group, 'x');
	const vertical = span(children, group, 'y');
	const [left, width] = [horizontal.start, horizontal.length];
	const [top, height] = [vertical.start, vertical.length];
	const [oldX, oldY] = [exactLength(group, 'x'), exactLength(group, 'y')];
	const [oldWidth, oldHeight] = [exactLength(group, 'width'), exactLength(group, 'height')];
	const unchanged =
		Math.abs(left) < 0.5 &&
		Math.abs(top) < 0.5 &&
		Math.abs(width - oldWidth) < 0.5 &&
		Math.abs(height - oldHeight) < 0.5;
	if (unchanged || !(oldWidth > 0 && oldHeight > 0)) {
		return { ...group, children: [...children] };
	}

	// A group flips and turns about the middle of its box, so the new middle goes through both.
	const fromMiddleX = (left + width / 2 - oldWidth / 2) * (group.flipHorizontal ? -1 : 1);
	const fromMiddleY = (top + height / 2 - oldHeight / 2) * (group.flipVertical ? -1 : 1);
	const angle = ((group.rotation ?? 0) * Math.PI) / 180;
	const [cos, sin] = [Math.cos(angle), Math.sin(angle)];
	const x = oldX + oldWidth / 2 + fromMiddleX * cos - fromMiddleY * sin - width / 2;
	const y = oldY + oldHeight / 2 + fromMiddleX * sin + fromMiddleY * cos - height / 2;

	const fitted: GroupPptxElement = {
		...group,
		x,
		y,
		width,
		height,
		children: children.map((child) => ({ ...child, x: child.x - left, y: child.y - top })),
	};
	if (hasCapturedChildSpace(group)) {
		// The child space moves with the frame, so that each member keeps the numbers of the file.
		fitted.chOffXEmu = horizontal.childStart;
		fitted.chOffYEmu = vertical.childStart;
		fitted.chExtWidthEmu = horizontal.childLength;
		fitted.chExtHeightEmu = vertical.childLength;
	}
	// The group's own lengths are in the units of what it sits in, which `widthEmu` tells.
	const unitX = (group.widthEmu ?? oldWidth * EMU_PER_PIXEL) / oldWidth;
	const unitY = (group.heightEmu ?? oldHeight * EMU_PER_PIXEL) / oldHeight;
	if (group.xEmu !== undefined) fitted.xEmu = Math.round(group.xEmu + (x - oldX) * unitX);
	if (group.yEmu !== undefined) fitted.yEmu = Math.round(group.yEmu + (y - oldY) * unitY);
	if (group.widthEmu !== undefined) fitted.widthEmu = Math.round(width * unitX);
	if (group.heightEmu !== undefined) fitted.heightEmu = Math.round(height * unitY);
	return fitted;
}
