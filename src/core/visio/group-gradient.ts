import { composeAffine, IDENTITY_AFFINE } from '../geometry/affine';
import { invertAffine } from '../geometry/affine-point';
import type { VisioGradientArea } from './gradient-area';
import type { VisioMatrix, VisioShape } from './model';
import { number, type Cells } from './sheet';
import { joinVisioBoxes, visioPathBox, type VisioBox } from './ui/path-box';

/** What a fill gradient spans instead of its own shape, and how the shape lies in there. */
export interface VisioGradientSpan {
	area: VisioGradientArea;
	turn: VisioMatrix;
}

/** A member whose fill gradient spans its group, until all members of that group are read. */
export interface WaitingGradient {
	toPage: VisioMatrix;
	/** Whether the gradient turns with the group, and does not keep its direction on the page. */
	turns: boolean;
	paint: (span: VisioGradientSpan) => void;
}

/** Whether the fill gradient of a member spans its group. A line gradient never does. */
export const usesGroupGradient = (cells: Cells): boolean =>
	number(cells, 'UseGroupGradient', 0) === 1;

/**
 * Spans the gradients that wait for this group over the outlines of all its members, as Visio 16 does
 * (`group-gradients-native.md`). Those without a fill count too; the size of the group does not.
 */
export function spanGroupGradients(
	group: VisioShape,
	toPage: VisioMatrix,
	waiting: readonly WaitingGradient[],
	/** Throws when the drawing takes too long: groups in groups each measure all their members. */
	checkTime: () => void,
): void {
	const back = waiting.length ? invertAffine(toPage) : undefined;
	if (!back) return;
	const area = (to: VisioMatrix): VisioGradientArea | undefined => {
		const box = outlineBox(group, to, checkTime);
		return box && { x: box[0], y: box[1], width: box[2] - box[0], height: box[3] - box[1] };
	};
	const inGroup = area(IDENTITY_AFFINE);
	const onPage = waiting.some(({ turns }) => !turns) ? area(toPage) : undefined;
	for (const member of waiting) {
		const spanned = member.turns ? inGroup : onPage;
		const turn = member.turns ? composeAffine(back, member.toPage) : member.toPage;
		if (spanned) member.paint({ area: spanned, turn });
	}
}

function outlineBox(
	shape: VisioShape,
	to: VisioMatrix,
	checkTime: () => void,
): VisioBox | undefined {
	let box: VisioBox | undefined;
	const add = (part: VisioBox | undefined) => {
		if (part) box = joinVisioBoxes(box, part);
	};
	for (const { path } of shape.geometry) {
		checkTime();
		add(visioPathBox(path, to));
	}
	for (const child of shape.children)
		add(outlineBox(child, composeAffine(to, child.transform), checkTime));
	return box;
}
