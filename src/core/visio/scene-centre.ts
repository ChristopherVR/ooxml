import { composeAffine, IDENTITY_AFFINE } from '../geometry/affine';
import type { VisioMatrix, VisioShape, VisioText } from './model';
import { inchesPerUnit, startsScene } from './scene-3d';
import type { Point2 } from './solid-3d';
import { designTextMeasurer } from './text-extent';
import {
	joinVisioBoxes,
	moveVisioBox,
	padVisioBox,
	visioPathBox,
	type VisioBox,
} from './ui/path-box';
import { visioHidesMembers } from './visibility';

/** A label contributes the width of its letters. Keep the box for text we cannot measure here. */
function labelBox(text: VisioText): VisioBox {
	const {
		width,
		height,
		margins: { left, right, top, bottom },
	} = text;
	const run = text.runs[0];
	if (!run || text.runs.length !== 1 || text.vertical) return [0, 0, width, height];
	const span = designTextMeasurer.width(run.text, run);
	const room = width - left - right;
	if (span === undefined || span < 0 || span > room) return [0, 0, width, height];
	const x =
		left + (room - span) * { left: 0, center: 0.5, right: 1, justify: 0 }[text.horizontalAlign];
	const y =
		bottom +
		(height - top - bottom - run.fontSize) * { bottom: 0, middle: 0.5, top: 1 }[text.verticalAlign];
	return [x, y, x + span, y + run.fontSize];
}

/**
 * The pivot of Visio's 3-D camera in the outer group's unturned frame. A member's geometry
 * can be hidden, smaller than its box, or moved after grouping. Layers and transparency do
 * not change the pivot (`scene-centre-native.md`). Only a group starting a scene measures its
 * subtree, so each path is visited once within the existing page limits.
 */
export function sceneCentre(group: VisioShape, world: VisioMatrix): Point2 | undefined {
	if (!startsScene(group)) return undefined;
	const unit = inchesPerUnit(world);
	let box: VisioBox | undefined;
	const add = (part: VisioBox) => {
		box = joinVisioBoxes(box, part);
	};
	const visit = (shape: VisioShape, m: VisioMatrix) => {
		if (visioHidesMembers(shape)) return;
		const { style, text } = shape;
		if (shape.groupDisplayMode !== 0) {
			for (const part of shape.geometry) {
				const stroke = part.stroke && style.linePattern !== 0;
				if (!stroke && !(part.fill && style.fill !== 'none')) continue;
				const own = visioPathBox(part.path, m);
				// In the 180 degree control Visio shifts the other members by a full line weight.
				if (own) add(stroke ? padVisioBox(own, style.lineWidth / unit) : own);
			}
			if (shape.kind === 'foreign') add(moveVisioBox([0, 0, shape.width, shape.height], m));
			if (!text.hidden && text.plainText)
				add(moveVisioBox(labelBox(text), composeAffine(m, text.transform)));
		}
		for (const child of shape.children) visit(child, composeAffine(m, child.transform));
	};
	visit(group, IDENTITY_AFFINE);
	if (!box?.every(Number.isFinite)) return undefined;
	return { x: (box[0] + box[2]) / 2, y: (box[1] + box[3]) / 2 };
}
