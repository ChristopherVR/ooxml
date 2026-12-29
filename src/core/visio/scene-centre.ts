import { composeAffine, IDENTITY_AFFINE } from '../geometry/affine';
import type { VisioMatrix, VisioShape, VisioText } from './model';
import { inchesPerUnit, startsScene } from './scene-3d';
import { scenePathPaint } from './scene-order';
import type { Point2 } from './solid-3d';
import { BASELINE, paragraphFrame } from './text-block';
import { designTextMeasurer } from './text-extent';
import { placeVisioLine } from './ui/line-parts';
import {
	joinVisioBoxes,
	moveVisioBox,
	padVisioBox,
	visioPathBox,
	type VisioBox,
} from './ui/path-box';
import { visioHidesMembers } from './visibility';

/** Measure one line without wrapping it a second time. Keep the box for more complex text. */
function labelBox(text: VisioText, flipX: boolean, flipY: boolean): VisioBox {
	const {
		width,
		height,
		margins: { top, bottom },
	} = text;
	const box: VisioBox = [0, 0, width, height];
	const run = text.runs[0];
	if (!run || text.runs.length !== 1 || text.vertical || text.paragraphs?.[1]) return box;
	const { paragraph, rtl, first, end } = paragraphFrame(text);
	// Check the entire run before trimming, so a trailing tab or line break cannot become a space.
	if (paragraph.bullet || /[^\x20-\x7e]/u.test(run.text)) return box;
	const letters = run.text.trimEnd();
	const advance = designTextMeasurer.width(letters, run);
	const room = end - first;
	if (advance === undefined || advance < 0 || advance > room) return box;
	const { horizontalAlign: align, lineSpacing } = paragraph;
	// Spaces can shift the letters but have no ink of their own. A single printable ASCII run
	// is one part, so the line placer can reuse its advance even for distributed alignment.
	const space = designTextMeasurer.width(' ', run) ?? 0;
	const [part] = placeVisioLine(
		{
			runs: [{ ...run, text: letters }],
			align,
			direction: paragraph.direction,
			last: true,
			left: rtl ? width - end : first,
			room,
			hanging: rtl ? Math.min(room - advance, (run.text.length - letters.length) * space) : 0,
		},
		() => advance,
	);
	if (!part) return box;
	const leading = (letters.length - letters.trimStart().length) * (space + part.letterSpacing);
	// Like renderText, counter-flip the letters about the text block's centre.
	const x = flipX ? width - part.x - part.width : part.x + leading;
	const line = lineSpacing.kind === 'exact' ? lineSpacing.value : lineSpacing.value * run.fontSize;
	const free = height - top - bottom - line;
	const baseline =
		top + free * { top: 0, middle: 0.5, bottom: 1 }[text.verticalAlign] + line * BASELINE;
	const ink = 0.65 * run.fontSize; // The letter height used for the renderer's text outlines.
	const y = flipY ? baseline - ink : height - baseline;
	return [x, y, x + part.width - leading, y + ink];
}

/**
 * The pivot of Visio's 3-D camera in the outer group's unturned frame. A member's geometry
 * can be hidden, smaller than its box, or moved after grouping. Layers and transparency do
 * not change the pivot (`scene-centre-native.md`). Only a group starting a scene measures its
 * subtree, so each path is visited once within the existing page limits.
 */
export function sceneCentre(
	group: VisioShape,
	world: VisioMatrix,
	flip = { x: !!group.flipX, y: !!group.flipY },
): Point2 | undefined {
	if (!startsScene(group)) return undefined;
	const unit = inchesPerUnit(world);
	let box: VisioBox | undefined;
	const add = (part: VisioBox) => {
		box = joinVisioBoxes(box, part);
	};
	const visit = (shape: VisioShape, m: VisioMatrix, flipX: boolean, flipY: boolean) => {
		if (visioHidesMembers(shape)) return;
		const { style, text } = shape;
		if (shape.groupDisplayMode !== 0) {
			for (const part of shape.geometry) {
				const paint = scenePathPaint(part, style);
				if (!paint) continue;
				const own = visioPathBox(part.path, m);
				// In the 180 degree control Visio shifts the other members by a full line weight.
				if (own) add(paint === 'stroke' ? padVisioBox(own, style.lineWidth / unit) : own);
			}
			if (shape.kind === 'foreign') add(moveVisioBox([0, 0, shape.width, shape.height], m));
			if (!text.hidden && text.plainText.trim())
				add(moveVisioBox(labelBox(text, flipX, flipY), composeAffine(m, text.transform)));
		}
		for (const child of shape.children)
			visit(
				child,
				composeAffine(m, child.transform),
				flipX !== !!child.flipX,
				flipY !== !!child.flipY,
			);
	};
	visit(group, IDENTITY_AFFINE, flip.x, flip.y);
	if (!box?.every(Number.isFinite)) return undefined;
	return { x: (box[0] + box[2]) / 2, y: (box[1] + box[3]) / 2 };
}
