/**
 * Boxes for what Word's old EQ field can ask for and Office Math cannot say. `docx/layout`
 * translates an EQ instruction to a transient tree; these elements exist only in such trees and
 * are never written to a file. Their distances are points.
 */
import {
	emptyBox,
	overlay,
	placed,
	type Box,
	type LayoutContext,
	type MathStyle,
} from './omml-box';
import { child, ensureArray, val } from './omml-mathml-helpers';
import type { OmmlNode } from './omml-node';

const PX_PER_POINT = 96 / 72;

export const pointsOf = (node: OmmlNode, name: string): number =>
	(Number(val(child(node, name))) || 0) * PX_PER_POINT;

/** EQ `\s` and `\d`: content moved up or down, with room added above, below or before it. */
export function legacyMove(node: OmmlNode, style: MathStyle, ctx: LayoutContext): Box {
	const pr = child(node, 'm:legacyMovePr');
	const box = placed(ctx.layout(child(node, 'm:e'), style), 0, -pointsOf(pr, 'm:up'));
	box.ascent += pointsOf(pr, 'm:above');
	box.descent += pointsOf(pr, 'm:below');
	const space = pointsOf(pr, 'm:space');
	if (!space) return box;
	const result = emptyBox();
	result.width = space;
	if (space > 0 && pr['m:line'] !== undefined) {
		const y = style.size * 0.12;
		result.prims.push({
			kind: 'line',
			x1: 0,
			x2: space,
			y1: y,
			y2: y,
			width: Math.max(0.8, style.size * 0.05),
		});
		result.descent = y;
	}
	return result;
}

/** EQ `\o`: every operand on one baseline, drawn over the others. */
export function legacyOverstrike(node: OmmlNode, style: MathStyle, ctx: LayoutContext): Box {
	const align = val(child(child(node, 'm:legacyOverPr'), 'm:jc'));
	const boxes = ensureArray(node['m:e']).map((item) => ctx.layout(item, style));
	const width = Math.max(0, ...boxes.map((box) => box.width));
	const result = overlay(
		boxes.map((box) => ({
			box,
			x: align === 'left' ? 0 : (width - box.width) / (align === 'right' ? 1 : 2),
			y: 0,
		})),
	);
	result.width = width;
	return result;
}
