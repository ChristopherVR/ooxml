/**
 * What a reader misses in a laid-out diagram: the measure `computeDiagramMlElements` compares its two
 * layout engines by.
 *
 * @module smartart-readable-items
 */
import { turnedBounds } from '../../../geometry/turned-rect';
import type { PptxElement, PptxSmartArtNode } from '../types';
import type { DrawingBounds } from './smartart-decompose-dispatch';
import { smartArtElementTextFrame } from './smartart-element-style-label';

/** How far (pixels) words may reach past the diagram's frame: rounding, not a lost label. */
const FRAME_SLACK = 3;
/** Below this (pixels) no letter of a label can be read. */
const MIN_LABEL = { width: 12, height: 8 };

/** A label's own frame, measured along its words, and the upright box it covers once turned. */
interface LabelFrame {
	size: { width: number; height: number };
	box: DrawingBounds;
}

/**
 * Where the words of `element` are. A frame of their own carries its turn on the canvas; without
 * one they are drawn upright in the shape's box, whatever the shape's turn.
 */
function labelFrame(element: PptxElement): LabelFrame {
	const own = smartArtElementTextFrame(element);
	return own
		? { size: own, box: turnedBounds(own, own.rotation) }
		: { size: element, box: element };
}

/** Whether a label lies outside the diagram's frame or is too thin to hold a letter. */
function isLost({ size, box }: LabelFrame, frame: DrawingBounds): boolean {
	return (
		size.width < MIN_LABEL.width ||
		size.height < MIN_LABEL.height ||
		box.x < frame.x - FRAME_SLACK ||
		box.y < frame.y - FRAME_SLACK ||
		box.x + box.width > frame.x + frame.width + FRAME_SLACK ||
		box.y + box.height > frame.y + frame.height + FRAME_SLACK
	);
}

/**
 * How many labels `elements` has, and how many items lack their words or have them covered, cut off
 * by the frame or squeezed to a sliver.
 */
export function readableItems(
	elements: readonly PptxElement[],
	nodes: readonly PptxSmartArtNode[],
	frame: DrawingBounds,
): { labels: number; lost: number } {
	const labels = elements.flatMap((element) => {
		const text = element.type === 'shape' ? (element.text ?? '').trim() : '';
		return text ? [{ text, ...labelFrame(element) }] : [];
	});
	const shown = labels.map(({ text }) => text).join('\n');
	const missing = nodes.filter(({ text }) => text.trim() && !shown.includes(text.trim())).length;
	const unreadable = labels.filter(
		({ size, box }, index) =>
			isLost({ size, box }, frame) ||
			labels.slice(index + 1).some(({ box: other }) => {
				const overlap =
					Math.max(
						0,
						Math.min(box.x + box.width, other.x + other.width) - Math.max(box.x, other.x),
					) *
					Math.max(
						0,
						Math.min(box.y + box.height, other.y + other.height) - Math.max(box.y, other.y),
					);
				return overlap > 0.8 * Math.min(box.width * box.height, other.width * other.height);
			}),
	).length;
	return { labels: labels.length, lost: missing + unreadable };
}
