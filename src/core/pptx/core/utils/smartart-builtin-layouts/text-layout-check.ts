/**
 * Test support: what is wrong with a laid-out diagram, as a reader would see it. Every item must be
 * drawn once, inside the frame, large enough to read and not under another shape.
 */
import type { PptxSmartArtDrawingShape } from '../../types';

interface Box {
	x: number;
	y: number;
	width: number;
	height: number;
}

/** 8 points, in pixels: the smallest label a 640 by 360 diagram may have. */
const MIN_FONT_PX = 10.6;

/** The upright box around a turned shape. */
function outline(shape: PptxSmartArtDrawingShape): Box {
	const angle = ((shape.rotation ?? 0) * Math.PI) / 180;
	const [sin, cos] = [Math.abs(Math.sin(angle)), Math.abs(Math.cos(angle))];
	const width = shape.width * cos + shape.height * sin;
	const height = shape.width * sin + shape.height * cos;
	return {
		x: shape.x + (shape.width - width) / 2,
		y: shape.y + (shape.height - height) / 2,
		width,
		height,
	};
}

const labelBox = (shape: PptxSmartArtDrawingShape): Box =>
	shape.textFrameX === undefined
		? shape
		: {
				x: shape.textFrameX,
				y: shape.textFrameY!,
				width: shape.textFrameWidth!,
				height: shape.textFrameHeight!,
			};

function overlap(a: Box, b: Box): { width: number; height: number } {
	return {
		width: Math.min(a.x + a.width, b.x + b.width) - Math.max(a.x, b.x),
		height: Math.min(a.y + a.height, b.y + b.height) - Math.max(a.y, b.y),
	};
}

/** The part of `shape` its geometry surely paints: a round or pointed one leaves its corners. */
function painted(shape: PptxSmartArtDrawingShape): Box | undefined {
	// The wedges of a pie share one box; only their angles tell them apart.
	if (shape.fillNone || shape.shapeType === 'pie') return undefined;
	const box = outline(shape);
	const type = shape.shapeType ?? '';
	const share = /triangle/iu.test(type)
		? 0.3
		: /ellipse|arc|tear|donut|chord/iu.test(type)
			? 0.15
			: 0;
	return {
		x: box.x + box.width * share,
		y: box.y + box.height * share,
		width: box.width * (1 - 2 * share),
		height: box.height * (1 - 2 * share),
	};
}

/** The faults of `shapes` as short notes; empty when `items` read well in a `frame`-sized box. */
export function diagramFaults(
	shapes: readonly PptxSmartArtDrawingShape[],
	items: readonly string[],
	frame: { width: number; height: number },
): string[] {
	const faults: string[] = [];
	const labels: Array<{ text: string; box: Box }> = [];
	shapes.forEach((shape, index) => {
		const { x, y, width, height } = outline(shape);
		if (x < -3 || y < -3 || x + width > frame.width + 3 || y + height > frame.height + 3)
			faults.push('outside the frame');
		const text = shape.text?.trim();
		if (!text) return;
		const box = labelBox(shape);
		const size = shape.fontSize ?? 0;
		const lines = text.split('\n');
		const longest = Math.max(...text.split(/\s+/u).map((word) => word.length));
		labels.push({ text, box });
		if (size < MIN_FONT_PX) faults.push(`tiny words: ${text}`);
		if (box.width < 20 || box.height < 8) faults.push(`sliver: ${text}`);
		if (longest * size * 0.42 > box.width + 2 || lines.length * size * 1.05 > box.height + 2)
			faults.push(`words cut off: ${text}`);
		// The words are drawn upright, so a turned shape only holds them in a box of their own.
		if ((shape.rotation ?? 0) % 180 !== 0 && box === shape) faults.push(`turned: ${text}`);
		const wide = Math.min(box.width, size * 3);
		const high = Math.min(box.height, lines.length * size * 1.2);
		const words = {
			x: box.x + (box.width - wide) / 2,
			y: box.y + (box.height - high) / 2,
			width: wide,
			height: high,
		};
		const covers = (other: Box | undefined): boolean => {
			const shared = other && overlap(words, other);
			return Boolean(shared && shared.width > 3 && shared.height > 3);
		};
		if (shapes.slice(index + 1).some((other) => covers(painted(other))))
			faults.push(`covered: ${text}`);
	});
	const drawn = labels.flatMap(({ text }) => text.split('\n').map((line) => line.trim()));
	for (const item of items) {
		const times = drawn.filter((line) => line === item).length;
		if (times !== 1) faults.push(`drawn ${times} times: ${item}`);
	}
	labels.forEach(({ text, box }, index) => {
		for (const other of labels.slice(index + 1)) {
			const { width, height } = overlap(box, other.box);
			const smaller = Math.min(box.width * box.height, other.box.width * other.box.height);
			if (width > 0 && height > 0 && width * height > 0.8 * smaller)
				faults.push(`on top of each other: ${text} / ${other.text}`);
		}
	});
	return faults;
}
