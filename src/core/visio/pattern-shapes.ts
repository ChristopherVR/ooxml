import type { VisioShape, VisioStyle } from './model';

/**
 * The outlines of a shape's custom patterns as plain shapes, for code that checks or counts what a
 * drawing holds.
 */
export const visioPatternShapes = (shape: VisioShape): VisioShape[] => {
	const seen = new Set<Uint8Array>();
	return shape.geometry.flatMap(({ pattern }) => {
		if (!pattern) return [];
		const { path, fill = [], line = [], over = [] } = pattern;
		return [
			...(path === undefined ? [] : [{ path, style: shape.style }]),
			...fill,
			...line,
			...over,
		].map((paint) => ({
			id: '',
			name: '',
			kind: 'shape' as const,
			hidden: false,
			width: 0,
			height: 0,
			transform: shape.transform,
			geometry: [{ path: paint.path, fill: true, stroke: true }],
			style: paint.style,
			// A picture of a pattern counts as one, and once for all its repeats on the shape.
			...pictureOf(paint.style, seen),
			text: { ...shape.text, plainText: '', runs: [], paragraphs: [], fields: [] },
			children: [],
		}));
	});
};

function pictureOf({ fillPattern }: VisioStyle, seen: Set<Uint8Array>): Pick<VisioShape, 'image'> {
	if (!fillPattern?.place || seen.has(fillPattern.bytes)) return {};
	seen.add(fillPattern.bytes);
	return { image: fillPattern };
}
