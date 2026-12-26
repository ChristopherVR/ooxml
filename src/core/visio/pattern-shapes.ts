import type { VisioShape } from './model';

/**
 * The outlines of a shape's custom patterns as plain shapes, for code that checks or counts what a
 * drawing holds.
 */
export const visioPatternShapes = (shape: VisioShape): VisioShape[] =>
	shape.geometry.flatMap(({ pattern }) => {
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
			text: { ...shape.text, plainText: '', runs: [], paragraphs: [], fields: [] },
			children: [],
		}));
	});
