/**
 * Test fixture: the drawings `scripts/checks/pdfa-validate.mjs` exports with `pdfA: true` and hands
 * to veraPDF, covering what the Visio PDF export writes: shapes with embedded text, linear, radial
 * and region gradients in fills and outlines (opaque, translucent and fading), arrowheads, a
 * shadow, a glow, soft edges, a reflection, and pages kept as pictures with a text layer.
 */
import type { VisioDocument, VisioFillGradient, VisioShape } from 'ooxml-core/visio';
import { demoDocument } from 'ooxml-core/visio/ui';

const stops = (from = 1, to = 1): VisioFillGradient['stops'] => [
	{ offset: 0, color: '#4472c4', opacity: from },
	{ offset: 0.4, color: '#a5c8f0', opacity: (from + to) / 2 },
	{ offset: 1, color: '#fff2cc', opacity: to },
];

/** The rectangular "from the centre" gradient: four triangles that meet in the middle. */
export const centreGradient = (from = 1, to = 1): VisioFillGradient => ({
	type: 'regions',
	regions: (
		[
			[0, 1, 0, 0, 180],
			[1, 1, 1, 0, 360],
			[0, 1, 1, 1, 270],
			[0, 0, 1, 0, 90],
		] as const
	).map(([ax, ay, bx, by, angle]) => ({
		points: [
			[0.5, 0.5],
			[ax, ay],
			[bx, by],
		],
		start: [0, 0.5],
		end: [1, 0.5],
		angle,
	})),
	stops: stops(from, to),
});

/** A gradient that follows the outline of a rectangle, in the shape's own coordinates. */
export const outlineGradient = (from = 1, to = 1): VisioFillGradient => ({
	type: 'regions',
	coordinateSpace: 'shape',
	regions: (
		[
			[0, 0, 1, 0, 0.5, 0],
			[1, 0, 1, 1, 1, 0.5],
			[1, 1, 0, 1, 0.5, 1],
			[0, 1, 0, 0, 0, 0.5],
		] as const
	).map(([ax, ay, bx, by, endX, endY]) => ({
		points: [
			[0.5, 0.5],
			[ax, ay],
			[bx, by],
		],
		start: [0.5, 0.5],
		end: [endX, endY],
		angle: 0,
	})),
	stops: stops(from, to),
});

function drawing(family: string, change: (shapes: VisioShape[]) => void): VisioDocument {
	const model = structuredClone(demoDocument);
	model.pages = [model.pages[0]!];
	const { shapes } = model.pages[0]!;
	for (const shape of shapes) {
		shape.text.fontFamily = family;
		// The synthetic font has the printable ASCII characters only.
		shape.text.plainText = shape.text.plainText.replace(/[^\x20-\x7e\n]/g, '-');
	}
	change(shapes);
	return model;
}

/** The shapes of the demo drawing that have an area. */
const boxes = (shapes: VisioShape[]) => shapes.filter((shape) => shape.style.fill !== 'none');

export function visioPdfACorpus(family: string): { name: string; model: VisioDocument }[] {
	return [
		{
			name: 'visio-shapes',
			model: drawing(family, (shapes) => {
				const [shadow, glow, soft, reflected] = boxes(shapes);
				shadow!.style.shadow = {
					color: '#000000',
					offsetX: 0.05,
					offsetY: -0.05,
					blur: 0.04,
					opacity: 0.5,
				};
				if (glow) glow.style.glow = { color: '#ffcc00', size: 0.1, opacity: 0.6 };
				if (soft) soft.style.softEdges = 0.08;
				if (reflected)
					reflected.style.reflection = { size: 0.5, opacity: 0.4, distance: 0.05, blur: 0.02 };
				for (const shape of shapes) if (shape.style.fill === 'none') shape.style.endArrow = 4;
			}),
		},
		{
			name: 'visio-gradients',
			model: drawing(family, (shapes) => {
				const fills: VisioFillGradient[] = [
					centreGradient(),
					outlineGradient(),
					centreGradient(0.5, 0.5),
					outlineGradient(1, 0.1),
					{ type: 'radial', center: [0.5, 0.5], radius: 0.7, stops: stops(1, 0.3) },
				];
				const lines: VisioFillGradient[] = [
					outlineGradient(),
					centreGradient(1, 0.2),
					{ type: 'linear', start: [0, 0], end: [1, 0], stops: stops(1, 0.3) },
				];
				for (const [index, shape] of boxes(shapes).entries()) {
					shape.style.fillGradient = fills[index % fills.length]!;
					shape.style.lineWidth = 0.08;
					shape.style.lineGradient = lines[index % lines.length]!;
				}
			}),
		},
		{
			name: 'visio-picture-page',
			model: drawing(family, (shapes) => {
				const [first, second] = boxes(shapes);
				first!.text.plainText = '\u4E2D\u6587\u5F62\u72B6 \u2192 \uD55C\uAE00';
				first!.text.runs = [];
				second!.text.plainText = 'Text no font has: \u{1F600} \u0639\u0631\u0628\u064A';
				second!.text.runs = [];
			}),
		},
	];
}
