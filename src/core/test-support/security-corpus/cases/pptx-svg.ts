import { SvgExporter } from '../../../pptx/converter/SvgExporter';
import type { PptxSlide } from '../../../pptx/core/types/presentation';
import type { SecurityCase } from '../case';

export const cases: readonly SecurityCase[] = [
	{
		name: 'slide SVG draws valid shapes and skips shapes with untyped geometry',
		limits: { ms: 1_000, heapMb: 64 },
		run() {
			const slide: PptxSlide = {
				id: 'slide',
				rId: 'rId1',
				slideNumber: 1,
				elements: [],
			};
			const shape = {
				type: 'shape',
				id: 'caption',
				shapeType: 'rect',
				x: 10,
				y: 10,
				width: 120,
				height: 60,
				flipHorizontal: true,
				text: 'Caption',
			};
			const placeholders: string[] = [];
			const options = {
				onPlaceholder: (kind: string) => placeholders.push(kind),
			};
			const render = (width: number | string) =>
				Reflect.apply(SvgExporter.exportSlide, undefined, [
					{ ...slide, elements: [{ ...shape, width }] },
					320,
					200,
					options,
				]) as string;
			const valid = render(120);
			const invalid = render('120');
			return {
				validCaption: valid.includes('Caption'),
				mirrored: valid.includes('transform="translate(120,0) scale(-1,1)"'),
				invalidCaption: invalid.includes('Caption'),
				placeholders,
			};
		},
		expected: {
			validCaption: true,
			mirrored: true,
			invalidCaption: false,
			placeholders: ['shape'],
		},
	},
];
