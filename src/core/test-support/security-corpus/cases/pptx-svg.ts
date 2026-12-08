import { encodeBase64 } from '../../../digest/base64';
import { encodePng } from '../../../drawingml/raster-encode';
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
	{
		name: 'slide SVG accepts only positive finite viewport dimensions',
		limits: { ms: 1_000, heapMb: 64 },
		run() {
			const png = encodePng(1, 1, Uint8Array.of(255, 255, 255));
			const slide: PptxSlide = {
				id: 'slide',
				rId: 'rId1',
				slideNumber: 1,
				elements: [],
				backgroundImage: 'data:image/png;base64,' + encodeBase64(png),
				backgroundImageProperties: { fillRectLeft: 0.25, cropRight: 0.5 },
			};
			const rejected = (width: number | string, height: number) => {
				try {
					Reflect.apply(SvgExporter.exportSlide, undefined, [slide, width, height]);
					return false;
				} catch (error) {
					return error instanceof RangeError;
				}
			};
			const svg = SvgExporter.exportSlide(slide, 200, 100);
			return {
				cropped: svg.includes('viewBox="0 0 75 100"'),
				stretched: svg.includes('transform="translate(50 0)"'),
				rejected: [rejected('200', 100), rejected(200, Number.NaN), rejected(0, 100)],
			};
		},
		expected: { cropped: true, stretched: true, rejected: [true, true, true] },
	},
];
