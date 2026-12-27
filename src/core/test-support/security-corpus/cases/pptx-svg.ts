import { encodeBase64 } from '../../../digest/base64';
import { encodePng } from '../../../drawingml/raster-encode';
import { TextSegmentRenderer } from '../../../pptx/converter/TextSegmentRenderer';
import { SvgExporter } from '../../../pptx/converter/SvgExporter';
import type { PptxSlide } from '../../../pptx/core/types/presentation';
import type { SecurityCase } from '../case';

/** Text under the name of a number, as a deck read from JSON can hold it. */
const NUMBER_TEXT = '1"/><p>x</p><g data-x="';

/** The SVG of a slide that holds one element of a deck nobody checked. */
const drawn = (element: object): string =>
	Reflect.apply(SvgExporter.exportSlide, undefined, [
		{
			id: 'slide',
			rId: 'rId1',
			slideNumber: 1,
			elements: [{ id: 'e', x: 0, y: 0, width: 100, height: 60, ...element }],
		},
		320,
		200,
	]) as string;

export const cases: readonly SecurityCase[] = [
	{
		name: 'text in the number fields of diagrams, ink and previews adds no markup to a slide SVG',
		limits: { ms: 1_000, heapMb: 64 },
		run() {
			const shape = { id: 's', x: 0, y: 0, width: 50, height: 20, text: 'Label' };
			const diagram = (over: object, chrome: object = {}) =>
				drawn({
					type: 'smartArt',
					smartArtData: { nodes: [], drawingShapes: [{ ...shape, ...over }], chrome },
				});
			const drawings = {
				x: diagram({ x: NUMBER_TEXT }),
				width: diagram({ width: NUMBER_TEXT, shapeType: 'none' }),
				rotation: diagram({ rotation: NUMBER_TEXT }),
				fontWeight: diagram({ fontWeight: NUMBER_TEXT }),
				fontSize: diagram({ fontSize: NUMBER_TEXT }),
				outlineWidth: diagram({}, { backgroundColor: '#FFFFFF', outlineWidth: NUMBER_TEXT }),
				ink: drawn({
					type: 'contentPart',
					inkStrokes: [
						{ path: 'M 0 0 L 9 9', color: '#000000', width: NUMBER_TEXT, opacity: NUMBER_TEXT },
					],
				}),
			};
			return Object.fromEntries(
				Object.entries(drawings).map(([field, svg]) => [
					field,
					{ drawn: /<(?:text|path)\b/u.test(svg), markup: svg.includes('<p>') },
				]),
			);
		},
		expected: Object.fromEntries(
			['x', 'width', 'rotation', 'fontWeight', 'fontSize', 'outlineWidth', 'ink'].map((field) => [
				field,
				{ drawn: true, markup: false },
			]),
		),
	},
	{
		name: 'the alignment of a paragraph adds no markup to converted text',
		limits: { ms: 1_000, heapMb: 64 },
		run() {
			const renderer = new TextSegmentRenderer();
			const html = Reflect.apply(renderer.render, renderer, [
				[{ text: 'Words', style: { align: 'x"><img alt="' } }],
			]) as string;
			return { words: html.includes('Words'), markup: html.includes('<img') };
		},
		expected: { words: true, markup: false },
	},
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
