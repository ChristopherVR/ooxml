import { exportDeckSvg } from '../../../pptx/converter/deck-svg';
import { SvgExporter } from '../../../pptx/converter/SvgExporter';
import type { PptxElement } from '../../../pptx/core/types/elements';
import type { PptxData, PptxSlide } from '../../../pptx/core/types/presentation';
import type { SecurityCase } from '../case';

const slideOf = (elements: unknown[], more: object = {}): PptxSlide => ({
	id: 'slide',
	rId: 'rId1',
	slideNumber: 1,
	elements: elements as PptxElement[],
	...more,
});
const deckOf = (...slides: PptxSlide[]) => ({ slides, width: 320, height: 200 }) as PptxData;
const box = { id: 'box', x: 10, y: 10, width: 120, height: 60 };
const HOSTILE = '"><script>1</script><g onload="1" x="';

/** Anything a browser would run or fetch when the file is opened. */
const active = (svg: string) =>
	svg.match(/<script|<foreignObject|\son[a-z]+="|(?:href="|url\()(?!#|data:image\/)[^")]*/giu) ??
	[];

export const cases: readonly SecurityCase[] = [
	{
		name: 'a table cell span wider than the grid costs no more than the grid',
		limits: { ms: 1_000, heapMb: 64 },
		run() {
			const table = {
				...box,
				type: 'table',
				tableData: {
					columnWidths: [0.5, 0.5],
					rows: [{ height: 20, cells: [{ text: 'A', gridSpan: 2_000_000_000 }, { text: 'B' }] }],
				},
			};
			const svg = SvgExporter.exportSlide(slideOf([table]), 320, 200);
			return { text: svg.includes('>A<'), width: svg.includes('width="120"') };
		},
		expected: { text: true, width: true },
	},
	{
		name: 'a colour that names an address never reaches the slide SVG',
		limits: { ms: 1_000, heapMb: 64 },
		run() {
			const address = 'url(http://pptx.test/paint#a)';
			const svg = SvgExporter.exportSlide(
				slideOf([
					{
						...box,
						type: 'shape',
						shapeType: 'rect',
						text: 'Caption',
						textStyle: { color: address },
						shapeStyle: { fillColor: address, strokeColor: address, strokeWidth: 1 },
					},
				]),
				320,
				200,
			);
			return { caption: svg.includes('Caption'), active: active(svg) };
		},
		expected: { caption: true, active: [] },
	},
	{
		name: 'characters XML cannot hold are left out of the slide SVG',
		limits: { ms: 1_000, heapMb: 64 },
		run() {
			const svg = SvgExporter.exportSlide(
				slideOf([{ ...box, type: 'text', text: 'a\u0001b\uFFFFc\uD800d' }]),
				320,
				200,
			);
			// oxlint-disable-next-line no-control-regex
			return { text: svg.includes('abcd'), illegal: /[\x00-\x08\uFFFF]|\p{Cs}/u.test(svg) };
		},
		expected: { text: true, illegal: false },
	},
	{
		name: 'hostile names, text and picture addresses stay inert in an exported deck',
		limits: { ms: 3_000, heapMb: 192 },
		async run() {
			const style = { fontFamily: HOSTILE, color: HOSTILE, highlightColor: HOSTILE };
			const remote = 'https://pptx.test/linked-picture.png';
			const { svgs, warnings } = await exportDeckSvg(
				deckOf(
					slideOf(
						[
							{
								...box,
								type: 'shape',
								shapeType: 'rect',
								text: HOSTILE,
								textStyle: style,
								textSegments: [
									{
										text: HOSTILE,
										style: { ...style, hyperlink: 'https://pptx.test/linked-picture' },
									},
									{
										text: '[Equation]',
										style,
										equationXml: { 'm:oMath': { 'm:r': { 'm:t': HOSTILE } } },
									},
								],
								shapeStyle: {
									fillMode: 'image',
									fillImageUrl: remote,
									strokeColor: HOSTILE,
									strokeWidth: 2,
								},
							},
							{ ...box, type: 'picture', imageData: remote, altText: HOSTILE },
							{ ...box, type: 'picture', svgData: 'javascript:' },
							{
								...box,
								type: 'connector',
								shapeStyle: { strokeColor: HOSTILE, connectorEndArrow: HOSTILE },
							},
						],
						{ backgroundImage: remote },
					),
				),
			);
			return {
				active: svgs.flatMap(active),
				address: svgs.join('').includes('linked-picture'),
				reported: warnings.some(({ message }) => message.includes('outside the presentation')),
			};
		},
		expected: { active: [], address: false, reported: true },
	},
	{
		name: 'an exported deck stops at its markup limit and says so',
		limits: { ms: 3_000, heapMb: 192 },
		async run() {
			const shapes = Array.from({ length: 5_000 }, (_, index) => ({
				...box,
				id: `s${index}`,
				type: 'shape',
				shapeType: 'rect',
			}));
			const { svgs, warnings } = await exportDeckSvg(deckOf(slideOf(shapes), slideOf(shapes)), {
				limits: { elements: 1_000 },
			});
			return {
				slides: svgs.length,
				bounded: svgs.join('').length < 1_000_000,
				reported: warnings.map(({ slides }) => slides),
			};
		},
		expected: { slides: 2, bounded: true, reported: [[1, 2]] },
	},
	{
		name: 'text that never wraps is laid out in linear time',
		limits: { ms: 2_000, heapMb: 192 },
		async run() {
			const text = 'word '.repeat(40_000);
			const { svgs } = await exportDeckSvg(
				deckOf(
					slideOf([
						{
							...box,
							type: 'text',
							text,
							textStyle: { textWrap: 'none' },
							textSegments: [{ text, style: {} }],
						},
					]),
				),
			);
			return (svgs[0]?.length ?? 0) > text.length / 2;
		},
		expected: true,
	},
];
