import { exportDeckSvg } from '../../../pptx/converter/deck-svg';
import { SvgExporter } from '../../../pptx/converter/SvgExporter';
import type { PptxElement } from '../../../pptx/core/types/elements';
import type { PptxData, PptxSlide } from '../../../pptx/core/types/presentation';
import { exportPptxPdf } from '../../../pptx/pdf-export';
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
		name: 'groups in groups with effects do not double the pictures of a PDF at every level',
		limits: { ms: 8_000, heapMb: 512 },
		async run() {
			const groupEffectStyle = {
				shadowColor: '#112233',
				shadowOffsetX: 6,
				shadowBlur: 4,
				shadowScaleY: 50_000,
				glowColor: '#ff0000',
				glowRadius: 4,
				reflectionStartOpacity: 0.5,
				reflectionScaleY: -100_000,
			};
			let nested: object = {
				...box,
				type: 'shape',
				shapeType: 'rect',
				shapeStyle: { fillColor: '#336699' },
			};
			for (let depth = 0; depth < 30; depth++)
				nested = { ...box, type: 'group', groupEffectStyle, children: [nested] };
			const { bytes, report } = await exportPptxPdf(deckOf(slideOf([nested])));
			const pictures = new TextDecoder('latin1').decode(bytes).split('/Subtype /Image').length - 1;
			return { few: pictures < 1_000, omitted: report.omitted.length };
		},
		expected: { few: true, omitted: 1 },
	},
	{
		name: 'a table cell span wider than the grid costs no more than the grid',
		limits: { ms: 1_000, heapMb: 64 },
		run() {
			const table = {
				...box,
				type: 'table',
				tableData: {
					columnWidths: [0.5, 0.5],
					rows: [
						{
							height: 20,
							cells: [
								{ text: 'A', gridSpan: 2_000_000_000 },
								{ text: 'B', hMerge: true },
							],
						},
					],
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
	{
		// Each line replaced its element in the page, which numbers all of its children again.
		name: 'many right-to-left lines are put in display order for a PDF in linear time',
		limits: { ms: 15_000, heapMb: 768 },
		async run() {
			const line = [
				{ text: '\u05d0 (', style: {} },
				{ text: '\n', style: {}, isParagraphBreak: true },
			];
			const textSegments = Array.from({ length: 40_000 }, () => line).flat();
			const text = { ...box, type: 'text', text: '', textStyle: { rtl: true }, textSegments };
			const { report } = await exportPptxPdf(deckOf(slideOf([text])));
			// Without a font that has the letters, the text is left out and said to be.
			return report.omitted.map(({ kind, slides }) => ({ kind, slides }));
		},
		expected: [{ kind: 'drawing', slides: [1] }],
	},
	{
		name: 'East Asian text on one line is laid out in linear time',
		limits: { ms: 2_000, heapMb: 192 },
		async run() {
			const one = (text: string, style: object) => ({
				...box,
				type: 'text',
				text,
				textStyle: style,
				textSegments: [{ text, style: {} }],
			});
			const { svgs } = await exportDeckSvg(
				deckOf(
					slideOf([
						one('漢'.repeat(8_000), { textWrap: 'square', fontSize: 0.01 }),
						one('word '.repeat(64_000), {}),
					]),
				),
			);
			return (svgs[0]?.length ?? 0) > 300_000;
		},
		expected: true,
	},
	{
		name: 'a paint is written only when it is a colour or an own gradient',
		limits: { ms: 3_000, heapMb: 192 },
		async run() {
			const paints = ['url(http://pptx.test/a#b)', '\\75rl(http://pptx.test/a#b)', 'var(--x)'];
			const svgs = await Promise.all(
				paints.map(async (paint) => {
					const deck = deckOf(
						slideOf([
							{
								...box,
								type: 'contentPart',
								inkStrokes: [{ path: 'M0 0L9 9', color: paint, width: 1, opacity: 1 }],
							},
							{
								...box,
								type: 'smartArt',
								smartArtData: {
									nodes: [],
									chrome: { backgroundColor: paint, outlineColor: paint },
									drawingShapes: [
										{
											id: 'a',
											shapeType: 'rect',
											x: 0,
											y: 0,
											width: 50,
											height: 50,
											fillColor: paint,
											strokeColor: paint,
											fontColor: paint,
											text: 'A',
										},
									],
								},
							},
							...['funnel', 'pie', 'line', 'bar', 'column'].map((chartType) => ({
								...box,
								type: 'chart',
								chartData: {
									chartType,
									categories: ['a', 'b'],
									series: [{ name: 's', values: [1, 2], color: paint }],
								},
							})),
							{
								...box,
								type: 'shape',
								shapeType: 'rect',
								shapeStyle: {
									fillMode: 'pattern',
									fillPatternPreset: 'pct50',
									fillColor: paint,
									fillPatternBackgroundColor: paint,
									shadowColor: paint,
								},
							},
							{
								...box,
								type: 'shape',
								shapeType: 'rect',
								shapeStyle: {
									fillMode: 'gradient',
									fillGradientStops: [
										{ color: paint, position: 0 },
										{ color: paint, position: 100 },
									],
								},
							},
						]),
					);
					const deckSvg = (await exportDeckSvg(deck)).svgs.join('');
					return deckSvg + SvgExporter.exportSlide(deck.slides[0]!, 320, 200);
				}),
			);
			return svgs.map((svg, index) => svg.includes(paints[index]!));
		},
		expected: [false, false, false],
	},
	{
		name: 'large tables that cannot fit are refused before they are drawn',
		limits: { ms: 1_500, heapMb: 256 },
		async run() {
			const cells = Array.from({ length: 100 }, () => ({ text: 'A' }));
			const table = {
				...box,
				type: 'table',
				tableData: {
					columnWidths: cells.map(() => 0.01),
					rows: Array.from({ length: 1_000 }, () => ({ height: 1, cells })),
				},
			};
			const { svgs, warnings } = await exportDeckSvg(
				deckOf(slideOf([table, table, table, table, table, table])),
				{ limits: { characters: 1_000 } },
			);
			return { small: svgs.join('').length < 1_000, reported: warnings.length };
		},
		expected: { small: true, reported: 1 },
	},
	{
		name: 'table cells whose spans overlap cost no more than the grid',
		limits: { ms: 4_000, heapMb: 384 },
		async run() {
			const style = { borderTopWidth: 1, borderLeftWidth: 1, borderRightWidth: 1 };
			const cells = Array.from({ length: 20 }, () => ({
				text: '',
				rowSpan: 99_999,
				gridSpan: 99_999,
				style,
			}));
			const table = (rows: object[], columns: number) => ({
				...box,
				type: 'table',
				tableData: { columnWidths: Array.from({ length: columns }, () => 1 / columns), rows },
			});
			const overlapping = table(
				Array.from({ length: 5_000 }, () => ({ height: 1, cells })),
				20,
			);
			// Rows without cells: one span covers a grid far larger than the file.
			const sparse = table(
				Array.from({ length: 50_000 }, (_, row) => ({
					height: 1,
					cells: row ? [] : cells.slice(0, 1),
				})),
				50_000,
			);
			const { svgs } = await exportDeckSvg(deckOf(slideOf([overlapping, sparse])));
			const pdf = SvgExporter.exportSlide(slideOf([overlapping, sparse]), 320, 200, {
				physicalTextSize: true,
				textPaths: false,
			});
			return { svg: svgs[0]?.includes('<line'), pdf: pdf.includes('<line') };
		},
		expected: { svg: true, pdf: true },
	},
	{
		name: 'a refused fill is not painted black',
		limits: { ms: 1_000, heapMb: 64 },
		run() {
			const svg = SvgExporter.exportSlide(
				slideOf([
					{
						...box,
						type: 'shape',
						shapeType: 'rect',
						shapeStyle: { fillColor: 'url(http://pptx.test/paint#a)' },
					},
				]),
				320,
				200,
			);
			return { none: svg.includes('fill="none"'), active: active(svg) };
		},
		expected: { none: true, active: [] },
	},
	{
		name: 'groups nested without end cost only themselves',
		limits: { ms: 2_000, heapMb: 128 },
		async run() {
			let nested: object = { ...box, type: 'text', text: 'Deep' };
			for (let depth = 0; depth < 20_000; depth++)
				nested = { ...box, type: 'group', children: [nested] };
			const { svgs, warnings } = await exportDeckSvg(
				deckOf(slideOf([nested, { ...box, type: 'text', text: 'Shallow' }])),
			);
			return { kept: svgs[0]?.includes('Shallow'), reported: warnings.length };
		},
		expected: { kept: true, reported: 1 },
	},
	{
		name: 'effects, columns and picture bullets with hostile values stay inert',
		limits: { ms: 3_000, heapMb: 192 },
		async run() {
			const address = 'url(http://pptx.test/effect#a)';
			const shapeStyle = {
				fillColor: '#FF0000',
				strokeColor: '#00FF00',
				strokeWidth: 4,
				compoundLine: HOSTILE,
				shadowColor: address,
				glowColor: HOSTILE,
				glowRadius: Number.POSITIVE_INFINITY,
				innerShadowColor: address,
				softEdgeRadius: 1e308,
				blurRadius: 4,
				reflectionStartOpacity: 0.5,
				reflectionAlignment: HOSTILE,
				reflectionDistance: 1e308,
			};
			const style = {
				textShadowColor: address,
				textGlowColor: HOSTILE,
				textGlowRadius: 4,
				textReflection: true,
				textFillPattern: 'pct50',
				textFillPatternForeground: address,
			};
			const bulletInfo = { imageRelId: 'rId2', imageDataUrl: 'http://pptx.test/bullet.png' };
			const { svgs } = await exportDeckSvg(
				deckOf(
					slideOf([
						{
							...box,
							type: 'shape',
							shapeType: 'rect',
							shapeStyle,
							text: 'Caption',
							textStyle: { columnCount: 1e9, columnSpacing: 1e9 },
							textSegments: [
								{ text: '', style, bulletInfo },
								{ text: 'Caption', style },
							],
						},
					]),
				),
			);
			const svg = svgs.join('');
			return {
				active: active(svg),
				address: /bullet\.png/u.test(svg),
				numbers: /="[^"]*(?:NaN|Infinity)/u.test(svg),
			};
		},
		expected: { active: [], address: false, numbers: false },
	},
	{
		name: 'text whose runs all have effects of their own stays within the markup limit',
		limits: { ms: 4_000, heapMb: 256 },
		async run() {
			const textSegments = Array.from({ length: 20_000 }, (_, index) => ({
				text: 'ab ',
				style: { textGlowColor: '#00FF00', textGlowRadius: 1 + (index % 7) },
			}));
			const text = textSegments.map((segment) => segment.text).join('');
			const { svgs, warnings } = await exportDeckSvg(
				deckOf(slideOf([{ ...box, type: 'text', text, textSegments }])),
				{ limits: { elements: 5_000 } },
			);
			return { bounded: svgs.join('').length < 1_000_000, reported: warnings.length };
		},
		expected: { bounded: true, reported: 1 },
	},
	{
		name: 'an export past its time limit draws nothing more and says so',
		limits: { ms: 2_000, heapMb: 128 },
		async run() {
			const shapes = Array.from({ length: 1_000 }, () => ({ ...box, type: 'text', text: 'A' }));
			const { svgs, warnings } = await exportDeckSvg(
				deckOf(slideOf(shapes, { backgroundImage: 'http://pptx.test/background.png' })),
				{ timeLimitMs: 0 },
			);
			return { active: svgs.flatMap(active), text: svgs[0]?.includes('<text'), slides: warnings };
		},
		expected: {
			active: [],
			text: false,
			slides: [
				{
					message: 'Objects were left out: the export reached its time limit.',
					kind: 'missing',
					slides: [1],
				},
			],
		},
	},
];
