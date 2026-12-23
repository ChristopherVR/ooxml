// The shape and the text box of a drawing, which a co-author's editor can put anything into.
import { readFile } from 'node:fs/promises';
import { fileURLToPath } from 'node:url';
import { describe, expect, it } from 'vitest';
import { loadDocxChartPainter } from '../chart-engine';
import { docxChartPaint } from '../chart-paint';
import { parseDrawing } from '../drawing';
import { loadDocx } from '../index';
import { shapePaint } from '../layout/shape-paint';
import type { Block, InlineImage, Paragraph } from '../model';
import { MAX_TEXT_PATH_CHARS, MAX_TEXT_PATH_LINES } from '../shape-limits';
import { letterheadFixture } from '../test-support/letterhead-fixture';
import { parseXml } from '../xml';
import { shapeOf, textBoxOf } from './drawing-attributes';
import { checkedBlocks, leftOut } from './story-data';

const read = (shape: unknown) => shapeOf(JSON.stringify(shape));
/** The shape as a view draws it, which takes it through the readers first. */
function drawn(shape: unknown, textBoxContent?: unknown): string | undefined {
	const spec = read(shape);
	const content = textBoxOf(JSON.stringify(textBoxContent));
	return shapePaint({
		widthPx: 300,
		heightPx: 200,
		...(spec && { shape: spec }),
		...(content && { textBoxContent: content }),
	}).chart?.svg;
}
const frame = { xPx: 0, yPx: 0, widthPx: 10, heightPx: 10 };
const red = { kind: 'srgb', value: 'FF0000', transforms: [] };
const solid = { kind: 'solid', color: red };
const rect = { preset: 'rect', fill: solid };
/** What converting it to text or to a number throws for. */
const odd = { toString: 1, valueOf: 1 };
const group = (child: object, more: object = {}) => ({
	preset: 'rect',
	groupChildren: [child],
	groupExtent: { xPx: 0, yPx: 0, widthPx: 100, heightPx: 100 },
	...more,
});

describe("a co-author's shape", () => {
	it.each<[string, object]>([
		['legacy WordArt without lines', { textPath: {} }],
		['legacy WordArt whose lines are no text', { textPath: { lines: [odd] } }],
		['a font that is no text', { textPath: { lines: ['a'], fontFamily: odd } }],
		['geometry that does not parse', { customGeometryXml: '<a:custGeom' }],
		['geometry that is no text', { customGeometryXml: odd }],
		['paths that are no list', { vmlPaths: {} }],
		['a path without commands', { vmlPaths: [null, {}] }],
		['a command that is none', { vmlPaths: [{ commands: [null] }, { commands: [{ op: odd }] }] }],
		['a command without its numbers', { vmlPaths: [{ commands: [{ op: 'C', x: 1, y: 1 }] }] }],
		['adjustments that are no numbers', { adjustments: { adj: odd } }],
		['a fill of nothing', { fill: { kind: 'solid' } }],
		['a gradient without stops', { fill: { kind: 'gradient' } }],
		['a stop without a colour', { fill: { kind: 'gradient', stops: [null, { position: 1 }] } }],
		[
			'a colour without transforms',
			{ fill: { kind: 'solid', color: { kind: 'srgb', value: 'F' } } },
		],
		[
			'a transform that is none',
			{
				line: { fill: { kind: 'solid', color: { ...red, transforms: [null, { name: 'alpha' }] } } },
			},
		],
		[
			'a system colour whose fallback is no text',
			{ fontColor: { ...red, kind: 'system', fallback: odd } },
		],
		['a dash and a join that are none', { line: { fill: solid, dash: odd, join: { kind: odd } } }],
		['a width that is no number', { line: { fill: solid, widthEmu: odd } }],
		['a style colour that is none', { fillRef: { index: 1, color: {} }, lineRef: { color: 5 } }],
		['effects that are no list', { effects: {} }],
		['an effect that is nothing', { effects: { effects: [null, 5] } }],
		[
			'a shadow whose source does not parse',
			{ effects: { effects: [{ kind: 'outerShadow', sourceXml: '<a', color: red }] } },
		],
		[
			'effects whose sizes are no numbers',
			{
				effects: {
					effects: ['outerShadow', 'glow', 'softEdge', 'reflection'].map((kind) => ({
						kind,
						color: red,
						blurRadiusEmu: odd,
						radiusEmu: odd,
						startPosition: odd,
					})),
				},
			},
		],
		['text that is no list', { text: { some: 1 } }],
		['a text colour and a turn that are none', { text: ['a'], textColor: odd, rotation: odd }],
		['members that are no list', { groupChildren: { length: 1 } }],
		['a group of no size', { groupChildren: [{ ...frame, shape: rect }], groupExtent: odd }],
	])('is drawn without %s', (_name, wrong) => {
		const svg = drawn({ ...rect, ...wrong });
		expect(svg).toContain('<svg');
		expect(svg).not.toMatch(/NaN|Infinity|undefined|\[object/);
	});

	it.each<[string, object]>([
		['nothing', { x: 1 }],
		['a shape that is none', { shape: {} }],
		['a shape without a place', { widthPx: null, xPx: undefined, shape: rect }],
		['text without a shape', { textBoxContent: { blocks: [] } }],
	])('leaves out a member of a group with %s and draws the others', (_name, wrong) => {
		const good = { ...frame, shape: rect };
		const members = [null, { ...frame, ...wrong }, good];
		expect(read({ preset: 'rect', groupChildren: members })?.groupChildren).toEqual([good]);
	});

	it('draws a picture and a chart in a group whatever they hold', async () => {
		await loadDocxChartPainter();
		const wrong = {
			partName: odd,
			altText: odd,
			transform: { rotation: odd },
			pictureFill: { crop: { cropLeft: odd }, effects: [null] },
			outline: { fill: { kind: 'solid' } },
			geometry: { preset: odd },
			effects: {},
		};
		const svg = drawn(group({ ...frame, picture: wrong }));
		expect(svg).toContain('<image');
		expect(svg).not.toMatch(/NaN|Infinity|\[object/);
		for (const chart of [{}, { title: odd }, { chartSpace: {} }])
			expect(drawn(group({ ...frame, chart, altText: odd }))).toContain('Chart');
	});

	it('is none without the name of its geometry', () => {
		for (const shape of [null, 5, 'x', [], {}, { preset: 5 }, { preset: odd }])
			expect(read(shape)).toBeUndefined();
		for (const json of [undefined, odd, '', '{']) expect(shapeOf(json)).toBeUndefined();
	});

	it('keeps the text of legacy WordArt that a file can hold, and no more', () => {
		const lines = (count: number, text = 'a') => ({
			preset: 'rect',
			textPath: { lines: Array.from({ length: count }, () => text) },
		});
		const most = lines(MAX_TEXT_PATH_LINES);
		expect(read(most)).toEqual(most);
		expect(read(lines(MAX_TEXT_PATH_LINES + 1))).toEqual({ preset: 'rect' });
		expect(read(lines(200_000))).toEqual({ preset: 'rect' });
		expect(read(lines(1, 'a'.repeat(MAX_TEXT_PATH_CHARS + 1)))).toEqual({ preset: 'rect' });
	});

	it('is not drawn when its groups go on and on', () => {
		const nested = (depth: number) => {
			let shape: object = rect;
			for (let level = 0; level < depth; level++) shape = group({ ...frame, shape });
			return shape;
		};
		expect(drawn(nested(64))).toContain('<path');
		expect(read(nested(500))).toBeUndefined();
	});

	it('has no member that its groups scale past all numbers', () => {
		let shape: object = rect;
		for (let level = 0; level < 40; level++)
			shape = group(
				{ xPx: 1e80, yPx: 0, widthPx: 1e80, heightPx: 1e80, shape },
				{ groupExtent: { xPx: 0, yPx: 0, widthPx: 1e-5, heightPx: 1e-5 } },
			);
		expect(drawn(shape)).not.toMatch(/NaN|Infinity/);
		const far = [{ op: 'M', x: 1e308, y: 0 }];
		expect(read({ preset: 'x', vmlPaths: [{ commands: far }] })?.vmlPaths).toEqual([]);
		expect(shapeOf('{"preset":"rect","rotation":1e809}')).toEqual({ preset: 'rect' });
	});
});

describe("a co-author's text box", () => {
	it('is none without a list of blocks, and has only paragraphs and tables', () => {
		const paragraph = { type: 'paragraph', id: 'p', runs: [{ text: 'a' }] };
		for (const content of [{}, { blocks: {} }, 5]) {
			expect(textBoxOf(JSON.stringify(content))).toBeUndefined();
			expect(drawn(rect, content)).toContain('<path');
		}
		const wrong = [null, {}, { type: 'paragraph' }, { type: 'paragraph', runs: [{ text: 5 }] }];
		expect(textBoxOf(JSON.stringify({ blocks: [...wrong, paragraph] }))).toEqual({
			blocks: [paragraph],
		});
	});

	it('keeps the other fields next to a wrong one', () => {
		const content = {
			blocks: [],
			insetLeftEmu: odd,
			insetTopEmu: 5,
			link: { id: 1 },
			textWarp: { guides: [] },
			wordArt: {
				fill: 'FF0000',
				outline: odd,
				glow: { color: 'FF0000', radiusEmu: odd },
				gradient: { end: '00FF00', angle: 0, stops: [null] },
				warp: { preset: 'textArchUp', guides: [null, { name: 'adj', formula: 'val 5' }] },
			},
		};
		expect(textBoxOf(JSON.stringify(content))).toEqual({
			blocks: [],
			insetTopEmu: 5,
			wordArt: {
				fill: 'FF0000',
				glow: { color: 'FF0000' },
				gradient: { end: '00FF00', angle: 0, stops: [] },
				warp: { preset: 'textArchUp', guides: [{ name: 'adj', formula: 'val 5' }] },
			},
		});
	});
});

describe('the drawings of the blocks of a shared document', () => {
	const image = {
		relId: '',
		partName: '',
		contentType: '',
		widthPx: 10,
		heightPx: 10,
		unsupported: 'Shape',
	};
	const holding = (more: object): Paragraph => ({
		type: 'paragraph',
		id: 'p',
		runs: [{ text: '', image: { ...image, ...more } as InlineImage }],
	});
	const imageOf = (block: Block | undefined) => (block as Paragraph).runs[0]!.image;

	it('lose only what is wrong, and one that is no shape', () => {
		const count = leftOut.count;
		const [bad, none, text] = checkedBlocks([
			holding({ shape: { preset: 'rect', textPath: {} } }),
			holding({ shape: {} }),
			holding({ shape: rect, textBoxContent: { blocks: [holding({ shape: 5 })] } }),
		]);
		expect(imageOf(bad)).toEqual({ ...image, shape: { preset: 'rect' } });
		expect(imageOf(none)).toBeUndefined();
		expect(imageOf(imageOf(text)!.textBoxContent!.blocks[0])).toBeUndefined();
		expect(leftOut.count).toBeGreaterThanOrEqual(count + 3);
	});

	it('are checked however deep a value in them goes', () => {
		let deep: object = {};
		for (let level = 0; level < 100_000; level++) deep = { deep };
		const [checked] = checkedBlocks([holding({ shape: { preset: 'rect', deep } })]);
		expect(imageOf(checked)).toBeUndefined();
	});

	it("are the very drawings when they are a file's own", async () => {
		const imagesOf = (blocks: readonly Block[]) =>
			blocks.flatMap((block) =>
				block.type === 'paragraph' ? block.runs.flatMap(({ image }) => image ?? []) : [],
			);
		const fixture = (name: string) =>
			readFile(fileURLToPath(new URL(`../__fixtures__/${name}`, import.meta.url)));
		const files = await Promise.all(
			['shapes/shapes.docx', 'shapes/arrange-group.docx', 'chart.docx'].map(fixture),
		);
		for (const bytes of [...files, await letterheadFixture()]) {
			const { model } = await loadDocx(new Uint8Array(bytes));
			const headers = (model.sections ?? []).flatMap((section) =>
				Object.values(section.headers ?? {}).flatMap(({ blocks }) => blocks),
			);
			const own = JSON.parse(JSON.stringify([...model.blocks, ...headers])) as Block[];
			const drawings = imagesOf(own);
			expect(drawings.length).toBeGreaterThan(0);
			imagesOf(checkedBlocks(own)).forEach((image, at) => expect(image).toBe(drawings[at]));
		}
	});

	it('are the very drawings when they are legacy VML', () => {
		const names =
			'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:v="urn:schemas-microsoft-com:vml"';
		const shape = (inner: string) =>
			`<v:shape style="position:absolute;width:90pt;height:90pt" coordsize="100,100" ${inner}</v:shape>`;
		for (const vml of [
			'<v:roundrect style="position:absolute;width:90pt;height:90pt" arcsize="10%" fillcolor="red"/>',
			shape('path="m0,0l100,0,100,100xe" strokecolor="blue"><v:stroke dashstyle="dash"/>'),
			shape(
				'path="m0,0l100,0m0,100l100,100e"><v:textpath on="t" fitshape="t" string="One&#10;Two" style="font-family:Impact"/>',
			),
			`<v:group style="width:90pt;height:90pt" coordsize="100,100"><v:group style="width:50;height:50" coordsize="10,10"><v:oval style="width:5;height:5"/></v:group></v:group>`,
		]) {
			const { shape: own } = parseDrawing(
				parseXml(`<w:pict ${names}>${vml}</w:pict>`).documentElement,
				{
					rels: new Map(),
					contentTypes: { defaults: new Map(), overrides: new Map() },
					mediaParts: new Set(),
				},
			);
			expect(own, vml).toBeDefined();
			const json = JSON.stringify(own);
			expect(JSON.stringify(shapeOf(json))).toBe(json);
		}
	});
});

it('names a chart that cannot be painted instead of throwing', () => {
	const chart = { chartSpace: {} } as Parameters<typeof docxChartPaint>[0];
	expect(docxChartPaint(chart, 100, 100)).toEqual({ label: 'Chart' });
});
