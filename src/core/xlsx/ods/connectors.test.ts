// Turned shapes (`draw:transform`, ODF 1.4 Part 3, 19.228) and connectors (10.3.10).
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { createEditSession } from '../edit/session';
import { anchorToPixelBox } from '../layout/anchors';
import { createGridMetrics } from '../layout/metrics';
import { turnedBox } from '../layout/turned-box';
import type { UnsupportedDrawingObject, Workbook } from '../model';
import type { ShapeNode } from '../model-shapes';
import { createWorkbook } from '../workbook';
import { elbowPath } from './connectors';
import { loadOds } from './read';
import { odsPackage, table } from './test-support';
import { saveOds } from './write';

const load = async (content: string) =>
	loadOds(
		await odsPackage({
			body: table(
				`<table:table-row><table:table-cell>${content}</table:table-cell></table:table-row>`,
			),
		}),
	);
/** The shape and its box before it is turned, in points on the sheet. */
function first(book: Workbook) {
	const sheet = book.sheets[0]!;
	const drawing = sheet.drawings[0] as UnsupportedDrawingObject & { shape: ShapeNode };
	const at = turnedBox(
		anchorToPixelBox(sheet, drawing.anchor, createGridMetrics(sheet, { zoom: 100 })),
		drawing.shape.rotation,
	);
	const box = { x: at.x * 0.75, y: at.y * 0.75, w: at.w * 0.75, h: at.h * 0.75 };
	return { shape: drawing.shape, box, drawing };
}
async function saved(book: Workbook) {
	let lost: string[] = [];
	const bytes = await saveOds(book, { onLoss: (messages) => (lost = messages) });
	const content = await (await JSZip.loadAsync(bytes)).file('content.xml')!.async('string');
	return { lost, content, back: first(await loadOds(bytes)) };
}
function near(actual: object, expected: Record<string, number>) {
	for (const [key, value] of Object.entries(expected))
		expect((actual as Record<string, number>)[key], key).toBeCloseTo(value, 1);
}

describe('OpenDocument turned shapes', () => {
	const size = 'svg:width="72pt" svg:height="36pt"';

	it('reads a shape turned about the origin and moved, and writes it back', async () => {
		// A quarter turn clockwise puts the 72 by 36 point box at 64 to 100, 50 to 122.
		const book = await load(
			`<draw:rect ${size} draw:transform="rotate (-1.5707963267949) translate (100pt 50pt)"/>`,
		);
		expect(book.warnings).toEqual([]);
		const { shape, box } = first(book);
		expect(shape.rotation).toBe(90);
		near(box, { x: 46, y: 68, w: 72, h: 36 });
		const { lost, content, back } = await saved(book);
		expect(lost).toEqual([]);
		expect(content).toMatch(/draw:transform="rotate\(-1\.570796327\) translate\(/);
		expect(back.shape.rotation).toBe(90);
		near(back.box, { x: 46, y: 68, w: 72, h: 36 });
	});

	it('turns counterclockwise for a positive angle, and follows a matrix and a scale', async () => {
		const turned = first(
			await load(`<draw:ellipse ${size} draw:transform="rotate(0.523598776)"/>`),
		);
		expect(turned.shape.rotation).toBeCloseTo(330, 3);
		const matrix = first(
			await load(`<draw:ellipse ${size} draw:transform="matrix(0 1 -1 0 0 0),translate(2in)"/>`),
		);
		expect(matrix.shape.rotation).toBe(90);
		near(matrix.box, { x: 90, y: 18, w: 72, h: 36 });
		const scaled = first(
			await load(`<draw:rect ${size} draw:transform="scale(2 1) translate(10pt 20pt)"/>`),
		);
		expect(scaled.shape.rotation).toBeUndefined();
		near(scaled.box, { x: 10, y: 20, w: 144, h: 36 });
	});

	it('turns the ends of a line', async () => {
		const { shape, box } = first(
			await load(
				'<draw:line svg:x1="0pt" svg:y1="0pt" svg:x2="10pt" svg:y2="0pt" draw:transform="rotate(1.570796327) translate(50pt 50pt)"/>',
			),
		);
		expect(shape.rotation).toBeUndefined();
		expect(shape.flipV).toBe(true);
		near(box, { x: 50, y: 40, w: 0, h: 10 });
	});

	it('keeps the text, the turn and the place of a shape drawn here', async () => {
		const book = createWorkbook();
		const session = createEditSession(book);
		session.addShape(
			0,
			{ from: { row: 5, col: 2, colOffset: 0, rowOffset: 0 }, ext: { cx: 914_400, cy: 457_200 } },
			{ kind: 'preset', preset: 'roundRect', name: 'Turned' },
		);
		const { shape, box } = first(book);
		shape.rotation = 30;
		const { lost, back } = await saved(book);
		expect(lost).toEqual([]);
		expect(back.shape).toMatchObject({ name: 'Turned', geometry: 'roundRect' });
		expect(back.shape.rotation).toBeCloseTo(30, 3);
		near(back.box, { ...box });
	});

	// Excel's anchor of a shape turned near a quarter has the sides the shape seems to have.
	it('keeps the sides of a quarter-turned shape', async () => {
		const book = createWorkbook();
		const session = createEditSession(book);
		session.addShape(
			0,
			{ from: { row: 5, col: 2, colOffset: 0, rowOffset: 0 }, ext: { cx: 914_400, cy: 457_200 } },
			{ kind: 'preset', preset: 'rect', name: 'Turned' },
		);
		session.rotateDrawing(0, 0, 90);
		expect(first(book).drawing.anchor.ext).toEqual({ cx: 457_200, cy: 914_400 });
		const { lost, back } = await saved(book);
		expect(lost).toEqual([]);
		expect(back.shape.rotation).toBe(90);
		expect(back.drawing.anchor.ext).toEqual({ cx: 457_200, cy: 914_400 });
		near(back.box, { x: 96, y: 75, w: 72, h: 36 });
	});
});

describe('OpenDocument connectors', () => {
	it('keeps a level connector level', async () => {
		const book = await load(
			'<draw:connector draw:type="line" svg:x1="10pt" svg:y1="5pt" svg:x2="90pt" svg:y2="5pt"/>',
		);
		const { drawing } = first(book);
		drawing.anchor = {
			from: { row: 2, col: 1, colOffset: 0, rowOffset: 0 },
			to: { row: 2, col: 3, colOffset: 0, rowOffset: 0 },
		};
		const { content } = await saved(book);
		expect(content).toMatch(/svg:y1="0pt" svg:x2="[\d.]+pt" svg:y2="0pt"/);
	});

	it('reads and writes a straight connector', async () => {
		const book = await load(
			'<draw:connector draw:name="Link" draw:type="line" svg:x1="50pt" svg:y1="5pt" svg:x2="10pt" svg:y2="25pt"/>',
		);
		const check = ({ shape, box }: ReturnType<typeof first>) => {
			expect(shape).toMatchObject({
				kind: 'connector',
				geometry: 'straightConnector1',
				name: 'Link',
				flipH: true,
			});
			near(box, { x: 10, y: 5, w: 40, h: 20 });
		};
		check(first(book));
		const { lost, content, back } = await saved(book);
		expect(lost).toEqual([]);
		expect(content).toContain('<draw:connector');
		check(back);
	});

	const elbow = (from: [number, number], to: [number, number], d: string) =>
		`<draw:connector svg:x1="${from[0]}cm" svg:y1="${from[1]}cm" svg:x2="${to[0]}cm" svg:y2="${to[1]}cm" svg:d="${d}"/>`;
	it.each([
		[
			'across, down, across',
			elbow([6, 5], [12, 9], 'M6000 5000h2000v4000h4000'),
			'bentConnector3',
			{ adj1: 33_333 },
		],
		[
			'up, across, up',
			elbow([6, 9], [12, 5], 'M6000 9000v-1000h6000v-3000'),
			'bentConnector3',
			{ adj1: 25_000 },
		],
		['down, back', elbow([12, 5], [6, 9], 'M12000,5000 V9000 H6000'), 'bentConnector2', undefined],
		['back, down', elbow([12, 5], [6, 9], 'M12000 5000 H6000 V9000'), 'bentConnector2', undefined],
		[
			'four lines',
			elbow([1, 1], [5, 4], 'M1000 1000 2000 1000 2000 3000 5000 3000 5000 4000'),
			'bentConnector4',
			{ adj1: 25_000, adj2: 66_667 },
		],
		[
			'five lines',
			elbow([1, 1], [5, 4], 'M1000 1000 2000 1000 2000 3000 4000 3000 4000 4000 5000 4000'),
			'bentConnector5',
			{ adj1: 25_000, adj2: 66_667, adj3: 75_000 },
		],
	])('keeps the path of an elbow connector: %s', async (_name, xml, geometry, adjustments) => {
		const book = await load(xml);
		expect(book.warnings).toEqual([]);
		/** The corners in points on the sheet, as the shape is drawn. */
		const drawn = ({ shape, box }: ReturnType<typeof first>) => elbowPath(shape, box);
		const read = first(book);
		expect(read.shape.kind).toBe('connector');
		expect(read.shape.geometry).toBe(geometry);
		if (adjustments) expect(read.shape.adjustments).toEqual(adjustments);
		const ends = ['x1', 'y1', 'x2', 'y2'].map(
			(key) => (Number(new RegExp(`${key}="([\\d.]+)cm"`).exec(xml)![1]) * 72) / 2.54,
		);
		const corners = drawn(read);
		near(corners[0]!, { x: ends[0]!, y: ends[1]! });
		near(corners.at(-1)!, { x: ends[2]!, y: ends[3]! });
		const { lost, back } = await saved(book);
		expect(lost).toEqual([]);
		drawn(back).forEach((point, index) => near(point, { ...corners[index]! }));
	});

	it('reports what it cannot follow, and the links between connectors and shapes', async () => {
		const at = 'svg:x1="0pt" svg:y1="0pt" svg:x2="9pt" svg:y2="9pt"';
		for (const xml of [
			`<draw:connector ${at}/>`,
			`<draw:connector ${at} svg:d="M0 0L5 5L9 9"/>`,
			`<draw:connector ${at} svg:d="M0 0H5V9H9M0 0H9"/>`,
			`<draw:connector ${at} svg:d="M0 0${'h1v1'.repeat(900)}"/>`,
			`<draw:connector ${at} draw:type="curve" svg:d="M0 0C1 1 2 2 9 9"/>`,
			'<draw:connector draw:type="line" svg:x1="0pt" svg:y1="0pt"/>',
		]) {
			const book = await load(xml);
			expect(book.sheets[0]!.drawings).toEqual([]);
			expect(book.warnings).toContain('Some drawings, charts or pictures could not be imported.');
		}
		const joined = await load(
			`<draw:connector draw:type="line" ${at} draw:start-shape="id1" draw:start-glue-point="2"/>`,
		);
		expect(joined.warnings).toEqual([
			'Connectors were imported without their link to the shapes they join.',
		]);
	});

	it('leaves out an elbow connector turned by an odd angle and reports attached ones', async () => {
		const book = await load(elbow([1, 1], [5, 4], 'M1000 1000H3000V4000H5000'));
		const { shape, drawing } = first(book);
		drawing.sourceXml = '<xdr:cxnSp><a:stCxn id="2" idx="1"/></xdr:cxnSp>';
		expect((await saved(book)).lost).toEqual([
			'Connectors are saved in .ods without their link to the shapes they join.',
		]);
		shape.rotation = 20;
		let lost: string[] = [];
		await saveOds(book, { onLoss: (messages) => (lost = messages) });
		expect(lost).toEqual(['Some shapes and other drawing objects are not saved in .ods.']);
	});
});
