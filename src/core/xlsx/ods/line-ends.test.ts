// Arrowheads, dashes, struck text and paragraph spacing of sheet shapes (ODF 1.3 Part 3: 16.40
// `draw:marker`, 16.41 `draw:stroke-dash`).
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { dashPatternUnits } from '../../drawingml/dash-pattern';
import type { DrawingFill, DrawingLine, DrawingTextBody } from '../../drawingml/types';
import { parseDrawingTextBody } from '../../drawingml/drawing-text';
import { parseXml } from '../../xml/index';
import { createEditSession } from '../edit/session';
import { pictureAnchorAt } from '../layout/anchors';
import type { UnsupportedDrawingObject, Workbook } from '../model';
import type { ShapeNode } from '../model-shapes';
import { createWorkbook } from '../workbook';
import { loadFlatOds, loadOds, saveFlatOds, saveOds } from './index';
import { odsPackage, table } from './test-support';

const FORMATTING = 'Some shape formatting is not saved in .ods.';
const TEXT_FORMATTING = 'Some text formatting in shapes is not saved in .ods.';
const APPROXIMATE = 'Some shape formatting could not be imported.';
const solid: DrawingFill = {
	kind: 'solid',
	color: { kind: 'srgb', value: '000000', transforms: [] },
};

function shapeBook(look: Partial<ShapeNode>, preset = 'straightConnector1'): Workbook {
	const book = createWorkbook();
	createEditSession(book, { recalc: false }).addShape(
		0,
		pictureAnchorAt({ row: 1, col: 1 }, 120, 60),
		{ kind: 'preset', preset: 'rect', name: 'Shape' },
	);
	const drawing = book.sheets[0]!.drawings[0] as UnsupportedDrawingObject;
	const { frame } = drawing.shape!;
	const kind = preset === 'straightConnector1' ? 'connector' : 'shape';
	drawing.shape = { kind, geometry: preset, frame, ...look } as ShapeNode;
	return book;
}
const shapeOf = (book: Workbook) =>
	(book.sheets[0]!.drawings[0] as UnsupportedDrawingObject).shape!;

async function saved(book: Workbook) {
	let lost: string[] = [];
	const bytes = await saveOds(book, { onLoss: (messages) => (lost = messages) });
	const styles = await (await JSZip.loadAsync(bytes)).file('styles.xml')!.async('string');
	const copies = [await loadOds(bytes), loadFlatOds(await saveFlatOds(book))];
	return { lost, styles, copies };
}
const line = (look: Partial<DrawingLine>): Partial<ShapeNode> => ({
	line: { fill: solid, widthEmu: 25_400, ...look },
});

/** A line read from hand-written XML. */
async function read(graphic: string, styles = '') {
	const book = await loadOds(
		await odsPackage({
			styles,
			automatic: `<style:style style:name="g" style:family="graphic"><style:graphic-properties svg:stroke-width="2pt" svg:stroke-color="#000000"${graphic}/></style:style>`,
			body: table(
				'<table:shapes><draw:line draw:style-name="g" svg:x1="0pt" svg:y1="0pt" svg:x2="50pt" svg:y2="20pt"/></table:shapes>',
			),
		}),
	);
	return { line: shapeOf(book).line!, warned: book.warnings.includes(APPROXIMATE) };
}

describe('OpenDocument line ends and dashes', () => {
	it.each(['triangle', 'stealth', 'arrow', 'diamond', 'oval'])('keeps %s ends', async (type) => {
		const headEnd = { type, width: 'sm', length: 'lg' };
		const tailEnd = { type, width: 'med', length: 'med' };
		const { lost, styles, copies } = await saved(shapeBook(line({ headEnd, tailEnd })));
		expect(lost).not.toContain(FORMATTING);
		expect(styles.match(/<draw:marker /g)).toHaveLength(2);
		// A small width is two line widths; the box of the marker has the sides of the end.
		expect(styles).toContain('svg:viewBox="0 0 200 500"');
		for (const copy of copies) {
			expect(shapeOf(copy).line).toMatchObject({ headEnd, tailEnd });
			expect(copy.warnings).not.toContain(APPROXIMATE);
		}
	});

	it('writes the usual size for an end without one and nothing for none', async () => {
		const { copies, styles } = await saved(
			shapeBook(line({ headEnd: { type: 'none' }, tailEnd: { type: 'triangle' } })),
		);
		expect(styles.match(/<draw:marker /g)).toHaveLength(1);
		expect(shapeOf(copies[0]!).line!.headEnd).toBeUndefined();
		expect(shapeOf(copies[0]!).line!.tailEnd).toEqual({
			type: 'triangle',
			width: 'med',
			length: 'med',
		});
	});

	it.each([
		'dash',
		'dot',
		'lgDash',
		'dashDot',
		'lgDashDot',
		'lgDashDotDot',
		'sysDash',
		'sysDot',
		'sysDashDot',
		'sysDashDotDot',
	])('keeps the dash %s', async (dash) => {
		expect(dashPatternUnits(dash)).toBeDefined();
		const { lost, copies } = await saved(shapeBook(line({ dash }), 'rect'));
		expect(lost).not.toContain(FORMATTING);
		for (const copy of copies) expect(shapeOf(copy).line).toMatchObject({ dash });
	});

	it('keeps a dash of its own lengths, and reports one ODF has no form for', async () => {
		const customDash = [
			{ dash: 600_000, space: 200_000 },
			{ dash: 150_000, space: 200_000 },
		];
		const { lost, copies } = await saved(shapeBook(line({ customDash })));
		expect(lost).not.toContain(FORMATTING);
		expect(shapeOf(copies[1]!).line).toMatchObject({ customDash });
		const uneven = [customDash[0]!, { dash: 100_000, space: 300_000 }];
		expect((await saved(shapeBook(line({ customDash: uneven })))).lost).toContain(FORMATTING);
	});

	it('reports an unknown end and one on a closed shape', async () => {
		const strange = line({ tailEnd: { type: 'constructor' } });
		expect((await saved(shapeBook(strange))).lost).toContain(FORMATTING);
		const closed = line({ tailEnd: { type: 'triangle' } });
		expect((await saved(shapeBook(closed, 'rect'))).lost).toContain(FORMATTING);
	});

	it('reads a marker of another application as a triangle of its size', async () => {
		const marker =
			'<draw:marker draw:name="Arrow" svg:viewBox="0 0 20 50" svg:d="M10 0L20 50 0 50Z"/>';
		const { line: found, warned } = await read(
			' draw:stroke="solid" draw:marker-end="Arrow" draw:marker-end-width="4pt"',
			marker,
		);
		expect(found.tailEnd).toEqual({ type: 'triangle', width: 'sm', length: 'lg' });
		expect(warned).toBe(true);
	});

	it('reads dash lengths in points and refuses hostile ones', async () => {
		const dashed = (attributes: string) =>
			read(
				' draw:stroke="dash" draw:stroke-dash="d"',
				`<draw:stroke-dash draw:name="d" ${attributes}/>`,
			);
		// 8, 6: four and three line widths.
		const good = await dashed(
			'draw:dots1="1" draw:dots1-length="8pt" draw:distance="6pt" draw:style="rect"',
		);
		expect(good).toMatchObject({ line: { dash: 'dash' }, warned: false });
		for (const bad of [
			'draw:dots1="999999999" draw:dots1-length="8pt" draw:distance="6pt"',
			'draw:dots1="1" draw:dots1-length="-8pt" draw:distance="6pt"',
			'draw:dots1="1" draw:dots1-length="1e9pt" draw:distance="6pt"',
			'draw:dots1="1" draw:dots1-length="8pt" draw:distance="x"',
			'',
		]) {
			const { line: found, warned } = await dashed(bad);
			expect(found.dash ?? found.customDash).toBeUndefined();
			expect(warned).toBe(true);
		}
	});
});

describe('OpenDocument shape text', () => {
	const text = (paragraph: Partial<DrawingTextBody['paragraphs'][number]>): Partial<ShapeNode> => ({
		textBox: true,
		text: { text: 'Old', paragraphs: [{ runs: [{ text: 'Old', strike: true }], ...paragraph }] },
	});

	it('keeps struck text, line spacing and the space around a paragraph', async () => {
		const spacing = {
			lineSpacing: { unit: 'percent', value: 1.5 },
			spaceBefore: { unit: 'points', value: 6 },
			spaceAfter: { unit: 'points', value: 3.5 },
		} as const;
		const { lost, copies } = await saved(shapeBook(text(spacing), 'rect'));
		expect(lost).not.toContain(TEXT_FORMATTING);
		for (const copy of copies)
			expect(shapeOf(copy).text!.paragraphs).toMatchObject([
				{ ...spacing, runs: [{ text: 'Old', strike: true }] },
			]);
		const exact = text({ lineSpacing: { unit: 'points', value: 18 } });
		expect(
			shapeOf((await saved(shapeBook(exact, 'rect'))).copies[0]!).text!.paragraphs[0],
		).toMatchObject({ lineSpacing: { unit: 'points', value: 18 } });
	});

	it('reads struck text of a worksheet shape', async () => {
		const NS_A = 'http://schemas.openxmlformats.org/drawingml/2006/main';
		const body = parseXml(
			`<a:txBody xmlns:a="${NS_A}"><a:p><a:r><a:rPr strike="sngStrike"/><a:t>a</a:t></a:r><a:r><a:rPr strike="noStrike"/><a:t>b</a:t></a:r></a:p></a:txBody>`,
		).documentElement;
		const strikes = (all?: boolean) =>
			parseDrawingTextBody(body, all)!.paragraphs[0]!.runs.map((run) => run.strike);
		expect(strikes(true)).toEqual([true, false]);
		// The chart and diagram models do not hold it.
		expect(strikes()).toEqual([undefined, undefined]);
	});

	it('reports a space in percent of the line', async () => {
		const percent = text({ spaceBefore: { unit: 'percent', value: 0.2 } });
		expect((await saved(shapeBook(percent, 'rect'))).lost).toContain(TEXT_FORMATTING);
	});
});
