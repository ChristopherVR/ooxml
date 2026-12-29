import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { editVsdx, parseVsdx, type VisioEdit, type VisioPage } from '../index';
import { FORMATTING_COMPUTED } from '../edit-formatting-commands';
import { visioOrgHierarchy } from './org-chart';
import { visioOrgAddPosition, visioOrgChangeType } from './org-chart-edit';
import { visioOrgReLayout } from './org-chart-layout';
import { createTemplateVsdx } from './templates';
let templateBytes: Promise<Uint8Array> | undefined;
const template = () => (templateBytes ??= createTemplateVsdx('organization-chart'));

const pageOf = async (bytes: Uint8Array): Promise<VisioPage> => (await parseVsdx(bytes)).pages[0]!;
const apply = async (bytes: Uint8Array, edits: VisioEdit[]) => (await editVsdx(bytes, edits)).bytes;
/** IDs of the template's positions: the group of each Belt master takes sixteen IDs. */
const T = (index: number) => String(1 + index * 16);
const centre = (page: VisioPage, id: string) => {
	const shape = page.shapes.find((item) => item.id === id)!;
	return {
		x: shape.transform[4] + shape.width / 2,
		y: shape.transform[5] + shape.height / 2,
		height: shape.height,
	};
};
/** The end points of the connector glued to `to` (its BeginX/BeginY/EndX/EndY caches). */
function lineEnds(page: VisioPage, xml: string, to: string) {
	const row = page.connectors.find((item) => item.toShapeId === to && item.fromCell === 'EndX')!;
	const start = xml.indexOf(`<Shape ID="${row.fromShapeId}"`);
	const part = xml.slice(start, xml.indexOf('</Shape>', start));
	const cell = (name: string) => Number(new RegExp(`N="${name}" V="([^"]+)"`).exec(part)![1]);
	return {
		row,
		begin: { x: cell('BeginX'), y: cell('BeginY') },
		end: { x: cell('EndX'), y: cell('EndY') },
	};
}

const pageXml = async (bytes: Uint8Array) =>
	(await JSZip.loadAsync(bytes)).file('visio/pages/page1.xml')!.async('string');

describe('org chart Belt masters and reporting-line glue', () => {
	it('glues each reporting line to the manager Bottom and the subordinate Top point', async () => {
		const page = await pageOf(await template());
		const rows = page.connectors.filter((row) => /^(Begin|End)X$/.test(row.fromCell));
		expect(rows).toHaveLength(10);
		for (const row of rows) {
			// The Belt masters' Connection rows are Top (0), Left, Right and Bottom (3).
			expect(row.toCell).toBe(/^Begin/.test(row.fromCell) ? 'Connections.X4' : 'Connections.X1');
		}
		expect(visioOrgHierarchy(page).childrenOf(T(1))).toEqual([T(4), T(5)]);
	});

	it('routes the line from the bottom of the manager to the top of the subordinate', async () => {
		const bytes = await template();
		const page = await pageOf(bytes);
		const manager = centre(page, T(1));
		const leaf = centre(page, T(4));
		const { begin, end } = lineEnds(page, await pageXml(bytes), T(4));
		expect(begin.x).toBeCloseTo(manager.x, 2);
		expect(begin.y).toBeCloseTo(manager.y - manager.height / 2, 2);
		expect(end.x).toBeCloseTo(leaf.x, 2);
		expect(end.y).toBeCloseTo(leaf.y + leaf.height / 2, 2);
	});

	it('keeps the line on the Top point when a position moves', async () => {
		const bytes = await template();
		const movedBytes = await apply(bytes, [
			{ type: 'move-shape', pageId: '0', shapeId: T(4), x: 9, y: 1.5 },
		]);
		const page = await pageOf(movedBytes);
		const { row, end } = lineEnds(page, await pageXml(movedBytes), T(4));
		expect(row.toCell).toBe('Connections.X1');
		const leaf = centre(page, T(4));
		expect(end.x).toBeCloseTo(leaf.x, 2);
		expect(end.y).toBeCloseTo(leaf.y + leaf.height / 2, 2);
	});

	it('turns a Position Belt that gains its first subordinate into a Manager Belt', async () => {
		const bytes = await template();
		const plan = visioOrgAddPosition(await pageOf(bytes), T(4), 'subordinate')!;
		const after = await apply(bytes, plan.edits);
		const page = await pageOf(after);
		const hierarchy = visioOrgHierarchy(page);
		// It stays the shape it was, now an instance of the other master.
		const promoted = hierarchy.parentOf(plan.newId)!;
		expect(promoted).toBe(T(4));
		const shape = page.shapes.find((item) => item.id === promoted)!;
		expect(shape.name).toMatch(/^Manager Belt/);
		expect(shape.text.plainText).toBe('Name\nPosition');
		expect(shape.shapeData?.find((item) => item.name === 'Title')?.rawValue).toBe('Position');
		// Still under the same manager, with its line glued to the new shape's Top point.
		expect(hierarchy.parentOf(promoted)).toBe(T(1));
		expect(hierarchy.positions).toHaveLength(7);
		for (const row of page.connectors)
			expect(page.shapes.some((item) => item.id === row.toShapeId)).toBe(true);
		const incoming = lineEnds(page, await pageXml(after), promoted);
		expect(incoming.row.toCell).toBe('Connections.X1');
		const at = centre(page, promoted);
		expect(incoming.end.y).toBeCloseTo(at.y + at.height / 2, 2);
		// The added subordinate stays a Position Belt.
		expect(page.shapes.find((item) => item.id === plan.newId)?.name).toMatch(/^Position Belt/);
	});

	it('keeps the comments of a position that becomes a Manager Belt', async () => {
		const bytes = await apply(await template(), [
			{
				type: 'add-comment',
				pageId: '0',
				shapeId: T(4),
				author: 'Ada',
				text: 'Hiring',
				date: '2026-12-22T00:00:00Z',
			},
		]);
		const plan = visioOrgAddPosition(await pageOf(bytes), T(4), 'subordinate')!;
		const after = await parseVsdx(await apply(bytes, plan.edits));
		const promoted = visioOrgHierarchy(after.pages[0]!).parentOf(plan.newId);
		expect(after.comments).toMatchObject([{ text: 'Hiring', shapeId: promoted }]);
	});

	it('carries every Shape Data row of the position to the Manager Belt', async () => {
		const bytes = await template();
		const custom = await apply(bytes, [
			{
				type: 'set-shape-data',
				pageId: '0',
				shapeId: T(4),
				row: 'Cost_Center',
				data: {
					label: 'Cost Center',
					prompt: 'Which one',
					type: 'number',
					format: '0.0',
					value: '42',
					invisible: true,
				},
			},
			{
				type: 'set-shape-data',
				pageId: '0',
				shapeId: T(4),
				row: 'Started',
				data: {
					label: 'Started',
					prompt: '',
					type: 'date',
					format: '',
					value: '2024-03-05',
				},
			},
			{
				type: 'set-shape-data',
				pageId: '0',
				shapeId: T(4),
				row: 'Email',
				data: { label: 'E-Mail', prompt: '', type: 'string', format: '', value: 'a@b.test' },
			},
		]);
		const plan = visioOrgAddPosition(await pageOf(custom), T(4), 'subordinate')!;
		const page = await pageOf(await apply(custom, plan.edits));
		const promoted = page.shapes.find(
			(item) => item.id === visioOrgHierarchy(page).parentOf(plan.newId),
		)!;
		const row = (name: string) => promoted.shapeData?.find((item) => item.name === name);
		expect(row('Cost_Center')).toMatchObject({
			label: 'Cost Center',
			prompt: 'Which one',
			valueKind: 'number',
			value: 42,
			invisible: true,
		});
		expect(row('Started')?.valueKind).toBe('date');
		expect(row('Started')?.rawValue).toBe('2024-03-05T00:00:00');
		expect(row('Email')?.rawValue).toBe('a@b.test');
	});

	it('leaves a line recorded with Visio named Connection rows as it is', async () => {
		const bytes = await template();
		const zip = await JSZip.loadAsync(bytes);
		const path = 'visio/pages/page1.xml';
		const named = (await zip.file(path)!.async('string'))
			.replaceAll('ToCell="Connections.X4"', 'ToCell="Connections.Bottom.X"')
			.replaceAll('ToCell="Connections.X1"', 'ToCell="Connections.Top.X"');
		zip.file(path, named);
		const edited = await zip.generateAsync({ type: 'uint8array' });
		const before = await pageOf(edited);
		const after = await pageOf(
			await apply(edited, visioOrgChangeType(before, T(4), 'Manager Belt')!),
		);
		expect(after.connectors.map((row) => row.toCell)).toContain('Connections.Top.X');
		expect(after.connectors).toEqual(before.connectors);
	});

	it('leaves a Manager Belt a Manager Belt and an added coworker a Position Belt', async () => {
		const bytes = await template();
		const before = await pageOf(bytes);
		const sub = visioOrgAddPosition(before, T(1), 'subordinate')!;
		const afterSub = await pageOf(await apply(bytes, sub.edits));
		expect(afterSub.shapes.find((shape) => shape.id === T(1))?.name).toMatch(/^Manager Belt/);
		const peer = visioOrgAddPosition(before, T(1), 'peer')!;
		const afterPeer = await pageOf(await apply(bytes, peer.edits));
		expect(afterPeer.shapes.find((shape) => shape.id === peer.newId)?.name).toMatch(
			/^Position Belt/,
		);
	});

	it('does not turn a Position Belt into a Manager Belt for an assistant', async () => {
		const bytes = await template();
		const plan = visioOrgAddPosition(await pageOf(bytes), T(4), 'assistant')!;
		const page = await pageOf(await apply(bytes, plan.edits));
		expect(page.shapes.find((shape) => shape.id === T(4))?.name).toMatch(/^Position Belt/);
	});

	it('changes the type of a position in its place and keeps its lines', async () => {
		const bytes = await template();
		const before = await pageOf(bytes);
		expect(visioOrgChangeType(before, T(1), 'Manager Belt')).toBeUndefined();
		const page = await pageOf(
			await apply(bytes, visioOrgChangeType(before, T(1), 'Position Belt')!),
		);
		const hierarchy = visioOrgHierarchy(page);
		const old = before.shapes.find((shape) => shape.id === T(1))!;
		const changed = page.shapes.find((shape) => shape.id === T(1))!;
		expect(changed.name).toMatch(/^Position Belt/);
		expect(changed.masterId).not.toBe(old.masterId);
		expect(changed.text.plainText).toBe(old.text.plainText);
		expect(centre(page, T(1))).toEqual(centre(before, T(1)));
		expect(page.connectors).toEqual(before.connectors);
		expect(hierarchy.parentOf(T(1))).toBe(T(0));
		expect(hierarchy.childrenOf(T(1))).toEqual([T(4), T(5)]);
		expect(hierarchy.positions).toHaveLength(6);
	});

	/** A position with everything a person can give it, among it what no edit command writes. */
	async function furnished(): Promise<Uint8Array> {
		const on = { pageId: '0', shapeId: T(4) };
		const edited = await apply(await template(), [
			{ type: 'resize-shape', ...on, width: 2, height: 1.2 },
			{
				type: 'set-shape-data',
				...on,
				row: 'Budget',
				data: { label: 'Budget', prompt: '', type: 'number', format: '', value: '1200' },
			},
		]);
		const commented = await apply(edited, [
			{ type: 'add-comment', ...on, author: 'Ada', text: 'Hiring', date: '2026-12-22T00:00:00Z' },
		]);
		const zip = await JSZip.loadAsync(commented);
		const path = 'visio/pages/page1.xml';
		const xml = await zip.file(path)!.async('string');
		const start = xml.indexOf(`<Shape ID="${T(4)}"`);
		const link =
			'<Section N="Hyperlink"><Row N="Row_1"><Cell N="Description" V="Team page"/>' +
			'<Cell N="Address" V="https://example.test/team"/></Row></Section><Section N="Property">';
		const characters =
			'<Section N="Character"><Row IX="0"><Cell N="Color" V="#0000ff"/><Cell N="Style" V="2"/></Row></Section>';
		// A Currency row (Type 7) and a link on a stencil shape, which only Visio writes, and the
		// colours and style the Belt masters compute by formula, which no command here replaces.
		const own = xml
			.slice(start)
			.replace('<Text>', `${characters}<Text>`)
			.replace('<Cell ', '<Cell N="FillForegnd" V="#ff0000"/><Cell ')
			.replace('<Section N="Property">', link)
			.replace(/(<Row N="Budget">[\s\S]*?<Cell N="Type" V=")2"/, '$17"');
		zip.file(path, xml.slice(0, start) + own);
		return zip.generateAsync({ type: 'uint8array' });
	}
	const kept = (shape: VisioPage['shapes'][number]) => ({
		size: [shape.width, shape.height],
		fill: shape.style.fill,
		text: shape.text.plainText,
		runs: shape.text.runs.map(({ text, italic, color }) => ({ text, italic, color })),
		data: shape.shapeData,
		links: shape.hyperlinks,
	});

	it('formats the text of a position that was resized', async () => {
		const on = { pageId: '0', shapeId: T(4) };
		const resized = await apply(await template(), [
			{ type: 'resize-shape', ...on, width: 2, height: 1.2 },
		]);
		const page = await pageOf(
			await apply(resized, [{ type: 'format-text', ...on, horizontalAlign: 'left' }]),
		);
		const text = page.shapes.find((shape) => shape.id === T(4))!.text;
		const alignments = text.paragraphs?.map((paragraph) => paragraph.horizontalAlign);
		expect(new Set(alignments)).toEqual(new Set(['left']));
		expect(text.plainText).toBe('Name\nPosition');
	});

	it('says when the formulas of a position hold the formatting asked for', async () => {
		const bytes = await template();
		const bold = (shapeId: string): VisioEdit => ({
			type: 'format-text',
			pageId: '0',
			shapeId,
			bold: true,
		});
		await expect(editVsdx(bytes, [bold(T(4))])).rejects.toThrow(FORMATTING_COMPUTED);
		// Next to a shape that takes its formatting, nothing is refused.
		const line = (await pageOf(bytes)).connectors[0]!.fromShapeId;
		const mixed = await apply(bytes, [
			bold(T(4)),
			{ type: 'format-shape', pageId: '0', shapeId: line, lineColor: '#ff0000' },
		]);
		const shapes = (await pageOf(mixed)).shapes;
		expect(shapes.find((shape) => shape.id === line)!.style.lineColor.toLowerCase()).toBe(
			'#ff0000',
		);
		// Formatting the shape already has is no refusal.
		const regular = { ...bold(T(4)), bold: false } as VisioEdit;
		expect((await editVsdx(bytes, [regular])).changedParts).toEqual([]);
	});

	it('loses nothing of a position when its type changes, by command or by a subordinate', async () => {
		const bytes = await furnished();
		const before = await parseVsdx(bytes);
		const old = before.pages[0]!.shapes.find((shape) => shape.id === T(4))!;
		expect(old.shapeData?.find((row) => row.name === 'Budget')?.valueKind).toBe('currency');
		expect(old.hyperlinks?.map((link) => link.address)).toEqual(['https://example.test/team']);
		expect(kept(old)).toMatchObject({
			size: [2, 1.2],
			fill: '#ff0000',
			runs: [{ italic: true, color: '#0000ff' }],
		});
		for (const edits of [
			visioOrgChangeType(before.pages[0]!, T(4), 'Executive Belt')!,
			visioOrgAddPosition(before.pages[0]!, T(4), 'subordinate')!.edits,
		]) {
			const after = await parseVsdx(await apply(bytes, edits));
			const shape = after.pages[0]!.shapes.find((item) => item.id === T(4))!;
			expect(shape.name).toMatch(/^(?:Executive|Manager) Belt/);
			expect(kept(shape)).toEqual(kept(old));
			expect(after.comments).toMatchObject([{ text: 'Hiring', shapeId: T(4) }]);
		}
	});

	it('lets a type set by the menu of the shape itself give way to the chosen one', async () => {
		const bytes = await template();
		const zip = await JSZip.loadAsync(bytes);
		const path = 'visio/pages/page1.xml';
		const xml = await zip.file(path)!.async('string');
		const start = xml.indexOf(`<Shape ID="${T(4)}"`);
		const at = xml.indexOf('<Section', start);
		zip.file(
			path,
			`${xml.slice(0, at)}<Section N="User"><Row N="ShapeType"><Cell N="Value" V="0"/></Row></Section>${xml.slice(at)}`,
		);
		const typed = await zip.generateAsync({ type: 'uint8array' });
		const saved = await pageXml(
			await apply(typed, visioOrgChangeType(await pageOf(typed), T(4), 'Manager Belt')!),
		);
		const own = saved.slice(saved.indexOf(`<Shape ID="${T(4)}"`));
		expect(own.slice(0, own.indexOf('<Shapes>'))).not.toContain('ShapeType');
	});

	it('refuses, naming the reason, before it changes anything', async () => {
		const bytes = await template();
		const zip = await JSZip.loadAsync(bytes);
		const path = 'visio/pages/page1.xml';
		const xml = await zip.file(path)!.async('string');
		const start = xml.indexOf(`<Shape ID="${T(4)}"`);
		const at = xml.indexOf('<Cell', start);
		zip.file(path, `${xml.slice(0, at)}<Cell N="LockReplace" V="1"/>${xml.slice(at)}`);
		const locked = await zip.generateAsync({ type: 'uint8array' });
		await expect(
			apply(locked, visioOrgChangeType(await pageOf(locked), T(4), 'Manager Belt')!),
		).rejects.toThrow(/protected against replacement/);
	});

	const glue = (
		shapeId: string,
		endpoint: 'begin' | 'end',
		target: string,
		point: number,
	): VisioEdit => ({ type: 'glue-connector', pageId: '0', shapeId, endpoint, target, point });
	const cellsOf = (page: VisioPage, line: string) =>
		Object.fromEntries(
			page.connectors
				.filter((row) => row.fromShapeId === line)
				.map((row) => [row.fromCell, `${row.toShapeId} ${row.toCell}`]),
		);
	const lineOf = (page: VisioPage, id: string) =>
		page.connectors.find((row) => row.toShapeId === id)!.fromShapeId;

	it('glues the line to the side of an assistant, and to the points of one no longer', async () => {
		const bytes = await template();
		const before = await pageOf(bytes);
		const line = lineOf(before, T(4));
		const assistant = await apply(bytes, visioOrgChangeType(before, T(4), 'Assistant Belt')!);
		const page = await pageOf(assistant);
		expect(visioOrgHierarchy(page).parentOf(T(4))).toBe(T(1));
		// It stands to the left of its manager's line, which enters it on the right.
		expect(centre(page, T(4)).x).toBeLessThan(centre(page, T(1)).x);
		expect(cellsOf(page, line)).toEqual({
			BeginX: `${T(1)} Connections.X4`,
			EndX: `${T(4)} Connections.X3`,
		});
		// Layout puts it to the right, and the line enters it on the left then.
		const tidy = await apply(assistant, visioOrgReLayout(page)!);
		const right = await pageOf(tidy);
		expect(centre(right, T(4)).x).toBeGreaterThan(centre(right, T(1)).x);
		expect(cellsOf(right, line).EndX).toBe(`${T(4)} Connections.X2`);
		const after = await pageOf(
			await apply(assistant, visioOrgChangeType(page, T(4), 'Position Belt')!),
		);
		expect(cellsOf(after, line)).toEqual({
			BeginX: `${T(1)} Connections.X4`,
			EndX: `${T(4)} Connections.X1`,
		});
	});

	it('glues a line drawn from the subordinate up to its manager again too', async () => {
		const before = await pageOf(await template());
		const line = lineOf(before, T(4));
		const drawn = await apply(await template(), [
			// By way of another position: the two ends are never on one shape.
			glue(line, 'begin', T(5), 0),
			glue(line, 'end', T(1), 3),
			glue(line, 'begin', T(4), 0),
		]);
		const assistant = await apply(
			drawn,
			visioOrgChangeType(await pageOf(drawn), T(4), 'Assistant Belt')!,
		);
		const page = await pageOf(assistant);
		expect(cellsOf(page, line)).toMatchObject({
			BeginX: `${T(4)} Connections.X3`,
			EndX: `${T(1)} Connections.X4`,
		});
		const after = await pageOf(
			await apply(assistant, visioOrgChangeType(page, T(4), 'Position Belt')!),
		);
		expect(cellsOf(after, line)).toEqual({
			BeginX: `${T(4)} Connections.X1`,
			EndX: `${T(1)} Connections.X4`,
		});
	});

	it('draws the line of an assistant as Visio 16 does: down from the manager, then into its side', async () => {
		// In a chart its Organization Chart Wizard built: glued to Bottom and, by way of Float, to Left;
		// to Right for an assistant its Re-layout put on the other side. See docs/project/parity-done.md.
		const bytes = await template();
		const plan = visioOrgAddPosition(await pageOf(bytes), T(1), 'assistant')!;
		const after = await apply(bytes, plan.edits);
		const page = await pageOf(after);
		expect(cellsOf(page, lineOf(page, plan.newId))).toEqual({
			BeginX: `${T(1)} Connections.X4`,
			EndX: `${plan.newId} Connections.X2`,
		});
		const { begin, end } = lineEnds(page, await pageXml(after), plan.newId);
		const [manager, at] = [centre(page, T(1)), centre(page, plan.newId)];
		expect([begin.x, begin.y]).toEqual([
			expect.closeTo(manager.x, 5),
			expect.closeTo(manager.y - manager.height / 2, 5),
		]);
		expect(end.y).toBeCloseTo(at.y, 5);
		expect(end.x).toBeLessThan(at.x);
		const line = page.shapes.find((shape) => shape.id === lineOf(page, plan.newId))!;
		// One bend: level with the assistant, under the manager.
		expect(line.geometry.flatMap(({ path }) => path.match(/[ML]/g) ?? [])).toHaveLength(3);
	});

	it('leaves the lines to the subordinates of a position that becomes an assistant', async () => {
		const page = await pageOf(await template());
		const glued = visioOrgChangeType(page, T(1), 'Assistant Belt')!.flatMap((edit) =>
			edit.type === 'glue-connector' ? [edit.shapeId] : [],
		);
		expect(new Set(glued)).toEqual(
			new Set(
				page.connectors
					.filter((row) => row.toShapeId === T(1) && /^End/.test(row.fromCell))
					.map((row) => row.fromShapeId),
			),
		);
	});

	it('resizes a Belt master instance, keeping the saved text extent for the text pass', async () => {
		const bytes = await template();
		const result = await editVsdx(bytes, [
			{ type: 'resize-shape', pageId: '0', shapeId: T(4), width: 2, height: 1.2 },
		]);
		const page = await pageOf(result.bytes);
		const shape = page.shapes.find((item) => item.id === T(4))!;
		expect([shape.width, shape.height]).toEqual([2, 1.2]);
		// The belt and the photo frame follow the new size, as Visio recalculates them.
		const widths: number[] = [];
		const walk = (list: typeof page.shapes) =>
			list.forEach((item) => {
				widths.push(item.width);
				walk(item.children);
			});
		walk(shape.children);
		expect(widths.some((width) => Math.abs(width - 2) < 1e-6)).toBe(true);
		// The photo frame's PinY is the value Visio 16 computes for a 2 x 1.2 in Position Belt
		// (read over COM: MAX(Height*0.5, BeltSize*1.5 + frame/2 + LineWeight/2) = 0.6338172572).
		const xml = await pageXml(result.bytes);
		const frameXml = xml.slice(xml.indexOf('<Shape ID="74"'));
		expect(Number(/N="PinY" V="([^"]+)"/.exec(frameXml)![1])).toBeCloseTo(0.6338172572, 9);
		expect(result.diagnostics.map((item) => item.code)).toContain('edit-text-size-kept');
		// The glued reporting line still ends on the resized position's Top point.
		const line = lineEnds(page, xml, T(4));
		const at = centre(page, T(4));
		expect(line.end.y).toBeCloseTo(at.y + at.height / 2, 2);
	});
});
