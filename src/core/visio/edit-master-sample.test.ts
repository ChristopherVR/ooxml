import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { editVsdx } from './edit';
import { pointSite } from './edit-connector-layout';
import { assertVisioMasterIndependence } from './edit-master-scope';
import { VisioPackage } from './package';
import { parseVsdx } from './parser';
import { cell, fixture, rectangle, shape } from './test-fixtures';
import { visioContainerUpkeep } from './ui/diagram-parts';
import { visioDuplicateCommand } from './ui/shape-duplicate';
import { visioMoveCommands } from './ui/shape-move';

// The gallery's flowchart: 69 shapes (steps, decisions, stencil connectors glued with
// _XFTRIGGER, legend swatches) on a document with dozens of styles.
const sample = () =>
	new Uint8Array(
		readFileSync(
			new URL('../../../samples/visio/order-to-delivery-flowchart.vsdx', import.meta.url),
		),
	);
const move = (shapeId: string, x: number, y: number) =>
	({ type: 'move-shape', pageId: '0', shapeId, x, y }) as const;

describe('master proof on the order-to-delivery sample', () => {
	it('moves a swimlane without exceeding the effective-cell construction budget', async () => {
		// Shape 6 is the Warehouse lane, 1 the frame. Each master was rebuilt (styles,
		// markup, template cells) for every instance, about 190,000 units against a 100,000 budget.
		for (const command of [move('6', 7.45, 4.95), move('1', 7, 8.4)])
			await expect(editVsdx(sample(), [command])).resolves.toHaveProperty('bytes');
	});

	it.each([
		{ id: '21', name: 'Pick and pack step', moved: [21] },
		{ id: '6', name: 'Warehouse lane', moved: [6, 17, 18, 21] },
		// Frame, both lists, all lanes, separators, headings and steps. The legend stays put.
		{ id: '1', name: 'frame', moved: Array.from({ length: 28 }, (_, i) => i + 1) },
	])(
		'moves the $name and keeps the stencil connectors glued after reopening',
		async ({ id, moved }) => {
			const bytes = sample();
			const page = (await parseVsdx(bytes)).pages[0]!;
			const delta = { x: 0.1, y: -0.1 };
			const commands = visioMoveCommands(page, [id], delta)!;
			const upkeep = visioContainerUpkeep(page, commands);
			const saved = await editVsdx(bytes, upkeep ? [...commands, upkeep] : commands);
			expect(saved.changedParts).toEqual(['visio/pages/page1.xml']);
			const after = (await parseVsdx(saved.bytes)).pages[0]!;
			const byId = new Map(after.shapes.map((item) => [item.id, item]));
			for (const before of page.shapes) {
				if (before.lineEnds) continue;
				const translated = moved.includes(Number(before.id));
				const pin = byId.get(before.id)!.rotation!;
				expect(pin.pinX).toBeCloseTo(before.rotation!.pinX + (translated ? delta.x : 0), 8);
				expect(pin.pinY).toBeCloseTo(before.rotation!.pinY + (translated ? delta.y : 0), 8);
			}
			expect(after.connectors).toEqual(page.connectors);
			expect(after.connectors).toHaveLength(36);
			for (const row of after.connectors) {
				const connector = byId.get(row.fromShapeId)!;
				const target = byId.get(row.toShapeId)!;
				const local =
					row.fromCell === 'BeginX' ? connector.lineEnds!.begin : connector.lineEnds!.end;
				const site = target.connectionPoints!.find((p) => p.index === row.toPart! - 100)!;
				const expected = pointSite(target, site.x, site.y).point;
				const actual = pointSite(connector, local.x, local.y).point;
				expect(actual.x).toBeCloseTo(expected.x, 8);
				expect(actual.y).toBeCloseTo(expected.y, 8);
			}
		},
	);

	it('duplicates a title block shape even when the new ID is referenced on the foreground page', async () => {
		const bytes = sample();
		const original = (await parseVsdx(bytes)).pages;
		const background = original.find((page) => page.name === 'Title block')!;
		const duplicate = visioDuplicateCommand(background, ['3'])!;
		expect(duplicate.copies).toEqual([{ shapeId: '3', newShapeId: '14' }]);
		expect(original[0]!.connectors.some((row) => row.toShapeId === '14')).toBe(true);
		const saved = await editVsdx(bytes, [duplicate]);
		expect(saved.changedParts).toEqual(['visio/pages/page3.xml']);
		const pages = (await parseVsdx(saved.bytes)).pages;
		const title = background.shapes.find((item) => item.id === '3')!;
		const copy = pages
			.find((item) => item.id === background.id)!
			.shapes.find((item) => item.id === '14')!;
		expect(copy.text.plainText).toBe(title.text.plainText);
		expect(copy.rotation!.pinX).toBeCloseTo(title.rotation!.pinX + duplicate.offsetX);
	});
});

describe('a master transform trigger on a page shape', () => {
	const dimensions = cell('PinX', 2) + cell('PinY', 3) + cell('Width', 2) + cell('Height', 1);
	const local = (id: string) => shape(id, dimensions + rectangle);
	// A stencil instance whose formula reads another shape's transform event, as glue does.
	const glued = shape('2', cell('BegTrigger', 2, '_XFTRIGGER(Sheet.1!EventXFMod)'), 'Master="7"');
	const group = (contents: string) =>
		shape('4', dimensions + `<Shapes>${contents}</Shapes>`, 'Type="Group"');
	const drawing = (contents: string) =>
		fixture({
			masters: [{ id: '7', shapes: shape('10', dimensions + rectangle) }],
			pages: [{ id: '0', contents: `<Shapes>${contents}</Shapes>` }],
		});
	const prove = async (bytes: Uint8Array, shapeId: string) => {
		const pkg = await VisioPackage.open(bytes);
		const root = await pkg.readXml('visio/pages/page1.xml', 'PageContents');
		return assertVisioMasterIndependence(
			pkg,
			new Map([['0', root]]),
			[move(shapeId, 5, 5)],
			() => {},
		);
	};

	it('is independent of a move of another shape', async () => {
		await expect(prove(await drawing(local('1') + glued + local('3')), '3')).resolves.toBeDefined();
	});
	it('depends on a move of the shape it reads, or of a group around it', async () => {
		await expect(prove(await drawing(local('1') + glued), '1')).rejects.toThrow(
			/edited page shape/,
		);
		await expect(prove(await drawing(group(local('1')) + glued), '4')).rejects.toThrow(
			/edited page shape/,
		);
	});
});
