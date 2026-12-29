import { readFileSync } from 'node:fs';
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import evidence from './__fixtures__/data-graphic-owners-native.json';
import { captureVisioClipboard } from './clipboard';
import { createVsdx } from './create-document';
import { editVsdx } from './edit';
import type { VisioEdit } from './edit-commands';
import type { VisioDataGraphicItemSpec } from './edit-data-graphic-commands';
import type { VisioShape } from './model';
import { VisioPackage } from './package';
import { parseVsdx } from './parser';
import { visioDataGraphicItems } from './ui/data-graphic-items';
import { parseXml } from '../xml/index';
import { children } from './sheet';
import {
	visioDataGraphicEdits,
	visioPositionDataGraphicEdits,
	visioRemoveDataGraphicEdits,
} from './ui/data-graphics';
import { visioDuplicateCommand } from './ui/shape-duplicate';
import { visioChangeShapeRefusal } from './ui/shape-change';
import { visioGlueableShape } from './ui/connection-points';
import { visioLayerAssignState } from './ui/layer-assign';
import { visioResizeShape } from './ui/shape-resize';

/** Every kind of owner Visio 16 was asked about: see `__fixtures__/data-graphic-owners-native.md`. */
const file = (name: string) =>
	new Uint8Array(
		readFileSync(new URL(`./__fixtures__/data-graphic-owners-${name}.vsdx`, import.meta.url)),
	);
const OWNERS = ['1', '3', '4', '7', '11'];
/** The owners that are one shape in Visio: a drawn one and two instances. */
const SHAPES = ['1', '3', '4'];
const ITEMS: VisioDataGraphicItemSpec[] = [
	{ kind: 'text', field: 'Cost', position: 'bottom' },
	{ kind: 'bar', field: 'Cost', position: 'bottom', min: 0, max: 100 },
	{ kind: 'icon', field: 'Cost', position: 'top-right', min: 0, max: 100 },
];
const on = (shapeId: string, items = ITEMS): VisioEdit => ({
	type: 'set-data-graphic',
	pageId: '0',
	shapeId,
	items,
});
const run = async (bytes: Uint8Array, ...edits: VisioEdit[]) =>
	(await editVsdx(bytes, edits)).bytes;
const page = async (bytes: Uint8Array) => (await parseVsdx(bytes)).pages[0]!;
const pageXml = async (bytes: Uint8Array) =>
	new TextDecoder().decode(
		await (await VisioPackage.open(bytes)).readBytes('visio/pages/page1.xml'),
	);
function find(shapes: readonly VisioShape[], id: string): VisioShape {
	for (const shape of shapes) {
		if (shape.id === id) return shape;
		const inner = shape.children.length ? find(shape.children, id) : undefined;
		if (inner) return inner;
	}
	return undefined as never;
}
const shapeOf = async (bytes: Uint8Array, id: string) => find((await page(bytes)).shapes, id);
const callouts = (shape: VisioShape) =>
	shape.children.filter((child) => child.userCells?.some((cell) => cell.name === 'visDGField0'));
const cost = (shapeId: string, value: string): VisioEdit => ({
	type: 'set-shape-data',
	pageId: '0',
	shapeId,
	row: 'Cost',
	data: { label: 'Cost', prompt: '', type: 'number', format: '', value },
});
const place = (shape: VisioShape) => {
	const share = shape.userCells?.find((cell) => cell.name === 'PercentFilled')?.value;
	return [
		shape.name.replace(/\.\d+$/, ''),
		Number(shape.rotation!.pinX.toFixed(4)),
		Number(shape.rotation!.pinY.toFixed(4)),
		share === undefined ? null : Number(Number(share).toFixed(4)),
	];
};

describe('data graphics on stencil shapes and groups', () => {
	it('makes of each owner what Visio makes of it', async () => {
		const bytes = await run(file('original'), ...OWNERS.map((id) => on(id)));
		const xml = await pageXml(bytes);
		const source = await pageXml(file('original'));
		for (const { before, after } of evidence.owners) {
			const tag = (text: string) =>
				new RegExp(`<Shape ID=["']${after.id}["'][^>]*>(?:<Cell [^>]*/>|\\s)*`).exec(text)![0];
			const cell = (text: string) => text.match(/<Cell /g)?.length ?? 0;
			expect(tag(xml)).toMatch(new RegExp(`Type=["']${after.type}["']`));
			if (after.master) expect(tag(xml)).toMatch(new RegExp(`Master=["']${after.master}["']`));
			const added = after.cells.filter((item) => !before.cells.includes(item));
			expect(cell(tag(xml)) - cell(tag(source))).toBe(added.length);
			for (const item of added) {
				const [, name, value, formula] = /^(\w+)=(\S*)(?: (.*))?$/.exec(item)!;
				expect(tag(xml)).toContain(
					`<Cell N="${name}" V="${value}"${formula ? ` F="${formula}"` : ''}/>`,
				);
			}
			const shape = await shapeOf(bytes, after.id);
			// The members it had stay; each callout is an instance of a callout master.
			expect(shape.children).toHaveLength(before.members.length + ITEMS.length);
			expect(callouts(shape).every((child) => child.masterId)).toBe(true);
			expect(after.members.filter((member) => member.ownMaster)).toHaveLength(1);
			expect(shape.text.plainText).toBe((await shapeOf(file('original'), after.id)).text.plainText);
		}
	});

	it('places and fills the callouts as Visio works them out, before and after a change', async () => {
		let bytes = await run(file('original'), ...OWNERS.map((id) => on(id)));
		for (const phase of ['before', 'after'] as const) {
			if (phase === 'after')
				for (const id of OWNERS)
					bytes = await run(bytes, cost(id, '20'), {
						type: 'set-sheet-cell',
						pageId: '0',
						shapeId: id,
						cell: 'Width',
						formula: '1.8 in',
					});
			for (const id of OWNERS)
				expect(callouts(await shapeOf(bytes, id)).map(place)).toEqual(
					evidence.ours[phase]
						.filter((row) => String(row.owner) === id)
						.map((row) => [row.callout, row.x, row.y, row.share]),
				);
		}
	});

	it('gives the shape back as it was when the graphic is removed', async () => {
		const source = file('original');
		const bytes = await run(
			await run(source, ...OWNERS.map((id) => on(id))),
			...OWNERS.map((id) => on(id, [])),
		);
		const body = async (bytes: Uint8Array) =>
			(await pageXml(bytes))
				.slice(20)
				.replace(/^[^>]*>\s*/, '')
				.replace(/'/g, '"')
				.replace(/\r/g, '')
				.replace(/>\s+</g, '><');
		expect(await body(bytes)).toBe(await body(source));
	});

	it('leaves a lock and a double-click of the shape alone', async () => {
		const locked = await run(
			file('original'),
			{ type: 'set-sheet-cell', pageId: '0', shapeId: '3', cell: 'Prop.Cost', formula: '5' },
			{ type: 'set-shape-protection', pageId: '0', shapeId: '3', locks: { width: true } },
		);
		const bytes = await run(await run(locked, on('3')), on('3', []));
		expect(await pageXml(bytes)).toContain('LockWidth');
		expect((await shapeOf(bytes, '3')).shapeData![0]!.value).toBe(5);
	});

	it('reads and refreshes a graphic of ours that Visio saved', async () => {
		const saved = file('resaved');
		expect(await pageXml(saved)).not.toContain('msvCalloutType');
		for (const id of OWNERS) {
			expect(visioDataGraphicItems(await page(saved), id).map((item) => item.kind)).toEqual([
				'text',
				'bar',
				'icon',
			]);
			const [text, bar] = callouts(await shapeOf(await run(saved, cost(id, '55')), id));
			expect(text!.text.plainText.trim()).toBe('Cost: 55');
			expect(bar!.userCells!.find((cell) => cell.name === 'PercentFilled')!.value).toBe('0.55');
		}
	});

	it('refuses a member of an instance and a row the shape does not have', async () => {
		await expect(run(file('original'), on('12'))).rejects.toMatchObject({
			code: 'UNSUPPORTED_DATA_GRAPHIC',
		});
		await expect(
			run(file('original'), on('3', [{ kind: 'text', field: 'Missing' }])),
		).rejects.toMatchObject({ code: 'EDIT_TARGET_NOT_FOUND' });
	});

	it('leaves a graphic that Visio made alone and says why', async () => {
		// Its callouts have no field row of ours, and its master another identity.
		const made = await run(file('original'), ...OWNERS.map((id) => on(id)));
		const zip = await JSZip.loadAsync(made);
		const path = 'visio/pages/page1.xml';
		const xml = await zip.file(path)!.async('string');
		zip.file(path, xml.replaceAll('visDGField0', 'visDGCalloutItem'));
		const bytes = await zip.generateAsync({ type: 'uint8array' });
		const source = await page(bytes);
		for (const id of OWNERS) {
			await expect(run(bytes, on(id)), id).rejects.toThrow(/made in Visio/);
			await expect(run(bytes, on(id, [])), id).rejects.toThrow(/made in Visio/);
			// The dialog gets the reason too.
			const edits = visioDataGraphicEdits(source, [id], { kind: 'text', field: 'Cost' });
			await expect(run(bytes, ...edits), id).rejects.toThrow(/made in Visio/);
			expect(visioRemoveDataGraphicEdits(source, [id])).toEqual([]);
		}
		// One without callouts, as Color by Value makes it, stays too.
		zip.file(
			path,
			xml.replace(/<Shape [^>]*Master="\d+"[^>]*>(?:(?!<Shape ).)*?visDGField0.*?<\/Shape>/gs, ''),
		);
		const colored = await zip.generateAsync({ type: 'uint8array' });
		expect(await pageXml(colored)).not.toContain('visDGField0');
		await expect(run(colored, on('1'))).rejects.toThrow(/made in Visio/);
		const beside = visioDataGraphicEdits(await page(colored), ['1'], {
			kind: 'text',
			field: 'Cost',
		});
		const marked = await run(colored, ...beside);
		expect(await pageXml(marked)).toMatch(/visDGDisplayFormat/);
		expect((await page(marked)).shapes).toHaveLength((await page(colored)).shapes.length + 1);
	});

	it('leaves a graphic to the master that holds it', async () => {
		const zip = await JSZip.loadAsync(file('original'));
		const path = 'visio/masters/master1.xml';
		const master = await zip.file(path)!.async('string');
		const row = `<Row N='visDGDisplayFormat'><Cell N='Value' V='254'/></Row>`;
		expect(master).toContain("<Section N='Property'>");
		zip.file(
			path,
			master.replace(
				"<Section N='Property'>",
				`<Section N='User'>${row}</Section><Section N='Property'>`,
			),
		);
		const bytes = await zip.generateAsync({ type: 'uint8array' });
		await expect(run(bytes, on('3'))).rejects.toMatchObject({ code: 'UNSUPPORTED_DATA_GRAPHIC' });
	});
});

describe('designs of callouts', () => {
	const { items, before, after } = evidence.designs;
	const drawn = async (bytes: Uint8Array, id: string) => {
		const shape = await shapeOf(bytes, id);
		return callouts(shape).map((child) => [place(child)[0], place(child)[3] ?? null]);
	};
	/** Which paths of each callout the saved cells hide, and the sum of the X values. */
	const saved = async (bytes: Uint8Array) => {
		const root = parseXml(await pageXml(bytes)).documentElement;
		const all = (node: Element, tag: string) =>
			Array.from(node.getElementsByTagNameNS(root.namespaceURI, tag));
		const cellOf = (node: Element, name: string) =>
			children(node, 'Cell').find((cell) => cell.getAttribute('N') === name);
		return all(root, 'Shape')
			.filter((shape) => shape.getAttribute('Master') && !shape.getAttribute('MasterShape'))
			.map((shape) => {
				const paths = children(shape, 'Section').filter(
					(section) => section.getAttribute('N') === 'Geometry',
				);
				const rows = paths.flatMap((path) => children(path, 'Row'));
				return {
					name: (shape.getAttribute('NameU') ?? '').replace(/\.\d+$/, ''),
					hidden: paths.map((path) => cellOf(path, 'NoShow')?.getAttribute('V') ?? '0').join(''),
					right: rows.reduce(
						(sum, row) => sum + Number(cellOf(row, 'X')?.getAttribute('V') ?? 0),
						0,
					),
				};
			});
	};

	it('shows and places the paths Visio does, before and after a change', async () => {
		let bytes = await run(file('original'), ...(items as VisioEdit[]));
		const compare = async (rows: typeof before, sizes: boolean) => {
			for (const id of OWNERS) {
				const wanted = rows.filter((row) => String(row.owner) === id);
				expect(await drawn(bytes, id)).toEqual(wanted.map((row) => [row.callout, row.share]));
			}
			// The text callout with a frame is the first master, which has no paths of its own to hide.
			const ours = (await saved(bytes)).filter(({ name }) => rows.some((r) => r.callout === name));
			expect(ours.map(({ name, hidden }) => [name, hidden])).toEqual(
				rows.map((row) => [row.callout, row.hidden]),
			);
			if (sizes)
				for (const [index, row] of rows.entries())
					expect(ours[index]!.right, row.callout).toBeCloseTo(row.right, 3);
		};
		await compare(before, true);
		bytes = await run(bytes, ...OWNERS.map((id) => cost(id, '20')));
		await compare(after, false);
	});

	it('keeps the design of an item that is moved, resized, copied or saved again', async () => {
		const bytes = await run(file('original'), ...(items as VisioEdit[]));
		const designs = async (source: Uint8Array, id: string) =>
			visioDataGraphicItems(await page(source), id).map((item) => item.design);
		expect(await designs(bytes, '3')).toEqual(['underline', 'slider', 'signal']);
		const moved = visioPositionDataGraphicEdits(await page(bytes), ['3'], 'top');
		expect(await designs(await run(bytes, ...moved), '3')).toEqual([
			'underline',
			'slider',
			'signal',
		]);
		const copied = await run(bytes, {
			type: 'duplicate-shapes',
			pageId: '0',
			copies: [{ shapeId: '3', newShapeId: '80' }],
			offsetX: 1,
			offsetY: 1,
		});
		expect(await designs(copied, '80')).toEqual(['underline', 'slider', 'signal']);
	});

	it('refuses a design of another kind', async () => {
		await expect(
			run(file('original'), on('1', [{ kind: 'bar', field: 'Cost', design: 'arrow' }])),
		).rejects.toMatchObject({ code: 'INVALID_EDIT' });
	});
});

describe('edits of a shape that has a data graphic', () => {
	const target = { pageId: '0' };
	const group = (id: string): VisioEdit[] => [
		{ type: 'create-rectangle', ...target, shapeId: '90', x: 7, y: 9, width: 1, height: 1 },
		{ type: 'group-shapes', ...target, shapeId: '91', memberIds: [id, '90'] },
	];
	const EDITS: Record<string, (id: string) => VisioEdit[][]> = {
		move: (shapeId) => [[{ type: 'move-shape', ...target, shapeId, x: 5, y: 8 }]],
		resize: (shapeId) => [[{ type: 'resize-shape', ...target, shapeId, width: 1.2, height: 0.8 }]],
		rotate: (shapeId) => [[{ type: 'rotate-shape', ...target, shapeId, angle: 0.5 }]],
		flip: (shapeId) => [[{ type: 'flip-shape', ...target, shapeId, axis: 'horizontal' }]],
		fill: (shapeId) => [
			[{ type: 'format-shape', ...target, shapeId, fillColor: '#5b9bd5', fillPattern: 1 }],
		],
		order: (shapeId) => [[{ type: 'reorder-shape', ...target, shapeId, order: 'front' }]],
		layers: (shapeId) => [
			[{ type: 'assign-layers', ...target, shapeIds: [shapeId], layerIds: ['0'] }],
		],
		duplicate: (shapeId) => [
			[
				{
					type: 'duplicate-shapes',
					...target,
					copies: [{ shapeId, newShapeId: '80' }],
					offsetX: 1,
					offsetY: 1,
				},
			],
		],
		group: (id) => [group(id)],
		'move its group': (id) => [
			group(id),
			[{ type: 'move-shape', ...target, shapeId: '91', x: 5, y: 8 }],
		],
		'rotate its group': (id) => [
			group(id),
			[{ type: 'rotate-shape', ...target, shapeId: '91', angle: 0.5 }],
		],
		'ungroup its group': (id) => [group(id), [{ type: 'ungroup-shape', ...target, shapeId: '91' }]],
	};
	const outcome = async (bytes: Uint8Array, id: string, steps: VisioEdit[][]) => {
		try {
			for (const edits of steps) bytes = await run(bytes, ...edits);
		} catch (error) {
			return { refused: (error as { code: string }).code };
		}
		const { rotation, width, height, style } = await shapeOf(bytes, id);
		return { bytes, rotation, width, height, fill: style.fill };
	};
	for (const [name, steps] of Object.entries(EDITS))
		it(`does the same to the shape: ${name}`, async () => {
			for (const id of ['1', '4', '11']) {
				const plain = await outcome(file('original'), id, steps(id));
				const { bytes, ...graphic } = await outcome(
					await run(file('original'), on(id)),
					id,
					steps(id),
				);
				delete (plain as { bytes?: Uint8Array }).bytes;
				expect(graphic, id).toEqual(plain);
				if (!bytes) continue;
				const owner = await shapeOf(bytes, id);
				expect(callouts(owner), id).toHaveLength(ITEMS.length);
				expect(callouts(owner)[0]!.width, id).toBeCloseTo(owner.width);
				if (name === 'duplicate')
					expect(callouts(await shapeOf(bytes, '80')), id).toHaveLength(ITEMS.length);
			}
		});

	it('follows the data of a shape inside a group', async () => {
		for (const id of OWNERS) {
			const grouped = await run(await run(file('original'), on(id)), ...group(id));
			const [text] = callouts(await shapeOf(await run(grouped, cost(id, '12')), id));
			expect(text!.text.plainText.trim()).toBe('Cost: 12');
		}
	});

	it('deletes the shape with its callouts, in a group too', async () => {
		for (const id of OWNERS) {
			const bytes = await run(await run(file('original'), on(id)), {
				type: 'delete-shape',
				...target,
				shapeId: id,
			});
			expect(await pageXml(bytes)).not.toContain('visDG');
		}
		const grouped = await run(await run(file('original'), on('4')), ...group('4'));
		const left = await run(grouped, { type: 'delete-shape', ...target, shapeId: '91' });
		expect(await pageXml(left)).not.toContain('visDG');
	});

	it('drops the items of a Shape Data row that is deleted', async () => {
		const bytes = await run(await run(file('original'), on('1')), {
			type: 'set-shape-data',
			...target,
			shapeId: '1',
			row: 'Cost',
			data: null,
		});
		expect((await shapeOf(bytes, '1')).kind).toBe('shape');
	});

	it('copies a stencil shape with its graphic, into another drawing as well', async () => {
		const source = await run(file('original'), on('4'));
		const clipboard = await captureVisioClipboard(source, '0', ['4']);
		expect(clipboard.shapes[0]!.xml).not.toContain('visDG');
		const pasted = await run(source, {
			type: 'paste-shapes',
			...target,
			clipboard,
			copies: [{ shapeId: '4', newShapeId: '70' }],
			offsetX: 1,
			offsetY: 0,
		});
		expect(callouts(await shapeOf(pasted, '70')).map(place)).toEqual(
			callouts(await shapeOf(source, '4')).map(place),
		);
		const drawn = await run(await createVsdx(), {
			type: 'create-rectangle',
			...target,
			shapeId: '1',
			x: 2,
			y: 2,
			width: 1,
			height: 1,
		});
		const withData = await run(await run(drawn, cost('1', '40')), on('1'));
		const local = await captureVisioClipboard(withData, '0', ['1']);
		const other = await run(drawn, {
			type: 'paste-shapes',
			...target,
			clipboard: local,
			copies: [{ shapeId: '1', newShapeId: '5' }],
			offsetX: 0,
			offsetY: 0,
		});
		expect(callouts(await shapeOf(other, '5'))).toHaveLength(3);
	});
});

describe('commands offered for a shape that has a data graphic', () => {
	it('gives new items to stencil shapes and groups as one graphic, not as marked shapes', async () => {
		const edits = visioDataGraphicEdits(await page(file('original')), OWNERS, {
			kind: 'text',
			field: 'Cost',
		});
		expect(edits.map((edit) => edit.type)).toEqual(OWNERS.map(() => 'set-data-graphic'));
	});

	it('offers for it what it offers for the shape alone', async () => {
		const plain = await page(file('original'));
		const graphic = await page(await run(file('original'), ...OWNERS.map((id) => on(id))));
		for (const id of OWNERS) {
			const offered = (source: typeof plain) => ({
				duplicate: !!visioDuplicateCommand(source, [id]),
				change: visioChangeShapeRefusal(source, [{ id }]),
				layers: visioLayerAssignState(source, [id]).ok,
				resize: !!visioResizeShape(source, id),
				glue: visioGlueableShape(source.shapes.find((shape) => shape.id === id)),
			});
			expect(offered(graphic), id).toEqual(offered(plain));
			if (SHAPES.includes(id)) expect(offered(graphic).glue).toBe(true);
		}
	});

	it('keeps marked shapes for lines and containers', async () => {
		const source = await page(file('original'));
		const line = source.shapes.find((shape) => shape.id === '14')!;
		line.shapeData = source.shapes[0]!.shapeData!;
		const edits = visioDataGraphicEdits(source, ['14'], { kind: 'text', field: 'Cost' });
		expect(edits.map((edit) => edit.type)).not.toContain('set-data-graphic');
	});
});
