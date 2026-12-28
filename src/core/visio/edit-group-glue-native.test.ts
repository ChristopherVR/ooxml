import { readFileSync } from 'node:fs';
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { editVsdx, type VisioEdit } from './edit';
import { visioGlueSites } from './edit-connector-glue';
import { transform } from './geometry';
import { parseVsdx } from './parser';
import { visioMovementShape } from './ui/shape-move';
import { visioResizeShape } from './ui/shape-resize';
import { visioQuarterTurnCommand } from './ui/shape-rotation';
import { visioUngroupCommand } from './ui/shape-group';
import { visioConnectorMovePreviews } from './ui/connector-preview';

/**
 * Visio 16 (COM) drew a group G (4) of two rectangles (1 at 2..3, 2 at 4..5, y 3..4), a free
 * rectangle 3 at 8..9 x 6..7 and a Dynamic connector 5 glued from member 1 to shape 3. It then
 * set the group's PinX +3, its Width x1.5 and Height x2 (about the centre pin) and its Angle to
 * 0.5 rad, reading the connector's BeginX/BeginY/EndX/EndY back after each step.
 */
const source = new Uint8Array(
	readFileSync(new URL('./__fixtures__/group-glued-connector.vsdx', import.meta.url)),
);
const visio = {
	start: [2.5, 4, 8, 6.5],
	moved: [5.5, 4, 8, 6.5],
	resized: [5.00000000000002, 4.5, 8, 6.5],
	rotated: [5.18362615716445, 3.92035561941825, 8, 6.5],
};

async function ends(bytes: Uint8Array): Promise<number[]> {
	const xml = await (await JSZip.loadAsync(bytes)).file('visio/pages/page1.xml')!.async('string');
	const shape = /<Shape ID=['"]5['"][\s\S]*?<\/Shape>/.exec(xml)![0];
	return ['BeginX', 'BeginY', 'EndX', 'EndY'].map((name) =>
		Number(new RegExp(`<Cell N=['"]${name}['"] V=['"]([^'"]*)['"]`).exec(shape)![1]),
	);
}
const expectEnds = (actual: number[], expected: number[]) =>
	expected.forEach((value, index) => expect(actual[index], `end ${index}`).toBeCloseTo(value, 6));

describe('a connector glued to a group member follows the group (Visio 16)', () => {
	const run = (bytes: Uint8Array, edit: VisioEdit) => editVsdx(bytes, [edit]).then((r) => r.bytes);
	it('reads the member through its group at the start', async () => {
		expectEnds(await ends(source), visio.start);
	});
	it('moves with the group', async () => {
		const moved = await run(source, {
			type: 'move-shape',
			pageId: '0',
			shapeId: '4',
			x: 6.5,
			y: 3.5,
		});
		expectEnds(await ends(moved), visio.moved);
	});
	it('follows a resize and a rotation of the group', async () => {
		const moved = await run(source, {
			type: 'move-shape',
			pageId: '0',
			shapeId: '4',
			x: 6.5,
			y: 3.5,
		});
		const resized = await run(moved, {
			type: 'resize-shape',
			pageId: '0',
			shapeId: '4',
			width: 4.5,
			height: 2,
			anchor: { x: 0.5, y: 0.5 },
		});
		expectEnds(await ends(resized), visio.resized);
		const rotated = await run(resized, {
			type: 'rotate-shape',
			pageId: '0',
			shapeId: '4',
			angle: 0.5,
		});
		expectEnds(await ends(rotated), visio.rotated);
	});
});

// Retarget the fixture's Dynamic connector to the group itself. These expectations come from
// the group's alignment box, separate from the Visio measurements for member glue above.
describe('a connector glued to the whole group', () => {
	const group = { pageId: '0', shapeId: '4' };
	const retarget = async () =>
		(
			await editVsdx(source, [
				{ type: 'glue-connector', pageId: '0', shapeId: '5', endpoint: 'begin', target: '4' },
			])
		).bytes;
	async function rewriteGlue(before: string, after: string) {
		const zip = await JSZip.loadAsync(await retarget());
		const path = 'visio/pages/page1.xml';
		const xml = await zip.file(path)!.async('string');
		expect(xml).toContain(before);
		zip.file(path, xml.replace(before, after));
		return zip.generateAsync({ type: 'uint8array' });
	}
	it.each(['PinX', 'PinY'])(
		'follows %s through a move, anchored resize and quarter turn',
		async (pin) => {
			const glued =
				pin === 'PinX'
					? await retarget()
					: await rewriteGlue('ToSheet="4" ToCell="PinX"', 'ToSheet="4" ToCell="PinY"');
			const page = (await parseVsdx(glued)).pages[0]!;
			expect(visioMovementShape(page, '4')?.kind).toBe('group');
			expect(visioResizeShape(page, '4')?.kind).toBe('group');
			expect(visioUngroupCommand(page, ['4'])).toBeDefined();
			const [preview] = visioConnectorMovePreviews(page, new Set(['4']), { x: 0, y: 3 });
			expect(preview!.points[0]!.x).toBeCloseTo(5);
			expect(preview!.points[0]!.y).toBeCloseTo(page.height - 6.5);
			const moved = await editVsdx(glued, [{ type: 'move-shape', ...group, x: 3.5, y: 6.5 }]);
			expectEnds(await ends(moved.bytes), [5, 6.5, 8, 6.5]);
			const resized = await editVsdx(moved.bytes, [
				{
					type: 'resize-shape',
					...group,
					width: 4,
					height: 2,
					anchor: { x: 0.5, y: 0.5 },
				},
			]);
			expectEnds(await ends(resized.bytes), [5.5, 6.5, 8, 6.5]);
			const turn = visioQuarterTurnCommand(
				(await parseVsdx(resized.bytes)).pages[0]!,
				'4',
				'left',
			)!;
			const rotated = await editVsdx(resized.bytes, [turn]);
			expectEnds(await ends(rotated.bytes), [4.5, 6.5, 8, 6.5]);
			const saved = (await parseVsdx(rotated.bytes)).pages[0]!;
			expect(saved.connectors).toEqual(page.connectors);
			expect(saved.connectors).toContainEqual(
				expect.objectContaining({
					fromShapeId: '5',
					fromCell: 'BeginX',
					toShapeId: '4',
					toCell: pin,
					toPart: 3,
				}),
			);
		},
	);
	it('refuses a connector whose trigger still names the member', async () => {
		const broken = await rewriteGlue(
			'_XFTRIGGER(Sheet.4!EventXFMod)',
			'_XFTRIGGER(Sheet.1!EventXFMod)',
		);
		await expect(
			editVsdx(broken, [{ type: 'move-shape', ...group, x: 3.5, y: 6.5 }]),
		).rejects.toMatchObject({ code: 'UNSUPPORTED_GEOMETRY_EDIT' });
	});
	it('keeps a new group point attached through a move, resize, turn and point renumbering', async () => {
		const added = await editVsdx(source, [
			{ type: 'add-connection-point', ...group, x: 0.5, y: 0 },
			{ type: 'add-connection-point', ...group, x: 1, y: 0.75 },
		]);
		const glued = await editVsdx(added.bytes, [
			{
				type: 'glue-connector',
				pageId: '0',
				shapeId: '5',
				endpoint: 'begin',
				target: '4',
				point: 1,
			},
		]);
		const page = (await parseVsdx(glued.bytes)).pages[0]!;
		expect(visioMovementShape(page, '4')?.kind).toBe('group');
		expect(visioResizeShape(page, '4')?.kind).toBe('group');
		expect(visioUngroupCommand(page, ['4'])).toBeDefined();
		const [preview] = visioConnectorMovePreviews(page, new Set(['4']), { x: 0, y: 3 });
		expect(preview!.points[0]!.x).toBeCloseTo(5);
		expect(preview!.points[0]!.y).toBeCloseTo(page.height - 6.75);
		const moved = await editVsdx(glued.bytes, [{ type: 'move-shape', ...group, x: 3.5, y: 6.5 }]);
		expectEnds((await ends(moved.bytes)).slice(0, 2), [5, 6.75]);
		const resize: VisioEdit = {
			type: 'resize-shape',
			...group,
			width: 4,
			height: 2,
			anchor: { x: 0.5, y: 0.5 },
		};
		const resized = await editVsdx(moved.bytes, [resize]);
		expectEnds((await ends(resized.bytes)).slice(0, 2), [5.5, 7]);
		const turn = visioQuarterTurnCommand((await parseVsdx(resized.bytes)).pages[0]!, '4', 'left')!;
		const turned = await editVsdx(resized.bytes, [turn]);
		expectEnds((await ends(turned.bytes)).slice(0, 2), [3, 8.5]);
		const renamed = await editVsdx(turned.bytes, [
			{ type: 'delete-connection-point', ...group, index: 0 },
		]);
		expect((await parseVsdx(renamed.bytes)).pages[0]!.connectors).toContainEqual(
			expect.objectContaining({
				fromCell: 'BeginX',
				toShapeId: '4',
				toCell: 'Connections.X1',
				toPart: 100,
			}),
		);
		const freed = await editVsdx(renamed.bytes, [
			{ type: 'delete-connection-point', ...group, index: 0 },
		]);
		expectEnds((await ends(freed.bytes)).slice(0, 2), [3, 8.5]);
		expect((await parseVsdx(freed.bytes)).pages[0]!.connectors).toHaveLength(1);
		// A separate master-instance reader of the same point is not the routed endpoint.
		const zip = await JSZip.loadAsync(moved.bytes);
		const path = 'visio/pages/page1.xml';
		const xml = await zip.file(path)!.async('string');
		const other = xml.replace(
			/(<Shape ID="5"[^>]*>)/,
			'$1<Cell N="TxtWidth" V="3" F="Sheet.4!Connections.X2"/>',
		);
		expect(other).not.toBe(xml);
		zip.file(path, other);
		await expect(
			editVsdx(await zip.generateAsync({ type: 'uint8array' }), [resize]),
		).rejects.toMatchObject({ code: 'EDIT_UNSUPPORTED_PACKAGE_DEPENDENCY' });
	});
	it('refuses missing group points, and ungrouping lets go of the glue to the group', async () => {
		await expect(
			editVsdx(source, [
				{
					type: 'glue-connector',
					pageId: '0',
					shapeId: '5',
					endpoint: 'begin',
					target: '4',
					point: 0,
				},
			]),
		).rejects.toMatchObject({ code: 'EDIT_TARGET_NOT_FOUND' });
		const glued = await retarget();
		const loose = await editVsdx(glued, [{ type: 'ungroup-shape', ...group }]);
		expectEnds(await ends(loose.bytes), await ends(glued));
		expect((await parseVsdx(loose.bytes)).pages[0]!.connectors).toEqual([
			expect.objectContaining({ fromCell: 'EndX', toShapeId: '3' }),
		]);
	});
});

describe('dynamic glue sites of a turned shape (Visio 16)', () => {
	it('sit where the lines through the centre cross the outline', () => {
		// A 1.5 x 2 rectangle at pin (2.75, 4) turned 0.5 rad; Visio read the glued ends back.
		const sites = visioGlueSites({
			width: 1.5,
			height: 2,
			transform: transform(2.75, 4, 0.75, 1, 0.5),
		});
		expect(sites[2]!.x).toBeCloseTo(2.75, 6);
		expect(sites[2]!.y).toBeCloseTo(5.13949392732455, 6);
		expect(sites[1]!.x).toBeCloseTo(3.60462044549341, 6);
		expect(sites[1]!.y).toBeCloseTo(4, 6);
		expect(sites[0]!.x).toBeCloseTo(2.75, 6);
		expect(sites[0]!.y).toBeCloseTo(2.86050607267545, 6);
	});
});
