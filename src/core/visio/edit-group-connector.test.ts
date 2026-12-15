import { readFileSync } from 'node:fs';
import JSZip from 'jszip';
import { expect, it } from 'vitest';
import reference from './__fixtures__/group-internal-connector.json';
import { editVsdx, type VisioEdit } from './edit';
import { cells, numeric } from './edit-geometry-cells';
import { shapeChain } from './edit-connector-world';
import { VisioPackage } from './package';
import { parseVsdx } from './parser';
import { attribute, children } from './sheet';
import { visioMovementShape } from './ui/shape-move';
import { visioResizeShape } from './ui/shape-resize';
import { visioRotationShape } from './ui/shape-rotation';
import { visioUngroupCommand } from './ui/shape-group';

// Captured by scripts/office/visio/record-visio-group-connector.ps1. The native page uses
// the same stencil and layer as the existing fixture, with the connector inside the group.
const pagePath = 'visio/pages/page1.xml';
const original = readFileSync(
	new URL('./__fixtures__/group-internal-connector.xml', import.meta.url),
	'utf8',
);
async function source(xml = original) {
	const zip = await JSZip.loadAsync(
		readFileSync(new URL('./__fixtures__/group-glued-connector.vsdx', import.meta.url)),
	);
	zip.file(pagePath, xml);
	return zip.generateAsync({ type: 'uint8array' });
}

async function check(bytes: Uint8Array, expected: number[]) {
	const page = (await parseVsdx(bytes)).pages[0]!;
	expect(page.connectors.map((row) => [row.fromShapeId, row.fromCell, row.toShapeId])).toEqual([
		['3', 'EndX', '2'],
		['3', 'BeginX', '1'],
	]);
	expect(visioMovementShape(page, '4')?.id).toBe('4');
	expect(visioResizeShape(page, '4')?.id).toBe('4');
	expect(visioRotationShape(page, '4')?.id).toBe('4');
	expect(visioUngroupCommand(page, ['4'])).toBeUndefined();
	const root = await (await VisioPackage.open(bytes)).readXml(pagePath);
	const line = shapeChain(root, '3')!;
	expect(line.map((shape) => attribute(shape, 'ID'))).toEqual(['4', '3']);
	const local = cells(line[1]!);
	const geometry = children(line[1], 'Section').find((row) => attribute(row, 'N') === 'Geometry');
	const bend = cells(children(geometry, 'Row').find((row) => attribute(row, 'IX') === '2')!);
	const actual = [
		...['BeginX', 'BeginY', 'EndX', 'EndY'].map((name) => numeric(local.get(name))),
		numeric(bend.get('X'), 0),
		numeric(bend.get('Y')),
		numeric(local.get('TxtPinX')),
		numeric(local.get('TxtPinY')),
	];
	for (const [index, value] of actual.entries()) expect(value).toBeCloseTo(expected[index]!, 6);
	expect(attribute(local.get('BegTrigger'), 'F')).toBe('_XFTRIGGER(Sheet.1!EventXFMod)');
	expect(attribute(local.get('EndTrigger'), 'F')).toBe('_XFTRIGGER(Sheet.2!EventXFMod)');
}
const group = { pageId: '0', shapeId: '4' };
const move: VisioEdit = { type: 'move-shape', ...group, x: 4, y: 6.5 };
const turn: VisioEdit = { type: 'rotate-shape', ...group, angle: 0.5 };
const resize: VisioEdit = {
	type: 'resize-shape',
	...group,
	width: 7,
	height: 4,
	anchor: { x: 0.5, y: 0.5 },
};
it('matches Visio 16 for a connector between two siblings through a move, turn and resize', async () => {
	let bytes: Uint8Array = await source();
	await check(bytes, reference.source);
	for (const [edit, measured] of [
		[move, reference.moved],
		[turn, reference.turned],
		[resize, reference.sized],
	] as const) {
		bytes = (await editVsdx(bytes, [edit])).bytes;
		await check(bytes, measured);
	}
});
it('keeps a connector inside its group and honours the endpoint and group locks', async () => {
	const broken = original
		.replace("ToSheet='2'", "ToSheet='4'")
		.replace('Sheet.2!EventXFMod', 'Sheet.4!EventXFMod');
	const page = (await parseVsdx(await source(broken))).pages[0]!;
	expect(visioMovementShape(page, '4')).toBeUndefined();
	await expect(editVsdx(await source(broken), [move])).rejects.toMatchObject({
		code: 'UNSUPPORTED_GROUP_EDIT',
	});
	const locked = original.replace(
		"<Cell N='BeginX'",
		"<Cell N='LockBegin' V='1'/><Cell N='BeginX'",
	);
	await expect(editVsdx(await source(locked), [turn])).rejects.toMatchObject({
		code: 'EDIT_PROTECTED_CELL',
	});
	await expect(
		editVsdx(await source(), [{ type: 'ungroup-shape', ...group }]),
	).rejects.toMatchObject({ code: 'UNSUPPORTED_GROUP_EDIT' });
});
