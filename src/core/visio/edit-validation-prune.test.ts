import { describe, expect, it } from 'vitest';
import { captureVisioClipboard } from './clipboard';
import { editVsdx, type VisioEdit } from './edit';
import { parseVsdx } from './parser';
import { cell, rectangle, shape } from './test-fixtures';
import { visioPasteCommand } from './ui/shape-clipboard';
import { drawingWithValidation, filterRules, nativeValidation } from './validation-test-fixtures';

const NONE = '4294967295';
const box = (id: string, x = 2, extra = '', attributes = 'Type="Shape"') =>
	shape(
		id,
		cell('PinX', x) +
			cell('PinY', 2) +
			cell('Width', 1) +
			cell('Height', 1) +
			cell('LocPinX', 0.5, 'Width*0.5') +
			cell('LocPinY', 0.5, 'Height*0.5') +
			cell('Angle', 0) +
			(extra || rectangle),
		attributes,
	);
const group = (id: string, members: string) =>
	box(id, 4, `<Shapes>${members}</Shapes>`, 'Type="Group"');

/** An ignored issue for each `page/shape`. */
const drawing = (targets: readonly string[], contents = box('1') + box('2', 4)) => {
	const validation = filterRules(['TRUE']);
	validation.issues = targets.map((target, index) => {
		const [pageId, shapeId] = target.split('/') as [string, string];
		return {
			id: String(index + 1),
			ignored: true,
			target: { pageId, shapeId },
			rule: { ruleSetId: '1', ruleId: '1' },
		};
	});
	return drawingWithValidation(validation, {
		pages: [
			{ id: '0', contents: `<Shapes>${contents}</Shapes>` },
			{ id: '5', contents: `<Shapes>${box('1')}${box('2', 4)}</Shapes>` },
		],
	});
};
const left = async (bytes: Uint8Array) =>
	((await parseVsdx(bytes)).validation?.issues ?? []).map(
		({ target }) => `${target!.pageId}/${target!.shapeId}`,
	);
/** One call to the editor for each list of edits. */
async function after(bytes: Uint8Array, ...calls: VisioEdit[][]) {
	for (const edits of calls) bytes = (await editVsdx(bytes, edits)).bytes;
	return left(bytes);
}
const remove = (shapeId: string, pageId = '0'): VisioEdit => ({
	type: 'delete-shape',
	pageId,
	shapeId,
});
const draw = (shapeId: string, pageId = '0'): VisioEdit => ({
	type: 'create-rectangle',
	pageId,
	shapeId,
	x: 1,
	y: 1,
	width: 1,
	height: 1,
});

describe('issues of what an edit removes', () => {
	it('deletes a shape Visio flagged, with its issues and in one edit', async () => {
		const bytes = nativeValidation('import-before');
		expect(await left(bytes)).toEqual(['0/1', '0/1']);
		const edited = await editVsdx(bytes, [remove('1')]);
		expect(edited.changedParts).toContain('visio/validation.xml');
		expect((await parseVsdx(edited.bytes)).pages[0]!.shapes).toEqual([]);
		expect(await left(edited.bytes)).toEqual([]);
		// The rules themselves stay.
		expect((await parseVsdx(edited.bytes)).validation!.ruleSets).toEqual(
			(await parseVsdx(bytes)).validation!.ruleSets,
		);
	});

	it('keeps those of another page, of other shapes and of the page itself', async () => {
		const bytes = await drawing(['0/1', '0/2', '5/2', `0/${NONE}`, `${NONE}/${NONE}`]);
		expect(await after(bytes, [remove('2')])).toEqual([
			'0/1',
			'5/2',
			`0/${NONE}`,
			`${NONE}/${NONE}`,
		]);
	});

	it('gives a new shape that takes the freed ID none of them', async () => {
		const bytes = await drawing(['0/2']);
		expect(await after(bytes, [remove('2')], [draw('2')])).toEqual([]);
	});

	it('forgets an issue Visio left behind once a shape is drawn, and not before', async () => {
		const bytes = await drawing(['0/3', '0/1']);
		const move: VisioEdit = { type: 'move-shape', pageId: '0', shapeId: '1', x: 3, y: 3 };
		expect(await after(bytes, [move])).toEqual(['0/3', '0/1']);
		expect(await after(bytes, [draw('3')])).toEqual(['0/1']);
	});

	it('gives a pasted or duplicated shape none of them', async () => {
		const bytes = await drawing(['0/2', '0/1']);
		const clipboard = await captureVisioClipboard(bytes, '0', ['2']);
		const cut = (await editVsdx(bytes, [remove('2')])).bytes;
		const page = (await parseVsdx(cut)).pages[0]!;
		const paste = visioPasteCommand(page, clipboard, { x: 0, y: 0 })!;
		expect(paste.copies).toEqual([{ shapeId: '2', newShapeId: '2' }]);
		expect(await after(cut, [paste])).toEqual(['0/1']);
		const copies = [{ shapeId: '1', newShapeId: '3' }];
		const duplicate: VisioEdit = {
			type: 'duplicate-shapes',
			pageId: '0',
			copies,
			offsetX: 1,
			offsetY: 0,
		};
		expect(await after(await drawing(['0/3', '0/1']), [duplicate])).toEqual(['0/1']);
	});

	it('goes with a deleted page, and not to the page that takes its ID', async () => {
		const bytes = await drawing(['5/1', `5/${NONE}`, '0/1']);
		const gone: VisioEdit = { type: 'delete-page', pageId: '5' };
		const page: VisioEdit = { type: 'insert-page', pageId: '5', afterPageId: '0', name: 'Copy' };
		expect(await after(bytes, [gone])).toEqual(['0/1']);
		expect(await after(bytes, [gone], [{ ...page, duplicate: true }])).toEqual(['0/1']);
		expect(await after(bytes, [gone, page])).toEqual(['0/1']);
	});

	it('gives a duplicated page no issues, also where the file names one', async () => {
		const copy: VisioEdit = {
			type: 'insert-page',
			pageId: '6',
			afterPageId: '5',
			name: 'Copy',
			duplicate: true,
		};
		expect(await after(await drawing(['6/1', '5/1']), [copy])).toEqual(['5/1']);
	});

	it('follows members through grouping, and goes with the group', async () => {
		const bytes = await drawing(['0/1', '0/2', '0/3']);
		const grouped: VisioEdit = {
			type: 'group-shapes',
			pageId: '0',
			shapeId: '3',
			memberIds: ['1', '2'],
		};
		const ungroup: VisioEdit = { type: 'ungroup-shape', pageId: '0', shapeId: '3' };
		expect(await after(bytes, [grouped])).toEqual(['0/1', '0/2']);
		const with3 = await drawing(['0/1', '0/7', '0/3'], group('3', box('1') + box('7', 1)));
		expect(await after(with3, [ungroup])).toEqual(['0/1', '0/7']);
	});
});
