import type { OlePptxElement, OleSheetGrid } from 'ooxml-core/pptx';
import { describe, expect, it, vi } from 'vitest';

import { createOleContentController } from './ole-content-controller';

type Tools = Awaited<ReturnType<NonNullable<Parameters<typeof createOleContentController>[0]>>>;

/** An embedded workbook whose payload is its cells, as `data:a,b`. */
const workbook = (cells: string, id = 'ole1'): OlePptxElement => ({
	id,
	type: 'ole',
	x: 0,
	y: 0,
	width: 1,
	height: 1,
	oleObjectType: 'excel',
	oleEmbeddedData: `data:${cells}`,
});
const cellsOf = (element: OlePptxElement) => element.oleEmbeddedData!.slice(5).split(',');
const gridOf = (element: OlePptxElement) =>
	({ rows: [{ cells: cellsOf(element).map((value) => ({ value })) }] }) as OleSheetGrid;

function fakeTools(overrides: Partial<Tools> = {}): Tools {
	return {
		getOleSheetGrid: async (element: OlePptxElement) => gridOf(element),
		applyOleSheetCellEdit: async (
			element: OlePptxElement,
			{ col, value }: { col: number; value: string },
		) => ({
			...element,
			oleEmbeddedData: `data:${cellsOf(element).with(col, value).join(',')}`,
			oleContentDirty: true,
		}),
		replaceOleFile: async (element: OlePptxElement, bytes: Uint8Array) => {
			if (!bytes.length) throw new Error('The replacement file is empty.');
			return { ...element, oleEmbeddedData: 'data:replaced', oleContentDirty: true };
		},
		...overrides,
	} as Tools;
}

const shownCells = (controller: ReturnType<typeof createOleContentController>) => {
	const { content } = controller.getSnapshot();
	return content?.kind === 'sheet' ? content.grid?.rows[0]?.cells.map((c) => c.value) : undefined;
};
const settled = (controller: ReturnType<typeof createOleContentController>) =>
	vi.waitFor(() => expect(controller.getSnapshot().loading).toBe(false));

describe('createOleContentController', () => {
	it('downloads nothing before the dialog opens, and says that it is loading until then', async () => {
		const load = vi.fn(async () => fakeTools());
		const controller = createOleContentController(load);
		expect(controller.getSnapshot()).toEqual({ loading: true });
		expect(load).not.toHaveBeenCalled();
		controller.open(workbook('1,2'), vi.fn());
		expect(controller.getSnapshot()).toEqual({ loading: true });
		await settled(controller);
		expect(shownCells(controller)).toEqual(['1', '2']);
	});

	it('downloads nothing for a plain file', () => {
		const load = vi.fn(async () => fakeTools());
		const controller = createOleContentController(load);
		controller.open({ ...workbook('1'), oleObjectType: 'pdf' }, vi.fn());
		expect(controller.getSnapshot()).toEqual({ loading: false });
		expect(load).not.toHaveBeenCalled();
	});

	it('says that the code did not load, and asks for it again when the dialog opens again', async () => {
		const load = vi.fn(async () => fakeTools());
		load.mockRejectedValueOnce(new Error('offline'));
		const controller = createOleContentController(load);
		controller.open(workbook('1'), vi.fn());
		await settled(controller);
		expect(controller.getSnapshot()).toEqual({
			loading: false,
			errorKey: 'pptx.common.loadFailed',
		});
		controller.close();
		controller.open(workbook('1'), vi.fn());
		await settled(controller);
		expect(controller.getSnapshot().errorKey).toBeUndefined();
		expect(shownCells(controller)).toEqual(['1']);
	});

	it('points to Replace File when the content cannot be read', async () => {
		const controller = createOleContentController(async () =>
			fakeTools({ getOleSheetGrid: () => Promise.reject(new Error('damaged')) }),
		);
		controller.open(workbook('1'), vi.fn());
		await settled(controller);
		expect(controller.getSnapshot()).toEqual({
			loading: false,
			errorKey: 'pptx.ole.editDialog.unsupported',
		});
	});

	it('shows the element that was opened last, whichever is read first', async () => {
		let finishFirst: (grid: OleSheetGrid) => void = () => {};
		const read = vi.fn(async (element: OlePptxElement) => gridOf(element));
		read.mockReturnValueOnce(new Promise((resolve) => (finishFirst = resolve)));
		const controller = createOleContentController(async () => fakeTools({ getOleSheetGrid: read }));
		controller.open(workbook('old'), vi.fn());
		await vi.waitFor(() => expect(read).toHaveBeenCalledOnce());
		controller.open(workbook('new', 'ole2'), vi.fn());
		await settled(controller);
		finishFirst(gridOf(workbook('old')));
		await Promise.resolve();
		expect(shownCells(controller)).toEqual(['new']);
	});

	it('keeps both of two edits made in quick succession', async () => {
		const controller = createOleContentController(async () => fakeTools());
		const commit = vi.fn();
		controller.open(workbook('1,2'), commit);
		await settled(controller);
		await Promise.all([controller.editCell(0, 0, 'a'), controller.editCell(0, 1, 'b')]);
		expect(commit).toHaveBeenCalledTimes(2);
		expect(commit.mock.lastCall?.[0]).toMatchObject({ oleEmbeddedData: 'data:a,b' });
	});

	it('leaves the fields alone after an edit that they already show', async () => {
		const controller = createOleContentController(async () => fakeTools());
		let element = workbook('1,2');
		const commit = (patch: Partial<OlePptxElement>) => {
			element = { ...element, ...patch };
			controller.open(element, commit);
		};
		controller.open(element, commit);
		await settled(controller);
		const changed = vi.fn();
		controller.subscribe(changed);
		await controller.editCell(0, 0, 'a');
		expect(element.oleEmbeddedData).toBe('data:a,2');
		expect(changed).not.toHaveBeenCalled();
		await controller.editCell(0, 0, '1');
		expect(element.oleEmbeddedData).toBe('data:1,2');
	});

	it('shows what the file holds when that is not what was typed', async () => {
		const controller = createOleContentController(async () =>
			fakeTools({
				applyOleSheetCellEdit: async (element) => ({
					...element,
					oleEmbeddedData: 'data:1.5',
					oleContentDirty: true,
				}),
			}),
		);
		controller.open(workbook('1'), vi.fn());
		await settled(controller);
		await controller.editCell(0, 0, '1.50');
		expect(shownCells(controller)).toEqual(['1.5']);
	});

	it('saves nothing for a field that was only visited', async () => {
		const controller = createOleContentController(async () => fakeTools());
		const commit = vi.fn();
		controller.open(workbook('1'), commit);
		await settled(controller);
		await controller.editCell(0, 0, '1');
		expect(commit).not.toHaveBeenCalled();
	});

	it('saves an edit also when the dialog closes meanwhile', async () => {
		const controller = createOleContentController(async () => fakeTools());
		const commit = vi.fn();
		controller.open(workbook('1'), commit);
		await settled(controller);
		const edit = controller.editCell(0, 0, 'a');
		controller.close();
		await edit;
		expect(commit).toHaveBeenCalledOnce();
		expect(controller.getSnapshot()).toEqual({ loading: true });
	});

	it('reports a change that was not saved, keeps the fields and forgets it after the next', async () => {
		const apply = vi.fn(fakeTools().applyOleSheetCellEdit);
		apply.mockRejectedValueOnce(new Error('too long'));
		const controller = createOleContentController(async () =>
			fakeTools({ applyOleSheetCellEdit: apply }),
		);
		controller.open(workbook('1'), vi.fn());
		await settled(controller);
		await controller.editCell(0, 0, 'a');
		expect(controller.getSnapshot().errorKey).toBe('pptx.ole.editDialog.saveError');
		expect(shownCells(controller)).toEqual(['1']);
		await controller.editCell(0, 0, 'a');
		expect(controller.getSnapshot().errorKey).toBeUndefined();
	});

	it('replaces the file, and says no when the file is empty or the dialog is gone', async () => {
		const controller = createOleContentController(async () => fakeTools());
		const commit = vi.fn();
		expect(await controller.replaceFile(new File(['x'], 'a.xlsx'))).toBe(false);
		controller.open(workbook('1'), commit);
		expect(await controller.replaceFile(new File([], 'a.xlsx'))).toBe(false);
		expect(controller.getSnapshot().errorKey).toBe('pptx.ole.editDialog.saveError');
		expect(await controller.replaceFile(new File(['x'], 'a.xlsx'))).toBe(true);
		const late = controller.replaceFile(new File(['y'], 'b.xlsx'));
		controller.close();
		expect(await late).toBe(false);
		expect(commit).toHaveBeenCalledTimes(2);
	});
});
