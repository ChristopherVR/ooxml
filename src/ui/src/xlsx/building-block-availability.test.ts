// @vitest-environment jsdom
import { afterEach, expect, it, vi } from 'vitest';
import { createWorkbook } from 'ooxml-core/xlsx';
import type { EditorContext, GridController } from 'ooxml-core/xlsx/ui';
import { defineXlsxEditor, XlsxEditorElement } from './component';

vi.mock('./grid', () => ({
	mountGrid(ctx: EditorContext) {
		const grid: GridController = {
			focus() {},
			scrollTo() {},
			invalidate() {},
			measureText: () => 0,
			beginEdit() {},
			commitEdit: () => true,
			cancelEdit() {},
			isEditing: () => false,
			zoom: () => 100,
			setZoom() {},
		};
		ctx.attachGrid(grid);
		return () => undefined;
	},
}));
defineXlsxEditor();
afterEach(() => document.body.replaceChildren());

function mount() {
	const editor = document.createElement('xlsx-editor') as XlsxEditorElement;
	editor.surfaceOnly = true;
	editor.workbook = createWorkbook({ sheets: ['First'] });
	document.body.append(editor);
	return editor;
}

it('agrees with enabled for every action and says why one cannot run', () => {
	const editor = mount();
	const { enabled, availability } = editor.getToolbarProps();
	for (const [id, state] of Object.entries(availability))
		expect([id, state.available]).toEqual([id, enabled[id as keyof typeof enabled]]);
	expect(availability.bold).toEqual({ available: true });
	expect(availability.undo).toEqual({ available: false, reason: 'nothing-to-undo' });
	expect(availability.redo).toEqual({ available: false, reason: 'nothing-to-redo' });
	expect(availability.formatCells).toEqual({ available: false, reason: 'no-host-action' });
	expect(availability.find).toEqual({ available: true });
});

it('reports read-only, hidden, protected and host-callback reasons', () => {
	const editor = mount();
	editor.hiddenActions = ['home.bold'];
	editor.surfaceActions = { onOpenFormatCells: () => undefined };
	let { availability } = editor.getToolbarProps();
	expect(availability.bold).toEqual({ available: false, reason: 'hidden' });
	expect(availability.formatCells).toEqual({ available: true });
	editor.workbook!.sheets[0]!.protection = { sheet: true };
	({ availability } = editor.getToolbarProps());
	expect(availability.applyFormatCells).toEqual({ available: false, reason: 'protected' });
	editor.readOnly = true;
	({ availability } = editor.getToolbarProps());
	expect(availability.italic).toEqual({ available: false, reason: 'read-only' });
	expect(availability.formatCells).toEqual({ available: false, reason: 'read-only' });
	expect(availability.replace).toEqual({ available: false, reason: 'read-only' });
});

it('is not-ready once the editor is removed', () => {
	const editor = mount();
	editor.remove();
	const { availability } = editor.getToolbarProps();
	expect(availability.find).toEqual({ available: false, reason: 'not-ready' });
	expect(availability.replace).toEqual({ available: false, reason: 'not-ready' });
	expect(availability.openShareDialog).toEqual({ available: false, reason: 'not-ready' });
});
