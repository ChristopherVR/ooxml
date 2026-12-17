// @vitest-environment jsdom
// The lifecycle members every adapter shares through `mountEditor`: the load, mode and zoom
// events reach their callbacks with the documented arguments, and the handle's history, zoom,
// mode and active-sheet members reach the element.
import { afterEach, describe, expect, it, vi } from 'vitest';
import { createWorkbook } from '@christophervr/xlsx-core';
import { deferredHandle, mountEditor } from './index';
import { emit } from './test-support';

afterEach(() => document.body.replaceChildren());
const newHost = () => document.body.appendChild(document.createElement('div'));

describe('lifecycle events', () => {
	it('calls onLoad with the detail, onModeChange with the mode and onZoomChange with the percent', () => {
		const onLoad = vi.fn();
		const onModeChange = vi.fn();
		const onZoomChange = vi.fn();
		const binding = mountEditor(newHost(), { onLoad, onModeChange, onZoomChange });
		const workbook = createWorkbook();
		emit(binding.element, 'workbook-load', { workbook, fileName: 'a.xlsx', sheetCount: 1 });
		emit(binding.element, 'mode-change', { mode: 'view', locked: true });
		emit(binding.element, 'zoom-change', { zoom: 150, sheet: 0 });
		expect(onLoad).toHaveBeenCalledWith({ workbook, fileName: 'a.xlsx', sheetCount: 1 });
		expect(onModeChange).toHaveBeenCalledWith('view', { mode: 'view', locked: true });
		expect(onZoomChange).toHaveBeenCalledWith(150, { zoom: 150, sheet: 0 });
		binding.destroy();
		emit(binding.element, 'zoom-change', { zoom: 90, sheet: 0 });
		expect(onZoomChange).toHaveBeenCalledTimes(1);
	});

	it('reports a real mode switch and zoom change from the element', async () => {
		const onModeChange = vi.fn();
		const onZoomChange = vi.fn();
		const onReadOnlyChange = vi.fn();
		const binding = mountEditor(newHost(), {
			workbook: createWorkbook({ sheets: ['A', 'B'] }),
			onModeChange,
			onZoomChange,
			onReadOnlyChange,
		});
		binding.setMode('view');
		expect(binding.getMode()).toBe('view');
		expect(onModeChange).toHaveBeenLastCalledWith('view', { mode: 'view', locked: false });
		// The host's switch is reported, so a controlled `readOnly` parent can mirror it.
		expect(onReadOnlyChange).toHaveBeenLastCalledWith(true, expect.anything());
		binding.setMode('edit');
		expect(binding.getMode()).toBe('edit');
		binding.setZoom(130);
		await vi.waitFor(() => expect(onZoomChange).toHaveBeenCalledWith(130, { zoom: 130, sheet: 0 }));
		expect(binding.getZoom()).toBe(130);
		binding.setActiveSheet(1);
		expect(binding.getActiveSheet()).toBe(1);
		binding.destroy();
	});
});

describe('history and handle members', () => {
	it('forwards undo, redo, canUndo and canRedo to the element', () => {
		const binding = mountEditor(newHost());
		const calls: string[] = [];
		Object.assign(binding.element, {
			undo: () => calls.push('undo'),
			redo: () => calls.push('redo'),
			canUndo: () => true,
			canRedo: () => false,
		});
		binding.undo();
		binding.redo();
		expect(calls).toEqual(['undo', 'redo']);
		expect([binding.canUndo(), binding.canRedo()]).toEqual([true, false]);
		binding.destroy();
	});

	it('throws a clear error from the deferred handle before mount', () => {
		const handle = deferredHandle(() => undefined);
		expect(() => handle.getZoom()).toThrow(/not mounted/);
		expect(() => handle.setMode('view')).toThrow(/not mounted/);
		expect(() => handle.canUndo()).toThrow(/not mounted/);
	});
});
