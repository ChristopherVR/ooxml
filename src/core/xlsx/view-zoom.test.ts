import { readFileSync } from 'node:fs';
import path from 'node:path';
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { getCell } from './cells';
import { createEditSession } from './edit/session';
import { loadXlsx } from './read/index';
import { VIEW_ZOOM_DEFAULT, zoomOfView } from './view-zoom';
import { createWorkbook } from './workbook';
import { saveXlsx } from './write/index';

const fixture = (name: string) =>
	new Uint8Array(readFileSync(path.join(import.meta.dirname, '__fixtures__', name)));

const sheetViewXml = async (bytes: Uint8Array): Promise<string> => {
	const zip = await JSZip.loadAsync(bytes);
	const xml = await zip.file('xl/worksheets/sheet1.xml')!.async('string');
	return /<sheetView\b[^>]*>/.exec(xml)![0];
};

describe('per-view zoom', () => {
	// excel-view-zooms.xlsx: saved by Excel (record-xlsx-view-zooms.ps1) with Page Layout view
	// shown after Normal 120, Page Layout 150 and Page Break Preview 80 were each set. Excel COM
	// also showed that a view never zoomed opens at 100% (Normal, Page Layout) and 60% (Page Break
	// Preview), and that Window.Zoom and Window.View leave Workbook.Saved true.
	it('reads the zoom of every view the way Excel writes it', async () => {
		const wb = await loadXlsx(fixture('excel-view-zooms.xlsx'));
		const view = wb.sheets[0]!.view;
		expect(view.mode).toBe('pageLayout');
		expect(view.zoom).toBe(150);
		expect(view.otherZooms).toEqual({ normal: 120, pageBreakPreview: 80 });
		expect(zoomOfView(view, 'normal')).toBe(120);
		expect(zoomOfView(view, 'pageLayout')).toBe(150);
		expect(zoomOfView(view, 'pageBreakPreview')).toBe(80);
	});

	it('uses Excel defaults for a view whose zoom is absent', async () => {
		const wb = await loadXlsx(fixture('excel-view-zoom-normal-only.xlsx'));
		const view = wb.sheets[0]!.view;
		expect(view.zoom).toBe(120);
		expect(zoomOfView(view, 'pageLayout')).toBe(VIEW_ZOOM_DEFAULT.pageLayout);
		expect(zoomOfView(view, 'pageBreakPreview')).toBe(60);
	});

	it('writes the same attributes Excel does and round-trips them', async () => {
		const wb = await loadXlsx(fixture('excel-view-zooms.xlsx'));
		const saved = await saveXlsx(wb);
		const tag = await sheetViewXml(saved);
		expect(tag).toContain('view="pageLayout"');
		expect(tag).toContain('zoomScale="150"');
		expect(tag).toContain('zoomScaleNormal="120"');
		expect(tag).toContain('zoomScalePageLayoutView="150"');
		expect(tag).toContain('zoomScaleSheetLayoutView="80"');
		const again = (await loadXlsx(saved)).sheets[0]!.view;
		expect(again.zoom).toBe(150);
		expect(again.otherZooms).toEqual({ normal: 120, pageBreakPreview: 80 });
	});

	it('restores each view own zoom when the view changes, without history', () => {
		const wb = createWorkbook();
		const session = createEditSession(wb);
		const changes: unknown[] = [];
		session.onChange((change) => changes.push(change));
		const view = () => wb.sheets[0]!.view;
		session.setViewState(0, { zoom: 120 });
		session.setViewState(0, { mode: 'pageLayout' });
		expect(view().zoom).toBe(100);
		session.setViewState(0, { zoom: 150 });
		session.setViewState(0, { mode: 'pageBreakPreview' });
		expect(view().zoom).toBe(60);
		session.setViewState(0, { zoom: 80 });
		session.setViewState(0, { mode: undefined });
		expect(view().mode).toBeUndefined();
		expect(view().zoom).toBe(120);
		session.setViewState(0, { mode: 'pageLayout' });
		expect(view().zoom).toBe(150);
		expect(zoomOfView(view(), 'pageBreakPreview')).toBe(80);
		// Excel leaves Workbook.Saved true and the undo stack alone for Window.Zoom and Window.View.
		expect(session.canUndo()).toBe(false);
		expect(changes.length).toBeGreaterThan(0);
		expect(changes).toSatisfy((list: { viewOnly?: boolean; structural: boolean }[]) =>
			list.every((change) => change.viewOnly === true && change.structural === true),
		);
	});

	it('records no history step and emits nothing when the zoom does not change', () => {
		const wb = createWorkbook();
		const session = createEditSession(wb);
		session.setCellInput(0, 0, 0, 'x');
		const before = session.undoLabel();
		const seen: unknown[] = [];
		session.onChange((change) => seen.push(change));
		session.setViewState(0, { zoom: 100 });
		expect(seen).toHaveLength(0);
		session.setViewState(0, { zoom: 133 });
		expect(seen).toHaveLength(1);
		expect(session.undoLabel()).toBe(before);
		session.undo();
		expect(wb.sheets[0]!.view.zoom).toBe(133);
		expect(getCell(wb.sheets[0]!, 0, 0)).toBeUndefined();
	});

	it('clamps zooms from a file and from a patch to 10 to 400 percent', async () => {
		const wb = createWorkbook();
		const session = createEditSession(wb);
		session.setViewState(0, { zoom: 5000 });
		expect(wb.sheets[0]!.view.zoom).toBe(400);
		session.setViewState(0, { zoom: 1 });
		expect(wb.sheets[0]!.view.zoom).toBe(10);
		const bytes = await saveXlsx(await loadXlsx(fixture('excel-view-zooms.xlsx')));
		const zip = await JSZip.loadAsync(bytes);
		const path = 'xl/worksheets/sheet1.xml';
		const xml = (await zip.file(path)!.async('string'))
			.replace('zoomScale="150"', 'zoomScale="9999"')
			.replace('zoomScaleNormal="120"', 'zoomScaleNormal="3"')
			.replace('zoomScaleSheetLayoutView="80"', 'zoomScaleSheetLayoutView="-5"');
		zip.file(path, xml);
		const view = (await loadXlsx(await zip.generateAsync({ type: 'uint8array' }))).sheets[0]!.view;
		expect(view.zoom).toBe(400);
		expect(view.otherZooms).toEqual({ normal: 10, pageBreakPreview: 10 });
	});

	it('keeps zooms through a save while Normal view is shown', async () => {
		const wb = createWorkbook();
		const session = createEditSession(wb);
		session.setViewState(0, { zoom: 120 });
		session.setViewState(0, { mode: 'pageLayout' });
		session.setViewState(0, { zoom: 150 });
		session.setViewState(0, { mode: undefined });
		const saved = await saveXlsx(wb);
		const tag = await sheetViewXml(saved);
		expect(tag).not.toContain('view=');
		expect(tag).toContain('zoomScale="120"');
		expect(tag).toContain('zoomScalePageLayoutView="150"');
		expect(tag).not.toContain('zoomScaleSheetLayoutView');
		const view = (await loadXlsx(saved)).sheets[0]!.view;
		expect(view.zoom).toBe(120);
		expect(zoomOfView(view, 'pageLayout')).toBe(150);
	});
});
