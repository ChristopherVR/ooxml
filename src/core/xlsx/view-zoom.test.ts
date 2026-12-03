import { readFileSync } from 'node:fs';
import path from 'node:path';
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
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
	// shown after Normal 120, Page Layout 150 and Page Break Preview 80 were each set.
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

	it('restores each view own zoom when the view changes, with undo', () => {
		const wb = createWorkbook();
		const session = createEditSession(wb);
		const view = () => wb.sheets[0]!.view;
		session.setSheetView(0, { zoom: 120 });
		session.setSheetView(0, { mode: 'pageLayout' });
		expect(view().zoom).toBe(100);
		session.setSheetView(0, { zoom: 150 });
		session.setSheetView(0, { mode: 'pageBreakPreview' });
		expect(view().zoom).toBe(60);
		session.setSheetView(0, { zoom: 80 });
		session.setSheetView(0, { mode: undefined });
		expect(view().mode).toBeUndefined();
		expect(view().zoom).toBe(120);
		session.setSheetView(0, { mode: 'pageLayout' });
		expect(view().zoom).toBe(150);
		session.undo();
		expect(view().mode).toBeUndefined();
		expect(view().zoom).toBe(120);
		expect(zoomOfView(view(), 'pageBreakPreview')).toBe(80);
	});

	it('keeps zooms through a save while Normal view is shown', async () => {
		const wb = createWorkbook();
		const session = createEditSession(wb);
		session.setSheetView(0, { zoom: 120 });
		session.setSheetView(0, { mode: 'pageLayout' });
		session.setSheetView(0, { zoom: 150 });
		session.setSheetView(0, { mode: undefined });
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
