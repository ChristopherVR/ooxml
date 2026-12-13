import { readFile } from 'node:fs/promises';

import JSZip from 'jszip';
import { expect, it } from 'vitest';

import {
	setTableElementCellSegments,
	tableCellSegments,
} from '../../editor/render/table-cell-rich-text';
import { tableCellSourceXml } from '../../editor/render/table-cell-source';
import { PptxHandler } from '../../index';

it('saves an explicit Normal spacing edit on a native table run without changing the other cells', async () => {
	const url = new URL('./fixtures/native-table-text-spacing.pptx', import.meta.url);
	const fixture = new Uint8Array(await readFile(url)).buffer;
	const handler = new PptxHandler();
	const reader = new PptxHandler();
	try {
		const deck = await handler.load(fixture);
		const slide = deck.slides[0];
		if (!slide) throw new Error('Missing native slide');
		const table = slide.elements.find((element) => element.type === 'table');
		const first = table?.tableData?.rows[0]?.cells[0];
		if (!table || !first) throw new Error('Missing native table cell');

		const segments = tableCellSegments(first, tableCellSourceXml(table, 0, 0));
		const authored = segments[0];
		expect(authored?.tableRun?.style.characterSpacing).toBe(600);
		if (!authored) throw new Error('Expected a native run to edit');
		authored.style = { ...authored.style, characterSpacing: 0 };
		slide.elements = slide.elements.map((element) =>
			element === table ? setTableElementCellSegments(table, 0, 0, segments) : element,
		);
		slide.isDirty = true;

		const saved = await handler.save(deck.slides);
		const zip = await JSZip.loadAsync(saved);
		const slideXml = await zip.file('ppt/slides/slide1.xml')?.async('text');
		expect(slideXml).toMatch(
			/<a:rPr\b[^>]*\bspc="0"[^>]*(?:\/>|><\/a:rPr>)\s*<a:t>Wide Text<\/a:t>/u,
		);
		const output = await reader.load(saved);
		const restored = output.slides[0]?.elements.find((element) => element.type === 'table');
		const rows = restored?.tableData?.rows;
		expect(rows?.map((row) => row.cells.map((cell) => cell.text))).toStrictEqual([
			['Wide Text', 'No spacing'],
			['Tight Text', 'Default Text'],
		]);
		expect(
			rows?.map((row) => row.cells.map((cell) => cell.textRuns?.[0]?.characterSpacing)),
		).toStrictEqual([
			[0, 0],
			[-200, undefined],
		]);
	} finally {
		handler.dispose();
		reader.dispose();
	}
});
