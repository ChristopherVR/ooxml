import { afterEach, describe, expect, it, vi } from 'vitest';
import { gridChartWorkbook } from 'ooxml-core/xlsx/ui';
import { registerOfficeUi } from '../index';
import { ChartObjectEditor } from './viewer-chart-editor';
import type { ChartTarget, RasterizeSvg } from './viewer-insert-chart';

afterEach(() => document.body.replaceChildren());

// A scheme colour name read from the chart in an embedded workbook is looked
// up in the theme colours; a name that is only a member of Object.prototype is an unknown name.
const raster: RasterizeSvg = async () => ({
	width: 2,
	height: 2,
	rgba: new Uint8ClampedArray(16).fill(255),
});
const TARGET: ChartTarget = { pageId: '0', shapeId: '7', width: 4, height: 2.5, generation: 1 };

describe('chart object editor theme names', () => {
	it('resolves scheme colour names such as constructor like an unknown name', async () => {
		registerOfficeUi();
		const host = document.createElement('div');
		document.body.append(host);
		const editor = new ChartObjectEditor(
			host.attachShadow({ mode: 'open' }),
			vi.fn(async () => {}),
			raster,
		);
		const rows = [
			[null, 'A'],
			['x', 1],
		];
		const workbook = (await gridChartWorkbook(rows, 'column'))!;
		await editor.open('format', TARGET, workbook);
		const theme = editor.pane.theme!;
		expect(theme.scheme('accent1')).toMatch(/^#?[0-9a-f]{6}$/i);
		for (const name of ['constructor', '__proto__', 'toString', 'valueOf', 'hasOwnProperty']) {
			expect(theme.scheme(name)).toBe(theme.scheme('notAName'));
		}
	});
});
