import { expect, it } from 'vitest';
import type { CellStyle } from '../../xlsx/model';
import { patchStyle } from '../../xlsx/styles';
import { DEFAULT_THEME, defaultCellStyle } from '../../xlsx/workbook';
import { detectedBasicModule } from './basic-module';
import { calcVbaHost } from './calc-host';
import { VbaHostObjects } from './host-objects';
import type { VbaWorksheetPort } from './office-excel';
import { VbaRunner } from './runner';
import { channel } from './test-channel';

async function run(body: string, locked = false, compatible = false) {
	const base = defaultCellStyle();
	base.font = { name: 'Liberation Sans', size: 10, color: { auto: true } };
	const styles = new Map<number, CellStyle>();
	let writes = 0,
		reads = 0;
	const lines: string[] = [];
	const sheet: VbaWorksheetPort = {
		name: 'Sales',
		read: () => null,
		write: () => {
			throw new Error('No data edits');
		},
		cellStyle(row, col) {
			reads++;
			return {
				style: styles.get(10 * row + col) ?? base,
				defaultFont: base.font,
				theme: DEFAULT_THEME,
			};
		},
		applyStyle({ start, end }, patch) {
			writes++;
			for (let i = start.row; i <= end.row; i++)
				for (let j = start.col; j <= end.col; j++) {
					const key = 10 * i + j;
					styles.set(key, patchStyle(styles.get(key) ?? base, patch));
				}
		},
		usedRange: () => ({ start: { row: 0, col: 0 }, end: { row: 0, col: 1 } }),
	};
	const objects = new VbaHostObjects();
	const bindings = calcVbaHost({
		name: () => 'Sales.ods',
		activeSheet: () => 0,
		readOnly: () => locked,
		sheets: () => [sheet],
	})(objects);
	const runner = new VbaRunner({
		start: channel,
		objects,
		debug: (line) => lines.push(line.trim()),
	});
	try {
		const assign = compatible ? 'Set ' : '';
		const source = `${compatible ? 'Option VBASupport 1\n' : ''}Sub Main()
Dim sheet As Object, a As Object, b As Object, both As Object
${assign}sheet = ThisComponent.Sheets.getByIndex(0)
${assign}a = sheet.getCellByPosition(0, 0)
${assign}b = sheet.getCellRangeByName("B1")
${assign}both = sheet.getCellRangeByName("A1:B1")
${body}
End Sub`;
		expect(
			(await runner.load({ ...bindings, modules: [detectedBasicModule('Test', source)] }))
				.diagnostics,
		).toEqual([]);
		return { result: await runner.run('Test.Main'), styles, lines, writes, reads };
	} finally {
		runner.dispose();
	}
}

it('uses RGB channel order for plain Basic and the VBA order for VBASupport', async () => {
	const paint = 'a.CharColor = RGB(18, 52, 86)';
	const plain = await run(`${paint}
Debug.Print Red(a.CharColor)
Debug.Print Green(a.CharColor)
Debug.Print Blue(a.CharColor)`);
	expect(plain).toMatchObject({ result: { ok: true }, lines: ['18', '52', '86'] });
	expect(plain.styles.get(0)?.font?.color).toEqual({ rgb: 'FF123456' });
	const vba = await run(paint, false, true);
	expect(vba.result).toMatchObject({ ok: true });
	expect(vba.styles.get(0)?.font?.color).toEqual({ rgb: 'FF563412' });
});

it('matches Calc UNO color order, font attributes, mixed defaults and twip rounding', async () => {
	const h = await run(`a.CellBackColor = &H123456
a.CharColor = &HABCDEF
a.CharWeight = com.sun.star.awt.FontWeight.BOLD
a.CharPosture = com.sun.star.awt.FontSlant.ITALIC
a.CharHeight = 14.23
a.CharFontName = "Georgia"
a.IsTextWrapped = True
Debug.Print a.CellBackColor
Debug.Print a.CharColor
Debug.Print a.CharWeight
Debug.Print a.CharPosture
Debug.Print a.CharHeight
Debug.Print a.CharFontName
Debug.Print a.IsTextWrapped
Debug.Print both.CellBackColor
Debug.Print both.IsCellBackgroundTransparent
Debug.Print both.CharColor
Debug.Print both.CharWeight
Debug.Print both.CharPosture
Debug.Print both.CharHeight
Debug.Print both.CharFontName
Debug.Print both.IsTextWrapped`);
	expect(h).toMatchObject({
		result: { ok: true },
		writes: 7,
		lines: [
			'1193046',
			'11259375',
			'150',
			'2',
			'14.25',
			'Georgia',
			'True',
			'-1',
			'True',
			'-1',
			'100',
			'0',
			'10',
			'Liberation Sans',
			'False',
		],
	});
	expect(h.styles.get(0)).toMatchObject({
		fill: { fgColor: { rgb: 'FF123456' } },
		font: { color: { rgb: 'FFABCDEF' }, bold: true, italic: true, size: 14.25, name: 'Georgia' },
	});
	expect(h.styles.has(1)).toBe(false);
});

it('formats a moved cursor and distinguishes automatic, transparent, black and white', async () => {
	const h = await run(`Dim c As Object
c = sheet.createCursor()
c.gotoEndOfUsedArea(True)
Call c.setPropertyValue("CharColor", 0)
Debug.Print c.getPropertyValue("CharColor")
a.CellBackColor = 0
b.CellBackColor = &H224466
Debug.Print both.IsCellBackgroundTransparent
b.IsCellBackgroundTransparent = False
Debug.Print b.CellBackColor
both.IsCellBackgroundTransparent = False
Debug.Print both.CellBackColor
both.CharColor = -1
both.CellBackColor = -1
Debug.Print b.CharColor
Debug.Print a.CellBackColor`);
	expect(h).toMatchObject({
		result: { ok: true },
		lines: ['0', 'True', '2245734', '16777215', '-1', '-1'],
	});
	for (const style of h.styles.values())
		expect(style).toMatchObject({ fill: { pattern: 'none' }, font: { color: { auto: true } } });
	expect(h.styles.size).toBe(2);
});

it.each([
	['a.CharWeight = 120', 5],
	['a.CharPosture = 1', 5],
	['a.CharHeight = 0', 5],
	['a.CharFontName = ""', 5],
	['a.CellBackColor = -2', 5],
	['a.CharColor = &H1000000', 5],
	['Call a.setPropertyValue("Value", 1)', 438],
	['Debug.Print a.getPropertyValue("Formula")', 438],
	['sheet.createCursor().CharColor = 0', 1004],
	['Debug.Print sheet.createCursor().CellBackColor', 1004],
] as const)(
	'refuses unsupported or oversized formats before accessing the grid for %s',
	async (body, number) => {
		expect(await run(body)).toMatchObject({
			result: { ok: false, error: { number } },
			reads: 0,
			writes: 0,
		});
	},
);

it('blocks format changes through the property setter on read-only workbooks', async () => {
	expect(await run('Call both.setPropertyValue("CharWeight", 150)', true)).toMatchObject({
		result: { ok: false, error: { number: 1004 } },
		writes: 0,
	});
});
