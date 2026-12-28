import { readFileSync } from 'node:fs';
import { expect, it } from 'vitest';
import type { VisioShape } from './model';
import { parseVsdx } from './parser';
import { emptySheet } from './sheet';
import { masterSheet, STYLE_CATEGORIES, styleSheet } from './style-inheritance';
import native from './__fixtures__/instance-style-native.json';
import styleCells from './__fixtures__/style-cells-native.json';

it('puts the own style of an instance before its master, as Visio does', async () => {
	const url = new URL('./__fixtures__/instance-style-native.vsdx', import.meta.url);
	const { pages } = await parseVsdx(new Uint8Array(readFileSync(url)));
	const all = (shapes: readonly VisioShape[]): VisioShape[] =>
		shapes.flatMap((shape) => [shape, ...all(shape.children)]);
	for (const [name, expected] of Object.entries(native)) {
		const { style, text, visibility } = all(pages[0]!.shapes).find(({ nameU }) => nameU === name)!;
		const [run] = text.runs;
		expect(
			{
				lineWidth: +style.lineWidth.toFixed(6),
				lineColor: style.lineColor,
				linePattern: style.linePattern,
				fill: style.fill,
				topMargin: +text.margins.top.toFixed(6),
				verticalAlign: text.verticalAlign,
				tabStop: +(text.defaultTabStop ?? 0.5).toFixed(6),
				nonPrinting: visibility?.nonPrinting,
				size: +run!.fontSize.toFixed(6),
				color: run!.color,
				align: text.paragraphs?.[0]?.horizontalAlign,
			},
			name,
		).toEqual(expected);
	}
});

it('takes every cell of a style from where Visio takes it', () => {
	const values = (names: readonly string[]) => new Map(names.map((name) => [name, { value: '1' }]));
	const sheet = { ...emptySheet(), cells: values(Object.values(styleCells).flat()) };
	const styles = new Map([['1', { sheet, attributes: new Map<string, string>() }]]);
	const context = { styles, styleCache: new Map(), report: () => {}, checkTime: () => {} };
	for (const category of STYLE_CATEGORIES) {
		const own = styleCells[category];
		const passed = category === 'FillStyle' ? [...own, ...styleCells.other] : own;
		expect([...styleSheet('1', category, context).cells.keys()].sort(), category).toEqual(
			[...passed].sort(),
		);
		// Where the instance has the style, the master keeps all but the cells of the category.
		const kept = masterSheet(sheet, new Map([[category, '1']]), styles).cells;
		expect([...sheet.cells.keys()].filter((name) => !kept.has(name)).sort()).toEqual(
			[...own].sort(),
		);
	}
});
