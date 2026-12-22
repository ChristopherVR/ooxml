import type { CellView } from 'ooxml-core/xlsx';
import { afterEach, describe, expect, it, vi } from 'vitest';
import { paintCell } from './cell-layer';
import { createTextMeasurer } from './measure';

type CellItem = Parameters<typeof paintCell>[2];

const FONT = '14.67px "Calibri", "Carlito", sans-serif';

/** The test DOM has no layout: every probe is 18px high, and each one is counted. */
function layout(height = '18px') {
	const probed: string[] = [];
	vi.spyOn(window, 'getComputedStyle').mockImplementation((node) => {
		probed.push((node as HTMLElement).style.font);
		return { height } as CSSStyleDeclaration;
	});
	return probed;
}

afterEach(() => vi.restoreAllMocks());

describe('the line height of text that borrows glyphs', () => {
	it('is the line of the cell font itself, read once', () => {
		const probed = layout();
		const measurer = createTextMeasurer(document);
		const before = document.body.childElementCount;
		for (const text of ['項目', 'テスト', '한국어', '合計 12', '✓'])
			expect(measurer.lineHeight(text, FONT)).toBe('18px');
		expect(probed).toHaveLength(1);
		expect(document.body.childElementCount).toBe(before);
	});

	it('is left alone for Latin text, which never asks for a layout', () => {
		const probed = layout();
		const measurer = createTextMeasurer(document);
		for (const text of ['4200', 'Total', 'Größe, œuvre', ''])
			expect(measurer.lineHeight(text, FONT)).toBe('normal');
		expect(probed).toHaveLength(0);
	});

	it('is read again after the fonts of the page changed', () => {
		const probed = layout();
		const measurer = createTextMeasurer(document);
		measurer.lineHeight('項目', FONT);
		measurer.clear();
		measurer.lineHeight('項目', FONT);
		expect(probed).toHaveLength(2);
	});

	it('is left alone where nothing is laid out', () => {
		layout('auto');
		expect(createTextMeasurer(document).lineHeight('項目', FONT)).toBe('normal');
		expect(createTextMeasurer(undefined).lineHeight('項目', FONT)).toBe('normal');
	});
});

describe('a painted cell', () => {
	const font = { family: 'Calibri', sizePx: 14.67, color: '#000' };
	const paint = (text: string, extra: Partial<CellView> = {}) => {
		const view = {
			text,
			font,
			hAlign: 'left',
			vAlign: 'bottom',
			borders: {},
			indentPx: 0,
			...extra,
		};
		const item = { key: '0:0', x: 0, y: 0, w: 64, h: 20, textLeft: 0, textWidth: 64, fontScale: 1 };
		const node = document.createElement('div');
		const lineHeight = (value: string, css: string) =>
			/[^\u0000-\u024f]/.test(value) ? `${Math.round(Number.parseFloat(css) * 1.2)}px` : 'normal';
		paintCell(document, node, { ...item, text, view } as unknown as CellItem, 100, lineHeight);
		return node.querySelector<HTMLElement>('.xg-t')!;
	};

	it('keeps the line height next to its font, which would reset it', () => {
		expect(paint('項目').style.lineHeight).toBe('18px');
		expect(paint('4200').style.lineHeight).toBe('normal');
	});

	it('gives each run the line of its own font', () => {
		const box = paint('A項目', {
			rich: [
				{ text: 'A', font },
				{ text: '項目', font: { ...font, sizePx: 20 } },
			],
		} as unknown as Partial<CellView>);
		const [latin, japanese] = box.querySelectorAll<HTMLElement>('.xg-tx > span');
		expect(latin!.style.lineHeight).toBe('normal');
		expect(japanese!.style.lineHeight).toBe('24px');
	});

	it('leaves upright vertical text to its columns', () => {
		expect(paint('項目', { verticalText: true } as Partial<CellView>).style.lineHeight).toMatch(
			/^(normal)?$/,
		);
	});
});
