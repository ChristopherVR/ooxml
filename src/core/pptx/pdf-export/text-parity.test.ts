import { expect, it } from 'vitest';
import { openPdf } from '../../pdf';
import { designTextWidthEm } from '../../text/font-metrics/advance-width';
import { exportPptxPdf } from './index';
import type { TextPptxElement } from '../core/types';

async function exportText(element: TextPptxElement) {
	const { bytes, report } = await exportPptxPdf({
		width: 300,
		height: 300,
		slides: [{ id: 'slide', rId: 'rId1', slideNumber: 1, elements: [element] }],
	});
	expect(report.omitted).toEqual([]);
	return (await openPdf(bytes)).page(0);
}

it('keeps authored advances when a standard PDF font replaces the requested face', async () => {
	const text = 'First Line Indentation';
	const { spans } = await exportText({
		type: 'text',
		id: 'substitution',
		x: 0,
		y: 0,
		width: 300,
		height: 40,
		text,
		textStyle: { fontFamily: 'Calibri', fontSize: 24 },
	});
	expect(spans[0]?.text).toBe(text);
	expect(spans[0]?.fontSize).toBeCloseTo(18);
	const em = designTextWidthEm(text, 'Calibri');
	expect(em).toBeDefined();
	expect(spans[0]?.width).toBeCloseTo(em! * 18, 2);
});

it('keeps Wingdings circle bullets and aligns their text at the authored indent', async () => {
	const marker = {
		text: '\uf06c ',
		style: { fontSize: 24 },
		bulletInfo: { char: '\uf06c', fontFamily: 'Wingdings', sizePercent: 45 },
	};
	const { spans } = await exportText({
		type: 'text',
		id: 'bullets',
		x: 0,
		y: 0,
		width: 240,
		height: 200,
		text: '\uf06c First\n\uf06c Second',
		textStyle: { fontSize: 24, bodyInsetLeft: 0 },
		textSegments: [
			{ ...marker, paragraphProperties: { paragraphIndent: 32 } },
			{ text: 'First', style: { fontSize: 24 } },
			{ text: '\n', style: {} },
			{ ...marker, paragraphProperties: { paragraphIndent: -32, paragraphSpacingBefore: 16 } },
			{ text: 'Second', style: { fontSize: 24 } },
		],
	});
	expect(spans.map(({ text }) => text)).toEqual(['●', 'First', '●', 'Second']);
	expect(spans[0]?.x).toBeCloseTo(0);
	expect(spans[2]?.x).toBeCloseTo(0);
	expect(spans[1]?.x).toBeCloseTo(24);
	expect(spans[3]?.x).toBeCloseTo(24);
	expect((spans[3]?.y ?? 0) - (spans[1]?.y ?? 0)).toBeCloseTo(33.6);
});

it('applies before-spacing once when a paragraph also contains a soft line break', async () => {
	const { spans } = await exportText({
		type: 'text',
		id: 'paragraph-spacing',
		x: 0,
		y: 0,
		width: 240,
		height: 200,
		text: 'First\nSecond\nThird',
		textStyle: { fontSize: 24 },
		textSegments: [
			{ text: 'First', style: {} },
			{ text: '\n', isParagraphBreak: true, style: {} },
			{ text: 'Second', style: {}, paragraphProperties: { paragraphSpacingBefore: 16 } },
			{ text: '\n', isLineBreak: true, style: {} },
			{ text: 'Third', style: {} },
		],
	});
	expect(spans.map(({ text }) => text)).toEqual(['First', 'Second', 'Third']);
	expect((spans[1]?.y ?? 0) - (spans[0]?.y ?? 0)).toBeCloseTo(33.6);
	expect((spans[2]?.y ?? 0) - (spans[1]?.y ?? 0)).toBeCloseTo(21.6);
});

it('lays out Latin text along the height of a vertical text frame', async () => {
	const { spans } = await exportText({
		type: 'text',
		id: 'vertical',
		x: 50,
		y: 20,
		width: 40,
		height: 200,
		text: 'Vertical label',
		textStyle: { fontSize: 24, textDirection: 'eaVert' },
	});
	expect(spans.map(({ text }) => text).join('')).toBe('Vertical label');
	expect(spans[0]?.angle).toBeCloseTo(-Math.PI / 2);
	expect(spans[0]?.x).toBeCloseTo(spans.at(-1)?.x ?? 0);
});

it('keeps the implicit 100 percent scale of a saved normal-autofit body', async () => {
	const { spans } = await exportText({
		type: 'text',
		id: 'stored-autofit',
		x: 0,
		y: 0,
		width: 240,
		height: 45,
		text: 'First\nSecond',
		rawXml: { 'p:txBody': { 'a:bodyPr': { 'a:normAutofit': '' } } },
		textStyle: { fontSize: 32, autoFitMode: 'normal' },
		textSegments: [
			{ text: 'First', style: {}, paragraphProperties: { lineSpacing: 1.5 } },
			{ text: '\n', style: {}, isParagraphBreak: true },
			{ text: 'Second', style: {}, paragraphProperties: { lineSpacing: 1.5 } },
		],
	});
	expect(spans.map(({ text, fontSize }) => [text, fontSize])).toEqual([
		['First', 24],
		['Second', 24],
	]);
	expect((spans[1]?.y ?? 0) - (spans[0]?.y ?? 0)).toBeCloseTo(43.2);
});
