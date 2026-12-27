import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import type { WordArtStyle } from '../../drawingml/word-art';
import { createEditSession, createWorkbook, loadXlsx, saveXlsx } from '../index';
import { exportXlsxPdf } from '../pdf-export/index';
import type { Workbook } from '../model';

const PART = 'xl/drawings/drawing1.xml';

/** The first style Excel's gallery writes, with parts the WordArt commands do not show. */
const RUN_PROPERTIES =
	'<a:ln w="22225" cmpd="dbl"><a:solidFill><a:schemeClr val="tx2"/></a:solidFill><a:prstDash val="solid"/><a:round/></a:ln>' +
	'<a:gradFill flip="none" rotWithShape="1"><a:gsLst><a:gs pos="0"><a:schemeClr val="accent2"><a:tint val="66000"/></a:schemeClr></a:gs>' +
	'<a:gs pos="100000"><a:srgbClr val="FF8800"><a:alpha val="60000"/></a:srgbClr></a:gs></a:gsLst>' +
	'<a:path path="circle"><a:fillToRect l="50000" t="50000" r="50000" b="50000"/></a:path><a:tileRect/></a:gradFill>' +
	'<a:effectLst><a:innerShdw blurRad="12700" dist="6350"><a:srgbClr val="333333"><a:alpha val="40000"/></a:srgbClr></a:innerShdw></a:effectLst>' +
	'<a:latin typeface="Impact"/>';

const body = (
	text: string,
	bodyPr = '<a:bodyPr wrap="none" anchor="b"><a:spAutoFit/></a:bodyPr>',
) =>
	`<xdr:txBody>${bodyPr}<a:lstStyle/><a:p><a:pPr algn="l"/>` +
	`<a:r><a:rPr lang="en-GB" sz="5400" b="1" cap="none" spc="50">${RUN_PROPERTIES}</a:rPr><a:t>${text}</a:t></a:r>` +
	`<a:endParaRPr lang="en-GB" sz="5400"/></a:p></xdr:txBody>`;

async function source(text = 'Your text', bodyPr?: string): Promise<Uint8Array> {
	const workbook = createWorkbook();
	createEditSession(workbook).addWordArt(
		0,
		{
			from: { row: 1, col: 1, rowOffset: 0, colOffset: 0 },
			ext: { cx: 3_600_000, cy: 1_000_000 },
		},
		{ text: 'x', style: { fill: '1769A5' } },
	);
	const zip = await JSZip.loadAsync(await saveXlsx(workbook));
	const xml = await zip.file(PART)!.async('string');
	zip.file(
		PART,
		xml.replace(/<xdr:txBody.*<\/xdr:txBody>/su, body(text, bodyPr)).replace(' txBox="1"', ''),
	);
	return zip.generateAsync({ type: 'uint8array' });
}

const shapeOf = (workbook: Workbook) => {
	const [drawing] = workbook.sheets[0]!.drawings;
	return drawing?.kind === 'unsupported' ? drawing.shape : undefined;
};

/** The drawing part of a saved workbook, without repeated namespace declarations. */
async function markup(workbook: Workbook): Promise<string> {
	const zip = await JSZip.loadAsync(await saveXlsx(workbook));
	return (await zip.file(PART)!.async('string')).replace(/ xmlns:\w+="[^"]*"/gu, '');
}

async function edited(change: (style: WordArtStyle) => WordArtStyle, text = 'Your text') {
	const workbook = await loadXlsx(await source());
	const before = await markup(workbook);
	const session = createEditSession(workbook);
	session.editWordArt(0, 0, { text, style: change(shapeOf(workbook)!.wordArt!) });
	const after = await markup(workbook);
	return { workbook, session, before, after };
}

describe('WordArt made in Excel', () => {
	it('shows its text, gradient, outline and shadow', async () => {
		const shape = shapeOf(await loadXlsx(await source()))!;
		expect(shape.text?.text).toBe('Your text');
		expect(shape.wordArt).toMatchObject({
			gradient: {
				path: 'circle',
				focus: [50000, 50000, 50000, 50000],
				stops: [{ position: 0 }, { position: 100000 }],
			},
			shadow: '333333',
		});
		expect(shape.wordArt?.outline).toMatch(/^[\dA-F]{6}$/u);
	});

	it('changes only the text', async () => {
		const { before, after, workbook, session } = await edited((style) => style, 'Sales 2026');
		expect(after).toBe(before.replace('Your text', 'Sales 2026'));
		session.undo();
		expect(await markup(workbook)).toBe(before);
	});

	it('writes nothing for an edit that changes nothing', async () => {
		const { before, after } = await edited((style) => style);
		expect(after).toBe(before);
	});

	it('keeps the width, compound and dash of an outline it recolours', async () => {
		const { after } = await edited((style) => ({ ...style, outline: '00AA00' }));
		expect(after).toContain('<a:ln w="22225" cmpd="dbl">');
		expect(after).toContain('<a:prstDash val="solid"/><a:round/>');
		expect(after).toContain('val="00AA00"');
		expect(after).not.toContain('val="tx2"');
		expect(after).toContain('<a:tint val="66000"/>');
		expect(after).toContain('<a:innerShdw blurRad="12700" dist="6350">');
	});

	it('keeps the path, tile and transparency of a gradient whose stop moves', async () => {
		const { after } = await edited((style) => {
			const [first, last] = style.gradient!.stops!;
			return {
				...style,
				gradient: { ...style.gradient!, stops: [{ ...first!, position: 20000 }, last!] },
			};
		});
		expect(after).toContain('pos="20000"');
		expect(after).toContain('path="circle"');
		expect(after).toContain('<a:tileRect/>');
		expect(after).toContain('flip="none"');
		expect(after).toContain('<a:alpha val="60000"/>');
		expect(after).toContain('<a:tint val="66000"/>');
		expect(after).toContain('cmpd="dbl"');
	});

	it('adds and removes a transform, and keeps the rest of the text body', async () => {
		const warp = { preset: 'textWave1', guides: [] };
		const { after, workbook, session } = await edited((style) => ({ ...style, warp }));
		expect(after).toContain('<a:prstTxWarp prst="textWave1"');
		expect(after).toContain('<a:spAutoFit/>');
		expect(after).toContain('wrap="none"');
		const { warp: _warp, ...flat } = shapeOf(workbook)!.wordArt!;
		session.editWordArt(0, 0, { text: 'Your text', style: flat });
		expect(await markup(workbook)).not.toContain('prst="textWave1"');
	});

	it('stays WordArt when its last effect is taken away', async () => {
		const { workbook } = await edited(() => ({ fill: '000000' }));
		const again = shapeOf(await loadXlsx(await saveXlsx(workbook)))!;
		expect(again.wordArt).toMatchObject({ fill: '000000' });
		expect(again.wordArt?.outline).toBeUndefined();
		expect(again.wordArt?.gradient).toBeUndefined();
	});

	it('writes more lines as paragraphs in the same letters', async () => {
		const { after, workbook } = await edited((style) => style, 'One\nTwo');
		expect(after.match(/<a:p>/gu)).toHaveLength(2);
		expect(after.match(/<a:latin typeface="Impact"\/>/gu)).toHaveLength(2);
		expect(shapeOf(await loadXlsx(await saveXlsx(workbook)))?.text?.text).toBe('One\nTwo');
	});

	it('leaves a plain text box a text box', async () => {
		const zip = await JSZip.loadAsync(await source());
		const xml = await zip.file(PART)!.async('string');
		zip.file(
			PART,
			xml.replace(RUN_PROPERTIES, '<a:solidFill><a:srgbClr val="FF0000"/></a:solidFill>'),
		);
		const workbook = await loadXlsx(await zip.generateAsync({ type: 'uint8array' }));
		expect(shapeOf(workbook)?.wordArt).toBeUndefined();
	});

	it('exports its letters to PDF without leaving anything out', async () => {
		const { report } = await exportXlsxPdf(await loadXlsx(await source()));
		expect(report.omitted).toEqual([]);
	});
});
