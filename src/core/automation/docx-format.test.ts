import { describe, expect, it } from 'vitest';
import JSZip from 'jszip';
import { createDocument, type Paragraph } from '../docx/model';
import { loadDocx } from '../docx/parse';
import { saveDocx } from '../docx/save';
import { WORD_NS } from '../docx/xml';
import { setDocxRunFormat } from './docx-format';
import { findAutomationTool } from './tools/index';

/** A document whose body is `body`. */
async function docx(body: string, settings = '') {
	const zip = await JSZip.loadAsync(await saveDocx(createDocument()));
	zip.file(
		'word/document.xml',
		`<w:document xmlns:w="${WORD_NS}"><w:body>${body}<w:sectPr/></w:body></w:document>`,
	);
	if (settings)
		zip.file('word/settings.xml', `<w:settings xmlns:w="${WORD_NS}">${settings}</w:settings>`);
	return zip.generateAsync({ type: 'uint8array' });
}

const documentXml = async (bytes: Uint8Array) =>
	(await (await JSZip.loadAsync(bytes)).file('word/document.xml')?.async('string')) ?? '';
const runsOf = async (bytes: Uint8Array) =>
	((await loadDocx(bytes)).model.blocks[0] as Paragraph).runs;

const BODY =
	'<w:p><w:r><w:rPr><w:rFonts w:asciiTheme="majorHAnsi" w:hAnsiTheme="majorHAnsi"/><w:b/><w:color w:val="1F3864" w:themeColor="accent1" w:themeShade="80"/><w:highlight w:val="yellow"/><w:u w:val="double"/></w:rPr><w:t xml:space="preserve">Dear </w:t></w:r>' +
	'<w:fldSimple w:instr=" MERGEFIELD FirstName "><w:r><w:rPr><w:highlight w:val="yellow"/></w:rPr><w:t>«FirstName»</w:t></w:r></w:fldSimple>' +
	'<w:r><w:t>, welcome.</w:t></w:r></w:p>';

describe('formatting runs', () => {
	it('sets formatting on a range of runs, a field result included', async () => {
		const { bytes } = await setDocxRunFormat(await docx(BODY), {
			paragraphId: 'p0',
			runIndex: 1,
			lastRunIndex: 2,
			set: {
				italic: true,
				caps: true,
				smallCaps: false,
				shading: 'd9e2f3',
				color: '#C00000',
				font: 'Arial',
				size: 10.5,
				highlight: null,
			},
		});
		const xml = await documentXml(bytes);
		expect(xml).toMatch(
			/<w:fldSimple w:instr=" MERGEFIELD FirstName "><w:r><w:rPr>.*?<w:i\/>.*?<\/w:rPr><w:t>«FirstName»<\/w:t>/u,
		);
		const [dear, field, rest] = await runsOf(bytes);
		for (const run of [field!, rest!])
			expect(run).toMatchObject({
				italic: true,
				caps: true,
				smallCaps: false,
				shadingFill: '#D9E2F3',
				color: '#C00000',
				fontFamily: 'Arial',
				fontSize: 10.5,
			});
		expect(field!.highlight).toBeUndefined();
		expect(field!.field).toMatchObject({ instr: 'MERGEFIELD FirstName', simple: true });
		// The run outside the range keeps its own.
		expect(dear).toMatchObject({ bold: true, highlight: 'yellow', underline: true });
		expect(dear!.italic).toBeUndefined();
	});

	it('takes off theme colors and fonts that would win, and removes formatting with null', async () => {
		const { bytes } = await setDocxRunFormat(await docx(BODY), {
			paragraphId: 'p0',
			runIndex: 0,
			set: {
				bold: null,
				underline: true,
				highlight: 'none',
				color: 'auto',
				font: 'Calibri',
				size: null,
			},
		});
		const [dear] = await runsOf(bytes);
		expect(dear).toMatchObject({
			underline: true,
			highlight: 'none',
			color: 'auto',
			fontFamily: 'Calibri',
		});
		expect(dear!.bold).toBeUndefined();
		expect(dear!.underlineStyle).toBeUndefined();
		expect(dear!.colorTheme).toBeUndefined();
		expect(dear!.fontTheme?.ascii).toBeUndefined();
		const xml = await documentXml(bytes);
		expect(xml).not.toMatch(/themeColor|asciiTheme|w:val="double"|<w:b\/>/u);
		const cleared = await setDocxRunFormat(bytes, {
			paragraphId: 'p0',
			runIndex: 0,
			set: { underline: null, highlight: null, color: null, font: null },
		});
		expect(await documentXml(cleared.bytes)).toMatch(
			/<w:p\b[^>]*>(<w:pPr>.*?<\/w:pPr>)?<w:r><w:t xml:space="preserve">Dear <\/w:t><\/w:r>/u,
		);
	});

	it('refuses what it cannot do', async () => {
		const input = await docx(BODY);
		const set = (formatting: Partial<Parameters<typeof setDocxRunFormat>[1]>) =>
			setDocxRunFormat(input, {
				paragraphId: 'p0',
				runIndex: 0,
				set: { bold: true },
				...formatting,
			});
		await expect(set({ set: {} })).rejects.toThrow('at least one property');
		await expect(set({ runIndex: 1, lastRunIndex: 0 })).rejects.toThrow('do not exist');
		await expect(set({ runIndex: 3 })).rejects.toThrow('do not exist');
		await expect(set({ paragraphId: 'p9' })).rejects.toThrow('do not exist');
		await expect(set({ set: { color: 'red' } })).rejects.toThrow('RRGGBB');
		await expect(set({ set: { size: 10.25 } })).rejects.toThrow('half points');
		const tracked = await docx(BODY, '<w:trackRevisions/>');
		await expect(
			setDocxRunFormat(tracked, { paragraphId: 'p0', runIndex: 0, set: { bold: true } }),
		).rejects.toThrow('Track Changes');
	});
});

it('formats through the tool definition', async () => {
	const tool = findAutomationTool('docx_set_run_format');
	if (tool?.kind !== 'edit') throw new Error('expected an edit tool');
	const { bytes } = await tool.run(await docx(BODY), {
		paragraphId: 'p0',
		runIndex: 2,
		set: { bold: true, highlight: 'green' },
	});
	expect((await runsOf(bytes!))[2]).toMatchObject({ bold: true, highlight: 'green' });
	await expect(
		tool.run(await docx(BODY), { paragraphId: 'p0', runIndex: 0, set: { highlight: 'orange' } }),
	).rejects.toThrow('Invalid docx_set_run_format parameters');
	await expect(
		tool.run(await docx(BODY), { paragraphId: 'p0', runIndex: 0, set: { size: 10.3 } }),
	).rejects.toThrow('Invalid docx_set_run_format parameters');
});
