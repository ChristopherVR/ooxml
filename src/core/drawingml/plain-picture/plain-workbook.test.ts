// The workbook of a chart, as a copy of the chart takes it to another document.
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { plainWorkbook } from './plain-workbook';

const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const PACKAGE = 'http://schemas.openxmlformats.org/package/2006';
const MAIN = 'xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"';
const SHEET = 'xl/worksheets/sheet1.xml';

const relationship = (id: string, type: string, target: string, more = '') =>
	`<Relationship Id="${id}" Type="${type}" Target="${target}"${more}/>`;
const relationships = (...entries: string[]) =>
	`<Relationships xmlns="${PACKAGE}/relationships">${entries.join('')}</Relationships>`;

async function book(parts: Record<string, string | Uint8Array>): Promise<Uint8Array> {
	const zip = new JSZip();
	zip.file('[Content_Types].xml', `<Types xmlns="${PACKAGE}/content-types"/>`);
	zip.file('xl/workbook.xml', `<workbook ${MAIN}><sheets/></workbook>`);
	for (const [name, content] of Object.entries(parts)) zip.file(name, content);
	return zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
}
const ANY = { unpack() {}, countMarks() {}, countEscapes() {} };
async function plain(parts: Record<string, string | Uint8Array>, allowance?: typeof ANY) {
	const made = await plainWorkbook(await book(parts), allowance);
	return made && JSZip.loadAsync(made);
}
const workbook = async (content: string) =>
	(await plain({ 'xl/workbook.xml': `<workbook ${MAIN}>${content}</workbook>` }))!
		.file('xl/workbook.xml')!
		.async('string');

describe('the folder in a workbook', () => {
	const folder = '<x:absPath xmlns:x="urn:x" url="C:\\Users\\ann\\"/>';
	const choice = (content: string) => `<Choice Requires="x15">${content}</Choice>`;
	const alternate = (content: string) => `<AlternateContent>${content}</AlternateContent>`;

	it('goes with the element that Excel has around it', async () => {
		const made = await workbook(`${alternate(choice(folder))}<sheets/>`);
		expect(made).not.toMatch(/absPath|AlternateContent/);
		expect(made).toContain('<sheets/>');
	});

	it('goes alone from among other content', async () => {
		const made = await workbook(alternate(choice(folder) + choice('<other/>')));
		expect(made).not.toContain('absPath');
		expect(made).toContain('<other/>');
	});

	it('goes with the outermost of more such elements', async () => {
		const made = await workbook(`<ext>${alternate(`<b>${alternate(choice(folder))}</b>`)}</ext>`);
		expect(made).toMatch(/<ext\/>/);
	});
});

describe('a workbook that is refused', () => {
	const MACRO = 'http://schemas.microsoft.com/office/2006/relationships/vbaProject';
	const far = (type: string, mode = ' TargetMode="External"') =>
		relationship('rId1', type, 'https://pictures.test/p.png', mode);
	const near = relationship('rId1', `${R}/image`, '../media/p.png');

	it.each([
		['a picture elsewhere', relationships(far(`${R}/image`))],
		['one behind another with its id', relationships(far(`${R}/image`), near)],
		[
			'a macro behind another part with its id',
			relationships(relationship('rId1', MACRO, 'p.bin'), near),
		],
		['a macro whose type ends in a space', relationships(relationship('rId1', `${MACRO} `, 'p'))],
		['a mode with a space', relationships(far(`${R}/image`, ' TargetMode=" External"'))],
		['a mode in other letters', relationships(far(`${R}/image`, ' TargetMode="EXTERNAL"'))],
	])('has %s', async (_name, xml) => {
		expect(await plain({ 'xl/worksheets/_rels/sheet1.xml.rels': xml })).toBeUndefined();
	});

	it('is not one with a link to the web', async () => {
		const xml = relationships(far(`${R}/hyperlink`), relationship('rId2', `${R}/drawing`, 'd.xml'));
		expect(await plain({ 'xl/worksheets/_rels/sheet1.xml.rels': xml })).toBeDefined();
	});
});

describe('formulas that fetch something', () => {
	const cell = (formula: string, more = '') => `<c r="A1"${more}>${formula}<v>7</v></c>`;
	const sheet = (content: string) =>
		`<worksheet ${MAIN}><sheetData><row>${content}</row></sheetData></worksheet>`;
	const calculated = async (content: string, allowance: typeof ANY | undefined = ANY) =>
		(await plain({ [SHEET]: sheet(content) }, allowance))!.file(SHEET)!.async('string');

	it.each([
		['IMAGE', '<f>_xlfn.IMAGE("https://pictures.test/p")</f>'],
		['WEBSERVICE', '<f>1+_xlfn.WEBSERVICE (A2)</f>'],
		['a name in numbers', '<f>&#73;MAGE(A2)</f>'],
		['a name in pieces', '<f>IMA<!-- -->GE(A2)</f>'],
		['a name handed on', '<f>_xlfn.MAP(A2:A3,_xleta.IMAGE)</f>'],
		['an array', '<f t="array" ref="A1">_xlfn.STOCKHISTORY(A2,A3)</f>'],
	])('go and leave the value: %s', async (_name, formula) => {
		const made = await calculated(cell(formula, ' cm="1"'));
		expect(made).not.toMatch(/<f|cm=/);
		expect(made).toContain('<v>7</v>');
	});

	it('go from each cell that shares one', async () => {
		const made = await calculated(
			cell('<f t="shared" si="0" ref="A1:A2">IMAGE(B1)</f>') +
				cell('<f t="shared" si="0"/>') +
				cell('<f t="shared" si="1">B2</f>'),
		);
		expect(await calculated(cell('<f>IMAGE(B1)</f>') + cell('<f>B3</f>'))).toContain('<f>B3</f>');
		expect(made.match(/<f /g)).toHaveLength(1);
		expect(made).toContain('>B2</f>');
	});

	it('take the order of the calculation with them', async () => {
		const chain = (name: string) => `<Override PartName="/xl/${name}.xml" ContentType="x"/>`;
		const made = await plain(
			{
				[SHEET]: sheet(cell('<f>IMAGE(B1)</f>')),
				'xl/calcChain.xml': `<calcChain ${MAIN}><c r="A1" i="1"/></calcChain>`,
				'[Content_Types].xml': `<Types xmlns="${PACKAGE}/content-types">${chain('calcChain')}${chain('workbook')}</Types>`,
				'xl/_rels/workbook.xml.rels': relationships(
					relationship('rId1', `${R}/calcChain`, 'calcChain.xml'),
				),
			},
			ANY,
		);
		expect(made!.file('xl/calcChain.xml')).toBeNull();
		expect(await made!.file('[Content_Types].xml')!.async('string')).not.toContain('calcChain');
		expect(await made!.file('xl/_rels/workbook.xml.rels')!.async('string')).not.toContain('rId1');
	});

	it('are not taken for those that only calculate', async () => {
		const formulas = cell('<f>SUM(IMAGES,MYIMAGE(1),IMAGINARY(2))</f>') + cell('<f>COPY</f>');
		expect(await calculated(formulas)).toContain(formulas);
		expect(await calculated('<c t="inlineStr"><is><t>IMAGE(1)</t></is></c>')).toContain('IMAGE(1)');
	});

	it('are found in a part of any name, and in UTF-8 alone', async () => {
		const xml = sheet(cell("<f>zz|'t'!i</f>"));
		const bytes = (text: string) => new TextEncoder().encode(text);
		const wide = Uint8Array.from(
			[...`\uFEFF${xml}`].flatMap((char) => [char.charCodeAt(0) & 255, char.charCodeAt(0) >> 8]),
		);
		for (const name of [SHEET, 'xl/worksheets/sheet1.dat']) {
			const made = await plain({ [name]: bytes(` ${xml}`) }, ANY);
			expect(await made!.file(name)!.async('string')).not.toContain('|');
			expect(await plain({ [name]: wide }, ANY)).toBeUndefined();
			expect(await plain({ [name]: wide.slice(2) }, ANY)).toBeUndefined();
		}
		const declared = `<?xml version="1.0" encoding="utf-7"?>${sheet(cell('<f>1</f>'))}`;
		expect(await plain({ [SHEET]: bytes(declared) }, ANY)).toBeUndefined();
	});

	it('are not allowed in a name or a rule', async () => {
		const names = '<definedNames><definedName name="n">IMAGE("x")</definedName></definedNames>';
		const parts = { 'xl/workbook.xml': `<workbook ${MAIN}>${names}</workbook>` };
		expect(await plain(parts, ANY)).toBeUndefined();
		const rule = `<worksheet ${MAIN}><conditionalFormatting><cfRule><formula>WEBSERVICE(A1)</formula></cfRule></conditionalFormatting></worksheet>`;
		expect(await plain({ [SHEET]: rule }, ANY)).toBeUndefined();
	});
});
