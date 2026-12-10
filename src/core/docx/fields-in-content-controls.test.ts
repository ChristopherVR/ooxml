// Fields and hyperlinks inside inline content controls, as templates hold merge fields: a
// paragraph with a simple field in a control can be edited, and a field or link a run carries
// inside its control is written inside that control.
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { createDocument, type Paragraph, type TextRun } from './model';
import { loadDocx } from './parse';
import { saveDocx } from './save';
import { WORD_NS } from './xml';
import { stripTags } from '../test-support/markup';

const run = (text: string, props = '') =>
	`<w:r>${props && `<w:rPr>${props}</w:rPr>`}<w:t xml:space="preserve">${text}</w:t></w:r>`;
const sdt = (tag: string, id: number, content: string) =>
	`<w:sdt><w:sdtPr><w:alias w:val="${tag}"/><w:tag w:val="${tag}"/><w:id w:val="${id}"/></w:sdtPr><w:sdtContent>${content}</w:sdtContent></w:sdt>`;
const simple = (name: string) =>
	`<w:fldSimple w:instr=" MERGEFIELD ${name} ">${run(`«${name}»`)}</w:fldSimple>`;
const complex = (name: string) =>
	'<w:r><w:fldChar w:fldCharType="begin"/></w:r>' +
	'<w:r><w:instrText xml:space="preserve"> MERGEFIELD </w:instrText></w:r>' +
	`<w:r><w:rPr><w:b/></w:rPr><w:instrText>${name}</w:instrText></w:r>` +
	'<w:r><w:fldChar w:fldCharType="separate"/></w:r>' +
	`${run(`«${name}`)}${run('»', '<w:b/>')}` +
	'<w:r><w:fldChar w:fldCharType="end"/></w:r>';

// The markup Word 16 writes for merge fields in an inline and a block control, without revision
// ids or placeholders: Word keeps a field complex when its code carries formatting.
const WORD_BODY = [
	`<w:p>${run('Name: ')}${sdt('Person', 1594278074, `${simple('FirstName')}${run(' and ')}${complex('City')}`)}${run(' end.')}</w:p>`,
	sdt(
		'Group',
		-745035476,
		`<w:p>${run('Block first ')}${simple('Status')}${run(' here')}</w:p>` +
			`<w:p>${run('Block second ')}${complex('Section')}${run(' here')}</w:p>`,
	),
	`<w:p>${run('After')}</w:p>`,
].join('');

async function docx(body: string): Promise<Uint8Array> {
	const zip = new JSZip();
	zip.file(
		'word/document.xml',
		`<w:document xmlns:w="${WORD_NS}"><w:body>${body}<w:sectPr/></w:body></w:document>`,
	);
	return zip.generateAsync({ type: 'uint8array' });
}

/**
 * The body as text: each control `[tag ...]`, simple field `{S instr: ...}`, hyperlink
 * `{L anchor: ...}`, complex field marker `<type>` and paragraph `(...)`.
 */
async function shape(bytes: Uint8Array): Promise<string> {
	const xml = await (await JSZip.loadAsync(bytes)).file('word/document.xml')!.async('string');
	const shaped = xml
		.replace(/^.*<w:body>|<w:sectPr\/>.*$/gsu, '')
		.replace(/<w:sdtPr>.*?<w:tag w:val="([^"]*)"\/>.*?<\/w:sdtPr>/gu, '[$1 ')
		.replace(/<\/w:sdt>/gu, ']')
		.replace(/<w:fldSimple w:instr="([^"]*)">/gu, '{S$1:')
		.replace(/<w:hyperlink w:anchor="([^"]*)"[^>]*>/gu, '{L $1:')
		.replace(/<\/w:fldSimple>|<\/w:hyperlink>/gu, '}')
		.replace(/<w:fldChar w:fldCharType="(\w+)"\/>/gu, '<$1>')
		.replace(/<w:(?:t|instrText)(?: [^>]*)?>([^<]*)<\/w:(?:t|instrText)>/gu, '$1')
		.replace(/<w:p(?: [^>]*)?>/gu, '(')
		.replace(/<\/w:p>/gu, ')');
	return stripTags(shaped, /<(?!begin>|separate>|end>)[^>]+>/gu);
}

const SOURCE_SHAPE =
	'(Name: [Person {S MERGEFIELD FirstName :«FirstName»} and <begin> MERGEFIELD City<separate>«City»<end>] end.)' +
	'[Group (Block first {S MERGEFIELD Status :«Status»} here)(Block second <begin> MERGEFIELD Section<separate>«Section»<end> here)]' +
	'(After)';

/** Each run: its text (or field code or marker), `S`/`C` for a simple or complex field result, its control. */
const runsOf = (paragraph: Paragraph) =>
	paragraph.runs.map((item: TextRun) =>
		[
			item.text || item.fieldCode || item.fieldChar,
			item.field ? (item.field.simple ? 'S' : 'C') : '',
			item.contentControl?.tag ?? '',
		].join('|'),
	);

describe('fields inside content controls', () => {
	it('edits a paragraph whose inline control holds a simple and a complex field', async () => {
		const loaded = await loadDocx(await docx(WORD_BODY));
		expect(await shape(await loaded.save())).toBe(SOURCE_SHAPE);
		const paragraph = loaded.model.blocks[0] as Paragraph;
		paragraph.runs.find((item) => item.text === ' and ')!.text = ' or ';
		const saved = await loaded.save();
		expect(await shape(saved)).toBe(SOURCE_SHAPE.replace(' and ', ' or '));
		expect(runsOf((await loadDocx(saved)).model.blocks[0] as Paragraph)).toEqual([
			'Name: ||',
			'«FirstName»|S|Person',
			' or ||Person',
			'begin||Person',
			' MERGEFIELD ||Person',
			'City||Person',
			'separate||Person',
			'«City|C|Person',
			'»|C|Person',
			'end||Person',
			' end.||',
		]);
	});

	it('writes a field added to an inline control inside that control', async () => {
		const loaded = await loadDocx(await docx(WORD_BODY));
		const runs = (loaded.model.blocks[0] as Paragraph).runs;
		const at = runs.findIndex((item) => item.text === ' and ');
		runs.splice(at + 1, 0, {
			text: '«Status»',
			field: { instr: 'MERGEFIELD Status', simple: true },
			contentControl: runs[at]!.contentControl!,
		});
		expect(await shape(await loaded.save())).toBe(
			SOURCE_SHAPE.replace(' and ', ' and {S MERGEFIELD Status :«Status»}'),
		);

		const person = { id: '7', level: 'inline' as const, kind: 'richText' as const, tag: 'Person' };
		const document = createDocument();
		document.blocks = [
			{
				type: 'paragraph',
				id: 'p1',
				runs: [
					{ text: 'Name: ' },
					{
						text: '«FirstName»',
						field: { instr: 'MERGEFIELD FirstName', simple: true },
						contentControl: person,
					},
					{ text: ' and ', contentControl: person },
				],
			},
		];
		const fresh = await saveDocx(document);
		expect(await shape(fresh)).toBe('(Name: [Person {S MERGEFIELD FirstName :«FirstName»} and ])');
		expect(runsOf((await loadDocx(fresh)).model.blocks[0] as Paragraph)).toEqual([
			'Name: ||',
			'«FirstName»|S|Person',
			' and ||Person',
		]);
	});

	it('keeps a hyperlink read inside an inline control in it', async () => {
		const link = `<w:hyperlink w:anchor="Start" w:history="1">${run('top')}</w:hyperlink>`;
		const loaded = await loadDocx(
			await docx(`<w:p>${run('Go ')}${sdt('Nav', 3, `${run('to ')}${link}`)}</w:p>`),
		);
		const paragraph = loaded.model.blocks[0] as Paragraph;
		paragraph.runs[0]!.text = 'Back ';
		const saved = await loaded.save();
		expect(await shape(saved)).toBe('(Back [Nav to {L Start:top}])');
		expect((await loadDocx(saved)).model.blocks[0]).toMatchObject({
			runs: [{}, {}, { text: 'top', link: { anchor: 'Start' }, contentControl: { tag: 'Nav' } }],
		});
	});

	it('keeps a hyperlink and a simple field read inside a nested inline control in it', async () => {
		const link = `<w:hyperlink w:anchor="Start" w:history="1">${run('top')}</w:hyperlink>`;
		const inner = sdt('Inner', 5, `${run('to ')}${link}${run(' as ')}${simple('Name')}`);
		const loaded = await loadDocx(
			await docx(`<w:p>${run('Go ')}${sdt('Outer', 4, `${run('back ')}${inner}`)}</w:p>`),
		);
		const source = '(Go [Outer back [Inner to {L Start:top} as {S MERGEFIELD Name :«Name»}]])';
		expect(await shape(await loaded.save())).toBe(source);
		const paragraph = loaded.model.blocks[0] as Paragraph;
		paragraph.runs[0]!.text = 'Run ';
		paragraph.runs.find((item) => item.text === ' as ')!.text = ' named ';
		const saved = await loaded.save();
		expect(await shape(saved)).toBe(source.replace('Go ', 'Run ').replace(' as ', ' named '));
		const reloaded = (await loadDocx(saved)).model.blocks[0] as Paragraph;
		expect(reloaded.runs.map((item) => item.outerContentControls?.map((c) => c.tag))).toEqual([
			undefined,
			undefined,
			['Outer'],
			['Outer'],
			['Outer'],
			['Outer'],
		]);
		expect(reloaded.runs).toMatchObject([
			{ text: 'Run ' },
			{ text: 'back ', contentControl: { tag: 'Outer' } },
			{ text: 'to ', contentControl: { tag: 'Inner' } },
			{ text: 'top', link: { anchor: 'Start' }, contentControl: { tag: 'Inner' } },
			{ text: ' named ', contentControl: { tag: 'Inner' } },
			{ text: '«Name»', field: { simple: true }, contentControl: { tag: 'Inner' } },
		]);
	});
});
