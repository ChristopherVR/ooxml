// Inline content controls inside other inline controls, as Word nests them: a paragraph that holds
// them can be edited, and every level of a run's chain is written, outermost first.
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { createDocument, type Paragraph, type TextRun } from './model';
import { loadDocx } from './parse';
import { saveDocx } from './save';
import { WORD_NS } from './xml';
import { stripTags } from '../test-support/markup';

const run = (text: string) => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`;
const sdt = (tag: string, id: number, content: string, type = '') =>
	`<w:sdt><w:sdtPr><w:alias w:val="${tag}"/><w:tag w:val="${tag}"/><w:id w:val="${id}"/>${type}</w:sdtPr><w:sdtContent>${content}</w:sdtContent></w:sdt>`;

// The markup Word 16 writes for these controls (ContentControls.Add), without revision ids.
const WORD_BODY = [
	`<w:p>${run('Ship to ')}${sdt('Address', 488605654, `${run('Main Street, ')}${sdt('City', 946507896, run('Seattle'), '<w:text/>')}`)}${run(' today.')}</w:p>`,
	sdt(
		'Section',
		-1444377562,
		`${sdt('Part', -254590075, `<w:p>${run('Inner block one')}</w:p>`)}<w:p>${run('Inner block two')}</w:p>`,
	),
	sdt(
		'Line',
		-1558926735,
		`<w:p>${run('Status: ')}${sdt('Status', 1324313788, run('New'), '<w:dropDownList><w:listItem w:displayText="New" w:value="new"/></w:dropDownList>')}${run(' and City: ')}${sdt('Town', -671794911, run('Seattle'), '<w:text/>')}</w:p>`,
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

/** The body as text, with each control written `[tag ...]` and each paragraph `{...}`. */
async function shape(bytes: Uint8Array): Promise<string> {
	const xml = await (await JSZip.loadAsync(bytes)).file('word/document.xml')!.async('string');
	return stripTags(
		xml
			.replace(/<w:sdtPr>.*?<w:tag w:val="([^"]*)"\/>.*?<\/w:sdtPr>/gu, '[$1 ')
			.replace(/<\/w:sdt>/gu, ']')
			.replace(/<w:t(?: [^>]*)?>([^<]*)<\/w:t>/gu, '$1')
			.replace(/<w:p(?: [^>]*)?>|<w:p\/>/gu, '{')
			.replace(/<\/w:p>/gu, '}')
			.replace(/<w:sectPr\/>|<w:pPr>.*?<\/w:pPr>/gu, ''),
	);
}

const chainTags = (run: Pick<TextRun, 'contentControl' | 'outerContentControls'>) =>
	[...(run.outerContentControls ?? []), ...(run.contentControl ? [run.contentControl] : [])].map(
		(control) => control.tag,
	);
const runsOf = (paragraph: Paragraph) =>
	paragraph.runs.map((run) => [run.text, chainTags(run).join('>')]);
const paragraphAt = async (bytes: Uint8Array, index: number) =>
	(await loadDocx(bytes)).model.blocks[index] as Paragraph;

describe('inline content controls nested in a paragraph', () => {
	it('edits a paragraph holding two levels of controls and keeps both', async () => {
		const input = await docx(WORD_BODY);
		const loaded = await loadDocx(input);
		const paragraph = loaded.model.blocks[0] as Paragraph;
		expect(runsOf(paragraph)).toEqual([
			['Ship to ', ''],
			['Main Street, ', 'Address'],
			['Seattle', 'Address>City'],
			[' today.', ''],
		]);
		paragraph.runs[0]!.text = 'Send to ';
		paragraph.runs[2]!.text = 'Boston';
		const saved = await loaded.save();
		expect(await shape(saved)).toBe(
			'{Send to [Address Main Street, [City Boston]] today.}' +
				'[Section [Part {Inner block one}]{Inner block two}]' +
				'[Line {Status: [Status New] and City: [Town Seattle]}]{After}',
		);
		const xml = await (await JSZip.loadAsync(saved)).file('word/document.xml')!.async('string');
		// Each control keeps its own properties: its id, and the inner one its plain text type.
		expect(xml).toContain('<w:id w:val="488605654"/></w:sdtPr>');
		expect(xml).toContain('<w:id w:val="946507896"/><w:text/></w:sdtPr>');
		expect(runsOf(await paragraphAt(saved, 0))).toEqual([
			['Send to ', ''],
			['Main Street, ', 'Address'],
			['Boston', 'Address>City'],
			[' today.', ''],
		]);
	});

	it('keeps block controls nested in block controls, and inline controls inside a block one', async () => {
		const loaded = await loadDocx(await docx(WORD_BODY));
		const [, part, , line] = loaded.model.blocks as Paragraph[];
		part!.runs[0]!.text = 'First block';
		line!.runs[3]!.text = 'Boston';
		const saved = await loaded.save();
		expect(await shape(saved)).toBe(
			'{Ship to [Address Main Street, [City Seattle]] today.}' +
				'[Section [Part {First block}]{Inner block two}]' +
				'[Line {Status: [Status New] and City: [Town Boston]}]{After}',
		);
		const reread = (await loadDocx(saved)).model.blocks as Paragraph[];
		expect(chainTags(reread[1]!)).toEqual(['Section', 'Part']);
		expect(runsOf(reread[3]!).map(([, chain]) => chain)).toEqual(['', 'Status', '', 'Town']);
	});

	it('writes every level of a new run chain, and a new control around a source one', async () => {
		const outer = { id: '11', level: 'inline' as const, kind: 'richText' as const, tag: 'Outer' };
		const inner = { id: '12', level: 'inline' as const, kind: 'text' as const, tag: 'Inner' };
		const document = createDocument();
		document.blocks = [
			{
				type: 'paragraph',
				id: 'p0',
				runs: [
					{ text: 'Before ' },
					{ text: 'Outer ', contentControl: outer },
					{ text: 'Inner', contentControl: inner, outerContentControls: [outer] },
					{ text: ' after' },
				],
			},
		];
		const fresh = await saveDocx(document);
		expect(await shape(fresh)).toBe('{Before [Outer Outer [Inner Inner]] after}');
		expect(runsOf(await paragraphAt(fresh, 0))[2]).toEqual(['Inner', 'Outer>Inner']);

		const loaded = await loadDocx(
			await docx(`<w:p>${run('City: ')}${sdt('City', 7, run('Seattle'), '<w:text/>')}</w:p>`),
		);
		const paragraph = loaded.model.blocks[0] as Paragraph;
		const around = { id: '8', level: 'inline' as const, kind: 'richText' as const, tag: 'Address' };
		paragraph.runs = paragraph.runs.map((run) => ({
			...run,
			...(run.contentControl ? { outerContentControls: [around] } : { contentControl: around }),
		}));
		const wrapped = await loaded.save();
		expect(await shape(wrapped)).toBe('{[Address City: [City Seattle]]}');
		const xml = await (await JSZip.loadAsync(wrapped)).file('word/document.xml')!.async('string');
		expect(xml).toContain('<w:id w:val="7"/><w:text/></w:sdtPr>');
	});

	it('unwraps the outer control and keeps the inner one', async () => {
		const loaded = await loadDocx(await docx(WORD_BODY));
		const paragraph = loaded.model.blocks[0] as Paragraph;
		paragraph.runs = paragraph.runs.map(
			({ outerContentControls: _outer, contentControl, ...run }) =>
				contentControl && contentControl.tag !== 'Address' ? { ...run, contentControl } : run,
		);
		expect(await shape(await loaded.save())).toMatch(
			/^\{Ship to Main Street, \[City Seattle\] today\.\}/u,
		);
	});

	it('keeps a bookmark read inside the inner control inside it', async () => {
		const loaded = await loadDocx(
			await docx(
				`<w:p>${run('A ')}${sdt('Outer', 1, `${run('B ')}${sdt('Inner', 2, `<w:bookmarkStart w:id="0" w:name="Mark"/>${run('C')}<w:bookmarkEnd w:id="0"/>`)}`)}</w:p>`,
			),
		);
		(loaded.model.blocks[0] as Paragraph).runs[0]!.text = 'Z ';
		const xml = await (
			await JSZip.loadAsync(await loaded.save())
		)
			.file('word/document.xml')!
			.async('string');
		expect(xml).toMatch(
			/<w:tag w:val="Inner"\/>.*<w:sdtContent><w:bookmarkStart w:id="0" w:name="Mark"\/><w:r>.*C<\/w:t><\/w:r><w:bookmarkEnd w:id="0"\/><\/w:sdtContent>/u,
		);
	});
});
