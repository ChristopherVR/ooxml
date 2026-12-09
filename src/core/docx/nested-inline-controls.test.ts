import { describe, expect, it } from 'vitest';
import JSZip from 'jszip';
import { loadDocx } from './index';
import { expectParagraph, must } from './test-support/access';
import { WORD_NS } from './xml';

// The shape of Aix-Marseille University's thesis declaration: a text form field in a content
// control nested in another one, inside running text.
const NESTED =
	'<w:sdt><w:sdtPr><w:id w:val="1772749595"/><w:placeholder><w:docPart w:val="9ADC"/></w:placeholder></w:sdtPr><w:sdtContent>' +
	'<w:sdt><w:sdtPr><w:id w:val="852456771"/><w:placeholder><w:docPart w:val="9ADC"/></w:placeholder></w:sdtPr><w:sdtContent>' +
	'<w:bookmarkStart w:id="7" w:name="Texte1"/>' +
	'<w:r><w:fldChar w:fldCharType="begin"><w:ffData><w:name w:val="Texte1"/><w:enabled/><w:calcOnExit w:val="0"/><w:textInput><w:default w:val="Name"/></w:textInput></w:ffData></w:fldChar></w:r>' +
	'<w:r><w:instrText xml:space="preserve"> FORMTEXT </w:instrText></w:r>' +
	'<w:r><w:fldChar w:fldCharType="separate"/></w:r>' +
	'<w:r><w:rPr><w:noProof/></w:rPr><w:t>Name</w:t></w:r>' +
	'<w:r><w:fldChar w:fldCharType="end"/></w:r>' +
	'<w:bookmarkEnd w:id="7"/>' +
	'</w:sdtContent></w:sdt></w:sdtContent></w:sdt>';

async function load(body: string) {
	const zip = new JSZip();
	zip.file(
		'word/document.xml',
		`<w:document xmlns:w="${WORD_NS}"><w:body><w:p>${body}</w:p><w:sectPr/></w:body></w:document>`,
	);
	const loaded = await loadDocx(await zip.generateAsync({ type: 'uint8array' }));
	return { loaded, paragraph: expectParagraph(loaded.model.blocks[0]) };
}

async function save(loaded: Awaited<ReturnType<typeof load>>['loaded']) {
	const bytes = await loaded.save(loaded.model);
	const xml = await (await JSZip.loadAsync(bytes)).file('word/document.xml')!.async('string');
	return { xml, reopened: expectParagraph((await loadDocx(bytes)).model.blocks[0]) };
}

const text = (runs: { text: string }[]) => runs.map((run) => run.text).join('');

describe('nested inline content controls through edits', () => {
	const source =
		'<w:r><w:t xml:space="preserve">I, </w:t></w:r>' +
		NESTED +
		'<w:r><w:t xml:space="preserve">, declare.</w:t></w:r>';

	it('keeps a nested control byte for byte when text is typed outside it', async () => {
		const { loaded, paragraph } = await load(source);
		const [first, ...rest] = paragraph.runs;
		paragraph.runs = [{ ...must(first), text: 'I, the undersigned, ' }, ...rest];
		const { xml, reopened } = await save(loaded);
		expect(xml).toContain(NESTED);
		// No second bookmark is written for the one the nest keeps.
		expect(xml.match(/<w:bookmarkStart /g)).toHaveLength(1);
		expect(xml.match(/<w:sdt>/g)).toHaveLength(2);
		expect(text(reopened.runs)).toContain('I, the undersigned, ');
		expect(text(reopened.runs)).toContain(', declare.');
	});

	it('keeps it when text is typed after it', async () => {
		const { loaded, paragraph } = await load(source);
		const last = must(paragraph.runs.at(-1));
		paragraph.runs = [...paragraph.runs.slice(0, -1), { ...last, text: ', hereby declare.' }];
		const { xml, reopened } = await save(loaded);
		expect(xml).toContain(NESTED);
		expect(text(reopened.runs)).toMatch(/^I, .*Name.*, hereby declare\.$/);
	});

	it('writes an edit inside the nested control with both controls kept', async () => {
		// Nested inline controls are written level by level (write-inline.ts), so the edit is saved.
		const { loaded, paragraph } = await load(source);
		paragraph.runs = paragraph.runs.map((run) =>
			run.text === 'Name' ? { ...run, text: 'Jane Doe' } : run,
		);
		const { xml, reopened } = await save(loaded);
		expect(xml.match(/<w:sdt>/g)).toHaveLength(2);
		expect(xml.match(/<w:bookmarkStart /g)).toHaveLength(1);
		expect(text(reopened.runs)).toMatch(/^I, .*Jane Doe.*, declare\.$/);
		expect(reopened.runs.find((run) => run.text === 'Jane Doe')).toMatchObject({
			contentControl: { id: '852456771' },
			outerContentControls: [{ id: '1772749595' }],
		});
	});
});
