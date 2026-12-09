import { describe, expect, it } from 'vitest';
import JSZip from 'jszip';
import { loadDocx } from './index';
import { expectParagraph, must } from './test-support/access';
import type { TextRun } from './model';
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
	zip.file(
		'word/_rels/document.xml.rels',
		'<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
			'<Relationship Id="rId11" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="https://example.org/plan" TargetMode="External"/>' +
			'</Relationships>',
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

	it('rebuilds only the inner control when its text is edited', async () => {
		const { loaded, paragraph } = await load(source);
		paragraph.runs = paragraph.runs.map((run) =>
			run.text === 'Name' ? { ...run, text: 'Jane Doe' } : run,
		);
		const { xml, reopened } = await save(loaded);
		expect(xml).toContain(NESTED.replace('<w:t>Name</w:t>', '<w:t>Jane Doe</w:t>'));
		expect(text(reopened.runs)).toBe('I, Jane Doe, declare.');
		const typed = reopened.runs.find((run) => run.text === 'Jane Doe');
		expect(typed?.contentControl?.id).toBe('852456771');
		expect(typed?.outerContentControls?.map((control) => control.id)).toEqual(['1772749595']);
	});

	it('fills a placeholder nested in a control, as typing over it does', async () => {
		const outer = '<w:sdtPr><w:id w:val="1082100181"/></w:sdtPr><w:sdtEndPr/>';
		const { loaded, paragraph } = await load(
			`<w:sdt>${outer}<w:sdtContent><w:sdt><w:sdtPr><w:id w:val="-795829522"/><w:showingPlcHdr/></w:sdtPr>` +
				'<w:sdtContent><w:r><w:t>Click here.</w:t></w:r></w:sdtContent></w:sdt></w:sdtContent></w:sdt>',
		);
		const [only] = paragraph.runs;
		const control = { ...only!.contentControl!, showingPlaceholder: false };
		paragraph.runs = [{ ...only!, text: 'Chicoutimi', contentControl: control }];
		const { xml, reopened } = await save(loaded);
		expect(xml).toContain(
			`<w:sdt>${outer}<w:sdtContent><w:sdt><w:sdtPr><w:id w:val="-795829522"/></w:sdtPr>`,
		);
		expect(xml).toContain('<w:t>Chicoutimi</w:t>');
		expect(reopened.runs[0]?.contentControl?.showingPlaceholder).toBeFalsy();
		expect(reopened.runs[0]?.outerContentControls?.[0]?.id).toBe('1082100181');
	});

	it('edits text around and inside a hyperlink held in a control', async () => {
		const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
		const linked =
			'<w:sdt><w:sdtPr><w:id w:val="2144691920"/></w:sdtPr><w:sdtContent>' +
			`<w:hyperlink xmlns:r="${R}" r:id="rId11" w:history="1"><w:r><w:t>the plan</w:t></w:r></w:hyperlink>` +
			'</w:sdtContent></w:sdt>';
		const around = await load(`<w:r><w:t xml:space="preserve">See </w:t></w:r>${linked}`);
		around.paragraph.runs[0] = { ...around.paragraph.runs[0]!, text: 'Please see ' };
		const kept = await save(around.loaded);
		expect(kept.xml).toContain(linked);
		expect(text(kept.reopened.runs)).toBe('Please see the plan');
		const within = await load(`<w:r><w:t xml:space="preserve">See </w:t></w:r>${linked}`);
		within.paragraph.runs[1] = { ...within.paragraph.runs[1]!, text: 'the 2024 plan' };
		const edited = await save(within.loaded);
		expect(edited.xml).toContain(linked.replace('the plan', 'the 2024 plan'));
	});

	// Doc 107 of the corpus: a run with properties and no content (here inside the field code of a
	// second form field) is not kept by the editor, so the paragraph read back has lost it.
	describe('when the editor has dropped an empty run of the paragraph', () => {
		const empty = '<w:r><w:rPr><w:iCs/></w:rPr></w:r>';
		const field =
			'<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> PAGE </w:instrText></w:r>' +
			`${empty}<w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>3</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r>`;
		const withEmpty = `${source}${field}`;
		const dropEmpty = (runs: TextRun[]) =>
			runs.filter((run) => run.text !== '' || run.fieldChar || run.fieldCode !== undefined);

		it('keeps the nest when text is typed before it', async () => {
			const { loaded, paragraph } = await load(withEmpty);
			const [first, ...rest] = dropEmpty(paragraph.runs);
			expect(rest.length + 1).toBe(paragraph.runs.length - 1);
			paragraph.runs = [{ ...must(first), text: 'I, the undersigned, ' }, ...rest];
			const { xml, reopened } = await save(loaded);
			expect(xml).toContain(NESTED);
			// The empty run is not lost either.
			expect(xml).toMatch(/<w:r><w:rPr><w:iCs\/><\/w:rPr>(<w:t\/>)?<\/w:r>/);
			expect(text(reopened.runs)).toBe('I, the undersigned, Name, declare.3');
		});

		it('edits the inner control', async () => {
			const { loaded, paragraph } = await load(withEmpty);
			paragraph.runs = dropEmpty(paragraph.runs).map((run) =>
				run.text === 'Name' ? { ...run, text: 'Jane Doe' } : run,
			);
			const { xml, reopened } = await save(loaded);
			expect(xml).toContain(NESTED.replace('<w:t>Name</w:t>', '<w:t>Jane Doe</w:t>'));
			expect(text(reopened.runs)).toBe('I, Jane Doe, declare.3');
		});
	});

	it('still refuses an edit both inside and outside the nest rather than lose a control', async () => {
		const { loaded, paragraph } = await load(source);
		paragraph.runs = paragraph.runs.map((run) =>
			run.text === 'Name'
				? { ...run, text: 'Jane Doe' }
				: run.text === 'I, '
					? { ...run, text: 'We, ' }
					: run,
		);
		await expect(loaded.save(loaded.model)).rejects.toThrow(/cannot safely relocate/);
	});
});

describe('hyperlinks nested in hyperlinks', () => {
	// Aix-Marseille University's thesis template: endnote references each in a hyperlink to the
	// notes, the later ones inside the first one's hyperlink (the schema allows it).
	const reference = (id: number) =>
		`<w:r><w:rPr><w:rStyle w:val="EndnoteReference"/></w:rPr><w:endnoteReference w:id="${id}"/></w:r>`;
	const NEST =
		`<w:hyperlink w:anchor="_Notes">${reference(4)}` +
		`<w:hyperlink w:anchor="_Notes">${reference(5)}</w:hyperlink>` +
		`<w:hyperlink r:id="rId11" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">${reference(6)}</w:hyperlink>` +
		'</w:hyperlink>';
	const source = `<w:r><w:t xml:space="preserve">Lorem</w:t></w:r>${NEST}<w:r><w:t xml:space="preserve"> ipsum</w:t></w:r>`;

	it('reads the inner hyperlinks with their own targets', async () => {
		const { paragraph } = await load(source);
		expect(paragraph.runs).toMatchObject([
			{ text: 'Lorem' },
			{ noteReference: { id: '4' }, link: { anchor: '_Notes' } },
			{ noteReference: { id: '5' }, link: { anchor: '_Notes' } },
			{ noteReference: { id: '6' }, link: { href: 'https://example.org/plan' } },
			{ text: ' ipsum' },
		]);
	});

	it('keeps the nest byte for byte when text is typed outside it', async () => {
		const { loaded, paragraph } = await load(source);
		const last = must(paragraph.runs.at(-1));
		paragraph.runs = [...paragraph.runs.slice(0, -1), { ...last, text: ' ipsum dolor' }];
		const { xml, reopened } = await save(loaded);
		expect(xml).toContain(NEST);
		expect(xml).toContain(' ipsum dolor');
		expect(reopened.runs.filter((run) => run.noteReference)).toHaveLength(3);
	});
});
