import JSZip from 'jszip';
import { createDocument, type Paragraph } from '../docx/model';
import { loadDocx } from '../docx/parse';
import { saveDocx } from '../docx/save';
import { WORD_NS } from '../docx/xml';
import { setDocxRunText, suggestDocxRunText } from './docx';
import { applyDocxEdits, type DocxEdit } from './docx-edits';
import { deleteDocxParagraphs } from './docx-paragraphs';

const track = { author: 'Assistant', date: '2026-01-01T00:00:00Z' };

async function docx(...paragraphs: string[]) {
	const zip = await JSZip.loadAsync(await saveDocx(createDocument()));
	const body = paragraphs.map((content) => `<w:p>${content}</w:p>`).join('');
	zip.file(
		'word/document.xml',
		`<w:document xmlns:w="${WORD_NS}"><w:body>${body}</w:body></w:document>`,
	);
	return zip.generateAsync({ type: 'uint8array' });
}
const run = (text: string, properties = '') =>
	`<w:r>${properties && `<w:rPr>${properties}</w:rPr>`}<w:t>${text}</w:t></w:r>`;
const paragraphsOf = async (bytes: Uint8Array) =>
	(await loadDocx(bytes)).model.blocks as Paragraph[];

test('a paragraph with the mark of a comment on no text is not deleted', async () => {
	const mark = '<w:r><w:commentReference w:id="0"/></w:r>';
	for (const content of [
		run('B') + mark,
		mark,
		`${run('B')}<w:ins w:id="9" w:author="Z">${mark}</w:ins>`,
	]) {
		const input = await docx(run('A'), content, run('C'));
		const edits: DocxEdit[] = [{ op: 'deleteParagraph', paragraphId: 'p1' }];
		const refused = 'it holds the mark of a comment';
		await expect(applyDocxEdits(input, edits)).rejects.toThrow(refused);
		await expect(applyDocxEdits(input, edits, { track })).rejects.toThrow(refused);
		await expect(deleteDocxParagraphs(input, { paragraphId: 'p1' })).rejects.toThrow(refused);
		const beside = await applyDocxEdits(input, [{ op: 'deleteParagraph', paragraphId: 'p2' }]);
		expect(await paragraphsOf(beside.bytes)).toHaveLength(2);
	}
});

test('numbered items added at one place by several edits are one list', async () => {
	const input = await docx(run('A'), run('B'));
	const item = (text: string, position: 'before' | 'after'): DocxEdit => ({
		op: 'insertParagraphs',
		paragraphId: 'p0',
		position,
		paragraphs: [{ text, list: 'number' }],
	});
	for (const position of ['before', 'after'] as const)
		for (const options of [{}, { track }]) {
			const { bytes } = await applyDocxEdits(
				input,
				[item('one', position), item('two', position)],
				options,
			);
			const [one, two] = (await paragraphsOf(bytes)).filter((p) => p.numbering);
			expect([one, two].map((p) => p?.runs.map((r) => r.text).join(''))).toEqual(['one', 'two']);
			expect(two!.numbering).toEqual(one!.numbering);
		}
	// A bullet after them starts a list of its own.
	const { bytes } = await applyDocxEdits(input, [
		item('one', 'after'),
		{ op: 'insertParagraphs', paragraphId: 'p0', paragraphs: [{ text: 'dot', list: 'bullet' }] },
	]);
	const [one, dot] = (await paragraphsOf(bytes)).filter((p) => p.numbering);
	expect(dot!.numbering!.numId).not.toBe(one!.numbering!.numId);
});

test('text beside struck or hidden text is neither', async () => {
	const input = await docx(
		run('Gone', '<w:strike/><w:dstrike/><w:vanish/><w:webHidden/><w:sz w:val="30"/>'),
	);
	const { bytes } = await applyDocxEdits(input, [
		{ op: 'insertParagraphs', paragraphId: 'p0', paragraphs: [{ text: 'New' }] },
	]);
	const xml = await (await JSZip.loadAsync(bytes)).file('word/document.xml')!.async('string');
	const added = xml.slice(xml.indexOf('</w:p>') + 6);
	expect(added).toContain('<w:t>New</w:t>');
	expect(added).toContain('<w:sz w:val="30"/>');
	expect(added).not.toMatch(/w:(strike|dstrike|vanish|webHidden)/);
});

test('text for a run that is only a note reference or a break is refused', async () => {
	for (const mark of ['<w:footnoteReference w:id="2"/>', '<w:br w:type="page"/>']) {
		const input = await docx(`${run('x')}<w:r>${mark}</w:r>`);
		const at = { paragraphId: 'p0', runIndex: 1, text: 'NEW' };
		const edits: DocxEdit[] = [{ op: 'setRunText', ...at }];
		for (const options of [{}, { track }])
			await expect(applyDocxEdits(input, edits, options)).rejects.toThrow('no text to replace');
		await expect(setDocxRunText(input, 'p0', 1, 'NEW')).rejects.toThrow('Only ordinary text');
		await expect(suggestDocxRunText(input, [at])).rejects.toThrow('Only ordinary text');
	}
});
