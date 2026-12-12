import { describe, expect, it } from 'vitest';
import JSZip from 'jszip';
import { createDocument } from '../docx/model';
import { saveDocx } from '../docx/save';
import { WORD_NS } from '../docx/xml';
import { DOCX_FIND_REGEX_LIMITS, findDocxText, listDocxFields } from './docx-find';
import { findAutomationTool } from './tools/index';
import {
	PARAGRAPHS_FIELD_BODY,
	TABLE_FIELD_BODY,
	nestedSpanningFieldsBody,
	spanningFieldDocx,
} from '../docx/test-support/spanning-field-fixture';
// The exponential patterns the guard refuses, kept as data (see the file).
import { repeatedGroups } from '../test-support/regex-guard-patterns.json';

/** A document whose body is `body`. */
async function docx(body: string) {
	const zip = await JSZip.loadAsync(await saveDocx(createDocument()));
	zip.file(
		'word/document.xml',
		`<w:document xmlns:w="${WORD_NS}"><w:body>${body}<w:sectPr/></w:body></w:document>`,
	);
	return zip.generateAsync({ type: 'uint8array' });
}

const run = (text: string, properties = '') =>
	`<w:r>${properties && `<w:rPr>${properties}</w:rPr>`}<w:t xml:space="preserve">${text}</w:t></w:r>`;
const paragraph = (...runs: string[]) => `<w:p>${runs.join('')}</w:p>`;
const complex = (instruction: string, result: string) =>
	`<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> ${instruction} </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r>${run(result)}<w:r><w:fldChar w:fldCharType="end"/></w:r>`;

const BODY = [
	paragraph(run('Dear Fir'), run('st', '<w:b/>'), run('Name of City,')),
	paragraph(run('Item 1, item 22 and Item 333')),
	`<w:tbl><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid><w:tr><w:tc>${paragraph(run('Status: open'))}</w:tc></w:tr></w:tbl>`,
	paragraph(
		run('Lives in '),
		complex('MERGEFIELD City', '«City»'),
		'<w:del w:id="1" w:author="A"><w:r><w:delText>Firstname</w:delText></w:r></w:del>',
	),
].join('');

describe('finding text', () => {
	it('finds a passage across runs, without case, with the runs and offsets that hold it', async () => {
		const found = await findDocxText(await docx(BODY), 'firstname');
		expect(found).toMatchObject({ total: 1, truncated: false });
		expect(found.matches).toEqual([
			{
				paragraphId: 'p0',
				from: { runIndex: 0, offset: 5 },
				to: { runIndex: 2, offset: 4 },
				text: 'FirstName',
				context: { before: 'Dear ', after: ' of City,' },
			},
		]);
		expect((await findDocxText(await docx(BODY), 'firstname', { matchCase: true })).total).toBe(0);
	});

	it('reads a regular expression, bounds the matches and counts them all', async () => {
		const input = await docx(BODY);
		const items = await findDocxText(input, 'Item \\d+', { regex: true, matchCase: true });
		expect(items.matches.map((match) => [match.text, match.from, match.to])).toEqual([
			['Item 1', { runIndex: 0, offset: 0 }, { runIndex: 0, offset: 6 }],
			['Item 333', { runIndex: 0, offset: 20 }, { runIndex: 0, offset: 28 }],
		]);
		const bounded = await findDocxText(input, 'item \\d+', { regex: true, maxResults: 2 });
		expect(bounded).toMatchObject({ total: 3, truncated: true });
		expect(bounded.matches).toHaveLength(2);
		// Literal text is not a pattern.
		expect((await findDocxText(input, 'Item \\d+')).total).toBe(0);
		expect((await findDocxText(input, 'of City,')).matches[0]!.context).toEqual({
			before: 'Dear FirstName ',
			after: '',
		});
		await expect(findDocxText(input, '(', { regex: true })).rejects.toThrow(
			'Invalid regular expression',
		);
		await expect(findDocxText(input, 'x', { maxResults: 0 })).rejects.toThrow('between 1 and');
	});

	it('searches table cells and field results, not field codes or deleted text', async () => {
		const input = await docx(BODY);
		expect((await findDocxText(input, 'open')).matches).toMatchObject([
			{ paragraphId: 't2-r0c0p0', from: { runIndex: 0, offset: 8 } },
		]);
		const city = await findDocxText(input, 'City»');
		expect(city.matches).toMatchObject([
			{ paragraphId: 'p3', from: { runIndex: 4, offset: 1 }, to: { runIndex: 4, offset: 6 } },
		]);
		expect((await findDocxText(input, 'MERGEFIELD')).total).toBe(0);
		expect((await findDocxText(input, 'firstname')).matches).toHaveLength(1);
	});
});

describe('bounding a regular expression', () => {
	it('refuses patterns that can backtrack catastrophically, before searching', async () => {
		// A paragraph of a's on which the first, `(a+)+$`, alone would take longer than any test timeout.
		const nested = repeatedGroups[0]!;
		const input = await docx(paragraph(run(`${'a'.repeat(5000)}!`)));
		const refused = [
			...repeatedGroups.map((pattern) => [pattern, 'a repeated group'] as const),
			['a*a*b', 'more than one unbounded'],
			['\\w+a\\w+b', 'more than one unbounded'],
			['a{2,}\\w*', 'more than one unbounded'],
			['(a)\\1', 'backreference'],
			['(?<x>a)\\k<x>', 'backreference'],
			['\\w{1,100}\\w{1,101}', 'more than 10000 choices'],
			['\\w{1,10}\\w{1,10}\\w+;', 'more than 10000 choices'],
			['(a?){1}'.repeat(14), 'more than 10000 choices'],
			['a'.repeat(DOCX_FIND_REGEX_LIMITS.pattern + 1), 'longer than 200'],
		] as const;
		for (const [pattern, why] of refused)
			await expect(findDocxText(input, pattern, { regex: true }), pattern).rejects.toThrow(why);
		// The same text, literally, is a plain search.
		expect((await findDocxText(input, nested)).total).toBe(0);
	});

	it('accepts bounded patterns, and searches only the start of a long paragraph', async () => {
		const input = await docx(
			paragraph(run('Total 12.50, ref AB-2024-07 and Mr. Smith')) +
				paragraph(run(`${'a'.repeat(DOCX_FIND_REGEX_LIMITS.paragraph)};`)),
		);
		const accepted = [
			['\\d+\\.\\d{2}', '12.50'],
			['(?<code>[A-Z]{2})-\\d{4}-\\d{2}', 'AB-2024-07'],
			['(?:Mr|Ms)\\.? \\p{Lu}\\w+', 'Mr. Smith'],
			['(?=T)\\w+', 'Total'],
		] as const;
		for (const [pattern, text] of accepted)
			expect((await findDocxText(input, pattern, { regex: true })).matches[0]?.text).toBe(text);
		// The worst pattern accepted, an unbounded quantifier beside ten bounded choices that fails at
		// every start, stays quadratic in the 10,000 characters searched; the `;` after them is not.
		// It takes a fraction of a second here and about two on a loaded CI runner; a pattern that
		// backtracks exponentially would take minutes, so the bound only has to separate the two.
		const started = performance.now();
		const worst = await findDocxText(input, '\\w{1,10}\\w+;', { regex: true });
		expect(performance.now() - started).toBeLessThan(10_000);
		expect(worst).toMatchObject({ total: 0, clipped: 1 });
		expect((await findDocxText(input, 'a;')).total).toBe(1);
	});

	it('stops a regular expression search after its time budget, however many paragraphs', async () => {
		// Each paragraph costs the worst accepted pattern a fraction of a second, so without the
		// budget forty of them would block for many seconds; a literal search is not limited.
		const long = paragraph(run(`${'a'.repeat(DOCX_FIND_REGEX_LIMITS.paragraph)};`));
		const input = await docx(long.repeat(40));
		const started = performance.now();
		const worst = await findDocxText(input, '\\w{1,10}\\w+;', { regex: true });
		expect(performance.now() - started).toBeLessThan(DOCX_FIND_REGEX_LIMITS.milliseconds + 3000);
		expect(worst.unsearched).toBeGreaterThan(0);
		expect(worst.unsearched).toBeLessThan(40);
		expect(await findDocxText(input, 'a;')).toMatchObject({ total: 40, unsearched: 0 });
	});
});

describe('reading every story', () => {
	it('finds text and lists fields in a shared header once, a footnote and a text box', async () => {
		const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
		const refs = '<w:headerReference w:type="default" r:id="rId91"/>';
		const box = `<w:r><w:drawing><wp:inline xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"><wp:extent cx="1905000" cy="762000"/><wp:docPr id="5" name="Text Box 5"/><a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:wsp xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:cNvSpPr txBox="1"/><wps:spPr><a:prstGeom prst="rect"/></wps:spPr><wps:txbx><w:txbxContent>${paragraph(run('Box City'))}</w:txbxContent></wps:txbx><wps:bodyPr/></wps:wsp></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>`;
		const zip = await JSZip.loadAsync(await saveDocx(createDocument()));
		zip.file(
			'word/document.xml',
			`<w:document xmlns:w="${WORD_NS}" xmlns:r="${R}"><w:body>${paragraph(run('Body City'), '<w:r><w:footnoteReference w:id="1"/></w:r>', box)}<w:p><w:pPr><w:sectPr>${refs}</w:sectPr></w:pPr></w:p>${paragraph(run('More'))}<w:sectPr>${refs}</w:sectPr></w:body></w:document>`,
		);
		const rels = (await zip.file('word/_rels/document.xml.rels')!.async('string')).replace(
			'</Relationships>',
			`<Relationship Id="rId91" Type="${R}/header" Target="header91.xml"/><Relationship Id="rId92" Type="${R}/footnotes" Target="footnotes91.xml"/></Relationships>`,
		);
		zip.file('word/_rels/document.xml.rels', rels);
		zip.file(
			'word/header91.xml',
			`<w:hdr xmlns:w="${WORD_NS}">${paragraph(run('Header '), complex('PAGE', '1'), run(' City'))}</w:hdr>`,
		);
		zip.file(
			'word/footnotes91.xml',
			`<w:footnotes xmlns:w="${WORD_NS}"><w:footnote w:id="1"><w:p><w:r><w:footnoteRef/></w:r>${run(' Note City')}</w:p></w:footnote></w:footnotes>`,
		);
		const input = await zip.generateAsync({ type: 'uint8array' });
		const found = await findDocxText(input, 'city');
		expect(found.matches.map((match) => match.paragraphId).sort()).toEqual(
			['fn1-p0', 'p0', 'txbx5-p0', 'wordheader91xml-p0'].sort(),
		);
		expect(found.total).toBe(4);
		expect((await listDocxFields(input)).fields).toMatchObject([
			{ paragraphId: 'wordheader91xml-p0', runIndex: 1, instruction: 'PAGE', result: '1' },
		]);
	});
});

describe('listing fields', () => {
	it('lists simple and complex fields, outer before nested, with the text they show', async () => {
		const nested = `<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> IF </w:instrText></w:r>${complex('MERGEFIELD Status', 'open')}<w:r><w:instrText xml:space="preserve"> = "open" "Yes" "No" </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r>${run('Yes')}<w:r><w:fldChar w:fldCharType="end"/></w:r>`;
		const input = await docx(
			[
				paragraph(
					run('To '),
					`<w:fldSimple w:instr=" MERGEFIELD FirstName "><w:r><w:t>«FirstName»</w:t></w:r></w:fldSimple>`,
				),
				paragraph(nested),
				// As Word saves a field nested in an instruction: a fldSimple whose result is code text.
				paragraph(
					'<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> IF </w:instrText></w:r><w:fldSimple w:instr=" MERGEFIELD City "><w:r><w:instrText>«City»</w:instrText></w:r></w:fldSimple><w:r><w:instrText xml:space="preserve"> = "" "" "x" </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r>',
					run('x'),
					'<w:r><w:fldChar w:fldCharType="end"/></w:r>',
				),
				`<w:tbl><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid><w:tr><w:tc>${paragraph(complex('DATE \\@ "yyyy"', '2026'))}</w:tc></w:tr></w:tbl>`,
			].join(''),
		);
		const listed = await listDocxFields(input);
		expect(listed).toMatchObject({ total: 6, truncated: false });
		expect(listed.fields).toEqual([
			{
				paragraphId: 'p0',
				runIndex: 1,
				fieldInstanceId: 'p0:simple-field-0',
				instruction: 'MERGEFIELD FirstName',
				result: '«FirstName»',
				simple: true,
			},
			{
				paragraphId: 'p1',
				runIndex: 0,
				fieldInstanceId: 'p1:field-0',
				instruction: 'IF { MERGEFIELD Status } = "open" "Yes" "No"',
				result: 'Yes',
				simple: false,
			},
			{
				paragraphId: 'p1',
				runIndex: 2,
				fieldInstanceId: 'p1:field-1',
				instruction: 'MERGEFIELD Status',
				result: 'open',
				simple: false,
			},
			{
				paragraphId: 'p2',
				runIndex: 0,
				fieldInstanceId: 'p2:field-0',
				instruction: 'IF { MERGEFIELD City } = "" "" "x"',
				result: 'x',
				simple: false,
			},
			{
				paragraphId: 'p2',
				runIndex: 2,
				fieldInstanceId: 'p2:simple-field-0',
				instruction: 'MERGEFIELD City',
				result: '«City»',
				simple: true,
			},
			{
				paragraphId: 't3-r0c0p0',
				runIndex: 0,
				fieldInstanceId: 't3-r0c0p0:field-0',
				instruction: 'DATE \\@ "yyyy"',
				result: '2026',
				simple: false,
			},
		]);
		const first = await listDocxFields(input, { maxResults: 1 });
		expect(first).toMatchObject({ total: 6, truncated: true });
		expect(first.fields).toHaveLength(1);
	});
});

describe('listing fields whose result spans blocks', () => {
	it('lists a field whose result is a table at its begin, with the paragraph where it ends', async () => {
		const { fields, total } = await listDocxFields(await spanningFieldDocx(TABLE_FIELD_BODY));
		expect(total).toBe(1);
		expect(fields).toEqual([
			{
				paragraphId: 'p1',
				runIndex: 0,
				fieldInstanceId: 'p1:field-0',
				instruction: 'MERGEFIELD Summary',
				result: 'A\nB\n1\n2',
				simple: false,
				endParagraphId: 'p3',
			},
		]);
	});

	it('lists a field over paragraphs before the field nested in its result', async () => {
		const { fields } = await listDocxFields(await spanningFieldDocx(PARAGRAPHS_FIELD_BODY));
		expect(fields).toEqual([
			{
				paragraphId: 'p1',
				runIndex: 1,
				fieldInstanceId: 'p1:field-0',
				instruction: 'TOC \\o "1-1"',
				result: 'One\nTwo\nThree 4',
				simple: false,
				endParagraphId: 'p3',
			},
			expect.objectContaining({ paragraphId: 'p3', instruction: 'PAGE', result: '4' }),
		]);
		expect(fields[1]).not.toHaveProperty('endParagraphId');
	});

	it('lists thousands of nested fields in linear time, each result cut after 10,000 characters', async () => {
		// Finding each `end` by rescanning the paragraphs after its `begin`, and reading every
		// field's whole range, took minutes for this body; one pass and bounded reads take well
		// under a second, so the bound only has to separate the two.
		const input = await spanningFieldDocx(nestedSpanningFieldsBody(3000));
		const started = performance.now();
		const { fields, total } = await listDocxFields(input);
		expect(performance.now() - started).toBeLessThan(3000);
		expect(total).toBe(3000);
		expect(fields).toHaveLength(1000);
		expect(fields[0]).toMatchObject({ paragraphId: 'p0', instruction: 'QUOTE x' });
		expect(fields[0]!.result).toHaveLength(DOCX_FIND_REGEX_LIMITS.paragraph);
		expect(fields[0]!.result.startsWith('text here\ntext here')).toBe(true);
		expect(fields[1]).toMatchObject({ paragraphId: 'p1', endParagraphId: 'p3000' });
	});
});

it('finds and lists through the tool definitions', async () => {
	const find = findAutomationTool('docx_find_text');
	const fields = findAutomationTool('docx_list_fields');
	if (find?.kind !== 'read' || fields?.kind !== 'read') throw new Error('expected read tools');
	const input = await docx(BODY);
	expect(await find.run(input, { text: 'item', maxResults: 1 })).toMatchObject({
		matches: [{ paragraphId: 'p1', text: 'Item' }],
		total: 3,
	});
	expect(await fields.run(input, {})).toMatchObject({
		fields: [{ paragraphId: 'p3', runIndex: 1, instruction: 'MERGEFIELD City' }],
	});
	await expect(find.run(input, { text: '' })).rejects.toThrow('Invalid docx_find_text parameters');
	await expect(fields.run(input, { maxResults: 0 })).rejects.toThrow(
		'Invalid docx_list_fields parameters',
	);
});
