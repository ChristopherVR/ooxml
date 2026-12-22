// Combining copies of a document three people changed: Cal's changes are in both copies, which
// were then sent to Ann and to Bo.
import { describe, expect, it } from 'vitest';
import type { DocumentModel, Table } from '../../model';
import { loadDocx } from '../../parse';
import { acceptAllRevisions, listRevisions, rejectAllRevisions } from '../../revision-commands';
import { bodyText, docx, p, tbl } from '../../test-support/compare-docs';
import { combineDocuments } from '../compare';

const DATE = 'w:date="2026-01-02T00:00:00Z"';
let id = 0;
const by = (author: string) => `w:id="${++id}" w:author="${author}" ${DATE}`;
const t = (text: string) => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`;
const ins = (author: string, text: string) => `<w:ins ${by(author)}>${t(text)}</w:ins>`;
const cut = (author: string, text: string) =>
	`<w:del ${by(author)}><w:r><w:delText xml:space="preserve">${text}</w:delText></w:r></w:del>`;
/** Text Cal inserted and `author` then deleted. */
const cutOfCal = (author: string, text: string) =>
	`<w:ins ${by('Cal')}>${cut(author, text)}</w:ins>`;
const para = (...content: string[]) => `<w:p>${content.join('')}</w:p>`;
const marked = (tag: 'ins' | 'del', author: string, ...content: string[]) =>
	`<w:p><w:pPr><w:rPr><w:${tag} ${by(author)}/></w:rPr></w:pPr>${content.join('')}</w:p>`;
const row = (marks: string, ...cells: string[]) =>
	`<w:tr>${marks && `<w:trPr>${marks}</w:trPr>`}${cells
		.map((cell) => `<w:tc><w:p>${cell}</w:p></w:tc>`)
		.join('')}</w:tr>`;
const insRow = (author: string, ...cells: string[]) =>
	row(`<w:ins ${by(author)}/>`, ...cells.map((cell) => (cell ? ins(author, cell) : '')));
const table = (...rows: string[]) =>
	`<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/></w:tblGrid>${rows.join('')}</w:tbl>`;
const FIRST = row('', t('A'), t('B'));
const LAST = row('', t('C'), t('D'));

const combine = async (a: string, b: string) =>
	combineDocuments(await docx(a), await docx(b), {
		author: 'Unmarked',
		date: '2026-01-01T00:00:00Z',
	});

/** The text with only `author`'s changes: everyone else's rejected, then theirs accepted. */
function alone(model: DocumentModel, author: string): string[] {
	const others = [...new Set(listRevisions(model).map((entry) => entry.author))];
	const authors = [...others, 'Ann', 'Bo', 'Cal'].filter((name) => name !== author);
	return bodyText(acceptAllRevisions(rejectAllRevisions(model, { authors })));
}
const outcomes = (model: DocumentModel) => ({
	accepted: bodyText(acceptAllRevisions(model)),
	rejected: bodyText(rejectAllRevisions(model)),
	ann: alone(model, 'Ann'),
	bo: alone(model, 'Bo'),
	cal: alone(model, 'Cal'),
});
const tables = (model: DocumentModel) =>
	model.blocks.filter((block): block is Table => block.type === 'table');

describe('combining the changes of three people', () => {
	it('shows an insertion both copies hold once where one reviewer typed into it', async () => {
		const { model, conflicts } = await combine(
			para(t('The '), ins('Cal', 'big '), ins('Ann', 'very '), ins('Cal', 'red '), t('fox.')),
			para(t('The '), ins('Cal', 'big red '), t('fox'), ins('Bo', ' ran'), t('.')),
		);
		expect(outcomes(model)).toEqual({
			accepted: ['The big very red fox ran.'],
			rejected: ['The fox.'],
			ann: ['The very fox.'],
			bo: ['The fox ran.'],
			cal: ['The big red fox.'],
		});
		expect(conflicts.text).toBe(0);
	});

	it('finds the insertion where a word of it was typed into', async () => {
		const { model } = await combine(
			para(t('A '), ins('Cal', 'colo'), ins('Ann', 'u'), ins('Cal', 'r '), t('map.')),
			para(t('A '), ins('Cal', 'color '), t('map.')),
		);
		expect(outcomes(model)).toMatchObject({
			accepted: ['A colour map.'],
			rejected: ['A map.'],
			cal: ['A color map.'],
		});
	});

	it("keeps a reviewer's deletion of part of an insertion both copies hold", async () => {
		const a = para(t('The '), cutOfCal('Ann', 'big '), ins('Cal', 'red '), t('fox.'));
		const b = para(t('The '), ins('Cal', 'big red '), t('fox.'));
		for (const { model } of [await combine(a, b), await combine(b, a)])
			expect(outcomes(model)).toEqual({
				accepted: ['The red fox.'],
				rejected: ['The fox.'],
				ann: ['The fox.'],
				bo: ['The fox.'],
				cal: ['The big red fox.'],
			});
	});

	it('keeps a deletion of text the other copy still shows as inserted', async () => {
		const a = para(t('The '), cut('Ann', 'big '), t('fox.'));
		const b = para(t('The '), ins('Cal', 'big '), t('fox.'));
		for (const { model } of [await combine(a, b), await combine(b, a)]) {
			expect(outcomes(model)).toEqual({
				accepted: ['The fox.'],
				rejected: ['The fox.'],
				ann: ['The fox.'],
				bo: ['The fox.'],
				cal: ['The big fox.'],
			});
			const run = model.blocks.flatMap((block) =>
				block.type === 'paragraph' ? block.runs.filter((item) => item.revision) : [],
			);
			expect(run).toMatchObject([
				{
					text: 'big ',
					revision: { kind: 'delete', author: 'Ann' },
					insertion: { kind: 'insert', author: 'Cal' },
				},
			]);
		}
	});

	it('keeps the deletion of a paragraph the other copy still shows as inserted', async () => {
		const a = p('One.') + marked('del', 'Ann', cut('Ann', 'Two.')) + p('Three.');
		const b = p('One.') + marked('ins', 'Cal', ins('Cal', 'Two.')) + p('Three.');
		for (const { model } of [await combine(a, b), await combine(b, a)]) {
			expect(outcomes(model)).toMatchObject({
				accepted: ['One.', 'Three.'],
				rejected: ['One.', 'Three.'],
				cal: ['One.', 'Two.', 'Three.'],
			});
			expect(model.blocks[1]).toMatchObject({
				markRevision: { kind: 'delete', author: 'Ann' },
				markInsertion: { kind: 'insert', author: 'Cal' },
			});
		}
	});

	it('keeps an accepted insertion with what was typed into it', async () => {
		const { model } = await combine(
			p('One.') + para(t('From '), ins('Ann', 'me and '), t('Cal.')) + p('Three.'),
			p('One.') + marked('ins', 'Cal', ins('Cal', 'From Cal.')) + p('Three.'),
		);
		expect(outcomes(model)).toMatchObject({
			accepted: ['One.', 'From me and Cal.', 'Three.'],
			rejected: ['One.', 'Three.'],
			cal: ['One.', 'From Cal.', 'Three.'],
		});
	});

	it('does not take two sentences that share a word for one', async () => {
		const { model } = await combine(
			p('Top.', 'The cat sat on a mat.', 'End.'),
			p('Top.') + marked('ins', 'Bo', ins('Bo', 'The dog ran.')) + p('End.'),
		);
		expect(bodyText(rejectAllRevisions(model))).toEqual(['Top.', 'The cat sat on a mat.', 'End.']);
		expect(bodyText(acceptAllRevisions(model))).toEqual(['Top.', 'The dog ran.', 'End.']);
	});

	it('shows a row both copies hold once with what was changed in it', async () => {
		const edited = row(
			`<w:ins ${by('Cal')}/>`,
			ins('Cal', 'New ') + ins('Ann', 'and ') + ins('Cal', 'row'),
			ins('Cal', 'x'),
		);
		const { model, conflicts } = await combine(
			table(FIRST, edited, LAST),
			table(FIRST, insRow('Cal', 'New row', 'x'), insRow('Bo', 'Mine', 'y'), LAST),
		);
		expect(tables(model)).toHaveLength(1);
		expect(outcomes(model)).toEqual({
			accepted: ['A', 'B', 'New and row', 'x', 'Mine', 'y', 'C', 'D'],
			rejected: ['A', 'B', 'C', 'D'],
			ann: ['A', 'B', 'C', 'D'],
			bo: ['A', 'B', 'Mine', 'y', 'C', 'D'],
			cal: ['A', 'B', 'New row', 'x', 'C', 'D'],
		});
		expect(conflicts.text).toBe(0);
	});

	it('keeps the deletion of a row the other copy still shows as inserted', async () => {
		const deleted = row(`<w:del ${by('Ann')}/>`, cut('Ann', 'New'), cut('Ann', 'x'));
		const { model } = await combine(
			table(FIRST, deleted, LAST),
			table(FIRST, insRow('Cal', 'New', 'x'), LAST),
		);
		expect(tables(model)[0]!.rowProperties?.[1]).toMatchObject({
			revision: { kind: 'delete', author: 'Ann' },
			insertion: { kind: 'insert', author: 'Cal' },
		});
		expect(outcomes(model)).toMatchObject({
			accepted: ['A', 'B', 'C', 'D'],
			rejected: ['A', 'B', 'C', 'D'],
			cal: ['A', 'B', 'New', 'x', 'C', 'D'],
		});
	});

	it('counts blank rows instead of taking one for all of them', async () => {
		const { model } = await combine(
			table(FIRST, insRow('Ann', '', ''), insRow('Ann', '', ''), LAST),
			table(FIRST, insRow('Bo', '', ''), LAST),
		);
		expect(tables(model)[0]!.rows).toHaveLength(4);
		expect(bodyText(rejectAllRevisions(model))).toEqual(['A', 'B', 'C', 'D']);
	});

	it('merges the rows of a table whose cells hold a bookmark and tracked changes', async () => {
		const marks = '<w:bookmarkStart w:id="900" w:name="here"/><w:bookmarkEnd w:id="900"/>';
		const first = row('', marks + t('A'), t('B'));
		const { model, warnings, conflicts } = await combine(
			table(first, insRow('Ann', 'From Ann', '1'), LAST),
			table(
				first,
				row('', cut('Bo', 'C') + ins('Bo', 'See'), t('D')),
				insRow('Bo', 'From Bo', '2'),
			),
		);
		expect(tables(model)).toHaveLength(1);
		expect(warnings).toEqual([]);
		expect(conflicts.text).toBe(0);
		expect(outcomes(model)).toMatchObject({
			accepted: ['A', 'B', 'From Ann', '1', 'See', 'D', 'From Bo', '2'],
			rejected: ['A', 'B', 'C', 'D'],
			ann: ['A', 'B', 'From Ann', '1', 'C', 'D'],
			bo: ['A', 'B', 'See', 'D', 'From Bo', '2'],
		});
	});

	it("says so and keeps both reviewers' rows where a table cannot be merged", async () => {
		// No column of the other copy has the same text, so which ones were added is not known.
		const wide = tbl(['X', 'B', 'E', 'F'], ['C', 'Y', 'G', 'H']);
		const { model, warnings, conflicts } = await combine(
			table(FIRST, insRow('Ann', 'From Ann', '1'), LAST),
			wide,
		);
		expect(warnings.join(' ')).toContain('shown twice');
		expect(conflicts.text).toBe(1);
		expect(bodyText(acceptAllRevisions(model))).toEqual(
			expect.arrayContaining(['From Ann', '1', 'E', 'F', 'G', 'H']),
		);
		expect(bodyText(rejectAllRevisions(model))).toEqual(['A', 'B', 'C', 'D']);
	});

	it('saves a row inserted and then deleted so that it loads the same', async () => {
		const both = `<w:ins ${by('Cal')}/><w:del ${by('Ann')}/>`;
		const source = await docx(
			p('Top') + table(FIRST, row(both, cutOfCal('Ann', 'New'), ''), LAST) + p('End'),
		);
		const result = await combineDocuments(source, source, { author: 'Unmarked' });
		const reloaded = (await loadDocx(result.bytes)).model;
		expect(tables(reloaded)[0]!.rowProperties?.[1]).toMatchObject({
			revision: { kind: 'delete', author: 'Ann' },
			insertion: { kind: 'insert', author: 'Cal' },
		});
		expect(bodyText(rejectAllRevisions(reloaded))).toEqual(['Top', 'A', 'B', 'C', 'D', 'End']);
	});
});
