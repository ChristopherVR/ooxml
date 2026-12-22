import { describe, expect, it } from 'vitest';
import type { DocumentModel } from '../../model';
import { loadDocx } from '../../parse';
import { acceptAllRevisions, listRevisions, rejectAllRevisions } from '../../revision-commands';
import { bodyText, docx, p, tbl } from '../../test-support/compare-docs';
import { combineDocuments } from '../compare';
import { revisionSpans } from '../spans';

const OPTIONS = { author: 'Unmarked', date: '2026-01-01T00:00:00Z' };
const DATE = 'w:date="2026-01-02T00:00:00Z"';
let id = 0;
const by = (author: string) => `w:id="${++id}" w:author="${author}" ${DATE}`;
const t = (text: string) => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`;
const ins = (author: string, text: string) => `<w:ins ${by(author)}>${t(text)}</w:ins>`;
const del = (author: string, text: string) =>
	`<w:del ${by(author)}><w:r><w:delText xml:space="preserve">${text}</w:delText></w:r></w:del>`;
const para = (...content: string[]) => `<w:p>${content.join('')}</w:p>`;
const newPara = (author: string, text: string) =>
	`<w:p><w:pPr><w:rPr><w:ins ${by(author)}/></w:rPr></w:pPr>${ins(author, text)}</w:p>`;
const move = (author: string, side: 'From' | 'To', name: string, text: string) =>
	`<w:move${side}RangeStart w:id="${++id}" w:author="${author}" ${DATE} w:name="${name}"/>` +
	`<w:move${side} ${by(author)}>${t(text)}</w:move${side}><w:move${side}RangeEnd w:id="${id - 1}"/>`;

const combine = async (a: string, b: string, options = {}) =>
	combineDocuments(await docx(a), await docx(b), { ...OPTIONS, ...options });
const changes = (model: DocumentModel) =>
	listRevisions(model).map(({ kind, author }) => `${author}:${kind}`);

describe('combineDocuments', () => {
	it("keeps both reviewers' changes to one paragraph under their own names", async () => {
		const result = await combine(
			para(t('The '), del('Ann', 'quick '), t('fox jumps.')),
			para(t('The quick fox jumps'), ins('Bo', ' high'), t('.')),
		);
		expect(revisionSpans(result.model)).toEqual([
			{ kind: 'unchanged', text: 'The ' },
			{ kind: 'delete', text: 'quick ' },
			{ kind: 'unchanged', text: 'fox jumps' },
			{ kind: 'insert', text: ' high' },
			{ kind: 'unchanged', text: '.¶' },
		]);
		expect(changes(result.model)).toEqual(['Ann:delete', 'Bo:insert']);
		expect(result.reviewers).toEqual([
			{ author: 'Ann', changes: 1 },
			{ author: 'Bo', changes: 1 },
		]);
		expect(result.conflicts).toEqual({ text: 0, formatting: 0 });
		expect(bodyText(acceptAllRevisions(result.model))).toEqual(['The fox jumps high.']);
		expect(bodyText(rejectAllRevisions(result.model))).toEqual(['The quick fox jumps.']);
	});

	it('changes nothing when a copy is combined with itself', async () => {
		const body = para(t('One '), del('Ann', 'two '), ins('Ann', 'three '), t('four.'));
		const result = await combine(body, body);
		expect(changes(result.model)).toEqual(['Ann:delete', 'Ann:insert']);
		expect(result.conflicts.text).toBe(0);
	});

	it('shows both replacements where the reviewers changed the same word', async () => {
		const result = await combine(
			para(t('A '), del('Ann', 'cat'), ins('Ann', 'dog'), t(' sat.')),
			para(t('A '), del('Bo', 'cat'), ins('Bo', 'bird'), t(' sat.')),
		);
		expect(revisionSpans(result.model)).toEqual([
			{ kind: 'unchanged', text: 'A ' },
			{ kind: 'delete', text: 'cat' },
			{ kind: 'insert', text: 'dogbird' },
			{ kind: 'unchanged', text: ' sat.¶' },
		]);
		expect(changes(result.model)).toEqual(['Bo:delete', 'Ann:insert', 'Bo:insert']);
		expect(result.conflicts.text).toBe(1);
		expect(bodyText(rejectAllRevisions(result.model))).toEqual(['A cat sat.']);
	});

	it('places an insertion inside a word the other copy left alone', async () => {
		const result = await combine(
			para(t('The colo'), ins('Ann', 'u'), t('r fades.')),
			para(t('The color '), del('Bo', 'fades'), t('.')),
		);
		expect(bodyText(acceptAllRevisions(result.model))).toEqual(['The colour .']);
		expect(changes(result.model)).toEqual(['Ann:insert', 'Bo:delete']);
	});

	it('marks what differs without tracking as the combining author', async () => {
		const result = await combine(
			p('Same start.', 'Only here.', 'Same end.'),
			p('Same start.', 'Same end and more.'),
		);
		expect(new Set(listRevisions(result.model).map((entry) => entry.author))).toEqual(
			new Set(['Unmarked']),
		);
		expect(bodyText(acceptAllRevisions(result.model))).toEqual([
			'Same start.',
			'Same end and more.',
		]);
		expect(bodyText(rejectAllRevisions(result.model))).toEqual([
			'Same start.',
			'Only here.',
			'Same end.',
		]);
	});

	it('keeps an insertion tracked when the other copy already accepted it', async () => {
		const result = await combine(
			p('One two three.'),
			para(t('One '), ins('Bo', 'two '), t('three.')),
		);
		expect(changes(result.model)).toEqual(['Bo:insert']);
	});

	it('keeps inserted paragraphs of both copies, the original first', async () => {
		const result = await combine(
			p('First.') + newPara('Ann', 'From Ann.') + p('Last.'),
			p('First.') + newPara('Bo', 'From Bo.') + p('Last.'),
		);
		expect(bodyText(acceptAllRevisions(result.model))).toEqual([
			'First.',
			'From Ann.',
			'From Bo.',
			'Last.',
		]);
		expect(bodyText(rejectAllRevisions(result.model))).toEqual(['First.', 'Last.']);
	});

	it('keeps a move linked and takes a move apart when both copies moved the text', async () => {
		const text = 'four words move here';
		const moved = (author: string, order: 'end' | 'start') =>
			para(
				...(order === 'start' ? [move(author, 'To', 'm1', text)] : []),
				t('Stay one. '),
				move(author, 'From', 'm1', text),
				t(' Stay two.'),
				...(order === 'end' ? [move(author, 'To', 'm1', text)] : []),
			);
		const plain = para(t(`Stay one. ${text} Stay two.`));
		const one = await combine(moved('Ann', 'end'), plain);
		expect(changes(one.model)).toEqual(['Ann:moveFrom', 'Ann:moveTo']);
		expect(new Set(listRevisions(one.model).map((entry) => entry.move?.name)).size).toBe(1);
		const both = await combine(moved('Ann', 'end'), moved('Bo', 'start'));
		expect(changes(both.model).sort()).toEqual(['Ann:insert', 'Bo:moveFrom', 'Bo:moveTo']);
		expect(both.conflicts.text).toBe(1);
	});

	it('keeps one formatting change per text, from the copy asked for', async () => {
		const formatted = (author: string, tag: string) =>
			para(
				t('Plain '),
				`<w:r><w:rPr><w:${tag}/><w:rPrChange ${by(author)}><w:rPr/></w:rPrChange></w:rPr><w:t>text</w:t></w:r>`,
			);
		const runs = (model: DocumentModel) =>
			model.blocks.flatMap((block) => (block.type === 'paragraph' ? block.runs : []));
		const a = formatted('Ann', 'b');
		const b = formatted('Bo', 'i');
		const first = await combine(a, b);
		expect(first.conflicts.formatting).toBe(1);
		expect(runs(first.model).at(-1)).toMatchObject({ text: 'text', bold: true });
		expect(changes(first.model)).toEqual(['Ann:formatChange']);
		const second = await combine(a, b, { keepFormattingFrom: 'revised' });
		expect(runs(second.model).at(-1)).toMatchObject({ text: 'text', italic: true });
		const only = await combine(a, para(t('Plain text')));
		expect(changes(only.model)).toEqual(['Ann:formatChange']);
		expect(only.conflicts.formatting).toBe(0);
	});

	it('combines table cells and rows', async () => {
		const table = tbl(['Name', 'Score'], ['Ann', '10']);
		const cellEdit = (author: string, from: string, to: string) =>
			table.replace(t(from), del(author, from) + ins(author, to));
		const result = await combine(
			p('Top') + cellEdit('Ann', '10', '15') + p('End'),
			p('Top') + cellEdit('Bo', 'Name', 'Who') + p('End'),
		);
		expect(result.model.blocks.filter((block) => block.type === 'table')).toHaveLength(1);
		expect(changes(result.model)).toEqual(['Bo:delete', 'Bo:insert', 'Ann:delete', 'Ann:insert']);
		expect(bodyText(acceptAllRevisions(result.model))).toEqual([
			'Top',
			'Who',
			'Score',
			'Ann',
			'15',
			'End',
		]);
	});

	it('saves a package that loads to the same changes, and leaves the inputs alone', async () => {
		const a = await docx(para(t('x '), ins('Ann', 'y '), t('z')));
		const b = await docx(para(t('x '), del('Bo', 'z')));
		const copies = [a.slice(), b.slice()];
		const result = await combineDocuments(a, b, OPTIONS);
		expect([a, b]).toEqual(copies);
		const reloaded = (await loadDocx(result.bytes)).model;
		expect(changes(reloaded)).toEqual(changes(result.model));
		const ids = listRevisions(reloaded).map((entry) => entry.id);
		expect(ids.every((value) => /^\d+$/.test(value))).toBe(true);
		expect(new Set(ids).size).toBe(ids.length);
	});
});
