import { describe, expect, it } from 'vitest';
import type { DocumentModel } from '../../model';
import { loadDocx } from '../../parse';
import {
	acceptAllRevisions,
	acceptRevision,
	listRevisions,
	rejectAllRevisions,
	rejectRevision,
} from '../../revision-commands';
import { bodyText, docx } from '../../test-support/compare-docs';
import { combineDocuments } from '../compare';

let id = 0;
const by = (author: string) => `w:id="${++id}" w:author="${author}" w:date="2026-01-02T00:00:00Z"`;
const t = (text: string, props = '') =>
	`<w:r>${props}<w:t xml:space="preserve">${text}</w:t></w:r>`;
const format = (author: string, text: string, style = '<w:b/>', prior = '') =>
	t(
		text,
		`<w:rPr>${style}<w:rPrChange ${by(author)}><w:rPr>${prior}</w:rPr></w:rPrChange></w:rPr>`,
	);
const p = (content: string) => `<w:p>${content}</w:p>`;
const phrase = 'The quick fox ran.';
const middle = p(t('Middle.'));
const end = p(t('End.'));
const side = (tag: 'moveFrom' | 'moveTo', content: string) => {
	const mark = by('Ann');
	const start = by('Ann');
	const range = id;
	return p(
		`<w:pPr><w:rPr><w:${tag} ${mark}/></w:rPr></w:pPr>` +
			`<w:${tag}RangeStart ${start} w:name="m"/><w:${tag} ${by('Ann')}>${content}</w:${tag}>` +
			`<w:${tag}RangeEnd w:id="${range}"/>`,
	);
};
const move = (to = t(phrase), from = t(phrase)) =>
	side('moveFrom', from) + middle + side('moveTo', to) + end;
const review = (word = format('Bo', 'quick'), tail = t(' fox ran.')) =>
	p(t('The ') + word + tail) + middle + end;

async function combine(
	a: string,
	b: string,
	keepFormattingFrom: 'original' | 'revised' = 'original',
) {
	return combineDocuments(await docx(a), await docx(b), {
		author: 'Unmarked',
		date: '2026-01-03T00:00:00Z',
		keepFormattingFrom,
	});
}

const styled = (model: DocumentModel, key: 'bold' | 'italic' = 'bold') =>
	model.blocks.flatMap((block) =>
		block.type === 'paragraph'
			? [
					block.runs
						.filter((run) => run[key])
						.map((run) => run.text)
						.join(''),
				]
			: [],
	);

describe.each([false, true])(
	'Combine with a format change across a move (mover last: %s)',
	(turned) => {
		const both = (ann: string, bo: string, keep: 'original' | 'revised' = 'original') =>
			turned ? combine(bo, ann, keep) : combine(ann, bo, keep);

		it('keeps one reviewable change through either move decision, including after save', async () => {
			const result = await both(move(), review());
			expect(result.summary.formatChanges).toBe(1);
			expect(result.reviewers).toContainEqual({ author: 'Bo', changes: 1 });
			expect(result.conflicts).toEqual({ text: 0, formatting: 0 });
			for (const model of [result.model, (await loadDocx(result.bytes)).model]) {
				const all = acceptAllRevisions(model);
				expect(bodyText(all)).toEqual(['Middle.', phrase, 'End.']);
				expect(styled(all)).toEqual(['', 'quick', '']);
				const none = rejectAllRevisions(model);
				expect(bodyText(none)).toEqual([phrase, 'Middle.', 'End.']);
				expect(styled(none)).toEqual(['', '', '']);
				const entries = listRevisions(model);
				const formatting = entries.find((entry) => entry.author === 'Bo')!;
				expect(formatting.kind).toBe('formatChange');
				const movement = entries.find((entry) => entry.kind === 'moveFrom')!;
				const stay = rejectRevision(model, movement.id);
				expect(styled(acceptAllRevisions(stay))).toEqual(['quick', '', '']);
				const moved = acceptRevision(model, movement.id);
				expect(styled(acceptAllRevisions(moved))).toEqual(['', 'quick', '']);
				expect(styled(rejectAllRevisions(moved))).toEqual(['', '', '']);
				expect(styled(acceptAllRevisions(rejectRevision(model, formatting.id)))).toEqual([
					'',
					'',
					'',
				]);
				expect(styled(rejectAllRevisions(acceptRevision(model, formatting.id)))).toEqual([
					'quick',
					'',
					'',
				]);
			}
		});

		it('uses the named move among duplicate paragraphs and spans destination runs', async () => {
			const first = p(t(phrase));
			const result = await both(first + move(t('The qu') + t('ick fox ran.')), first + review());
			const accepted = acceptAllRevisions(result.model);
			expect(bodyText(accepted)).toEqual([phrase, 'Middle.', phrase, 'End.']);
			expect(styled(accepted)).toEqual(['', '', 'quick', '']);
		});

		it('carries a tracked removal of bold and can restore it', async () => {
			const original = t('The ') + t('quick', '<w:rPr><w:b/></w:rPr>') + t(' fox ran.');
			const bo = review(format('Bo', 'quick', '<w:b w:val="0"/>', '<w:b/>'));
			const { model } = await both(move(original, original), bo);
			expect(styled(acceptAllRevisions(model))).toEqual(['', '', '']);
			expect(styled(acceptAllRevisions(rejectAllRevisions(model, { authors: ['Bo'] })))).toEqual([
				'',
				'quick',
				'',
			]);
		});

		it('aligns adjacent changes after a supplementary character', async () => {
			const ann = move(t('A😀BC') + t('DE'), t('A😀BCDE'));
			const bo =
				p(t('A😀') + format('Bo', 'B') + format('Bo', 'CD', '<w:i/>') + t('E')) + middle + end;
			const { model, summary } = await both(ann, bo);
			const all = acceptAllRevisions(model);
			expect(summary.formatChanges).toBe(2);
			expect(styled(all)).toEqual(['', 'B', '']);
			expect(styled(all, 'italic')).toEqual(['', 'CD', '']);
			expect(bodyText(all)).toEqual(['Middle.', 'A😀BCDE', 'End.']);
		});

		it('leaves a change on the source when the passage includes a page break', async () => {
			const br = '<w:r><w:br w:type="page"/></w:r>';
			const passage = t('The quick') + br + t('fox ran.');
			const { model, conflicts } = await both(
				move(passage, passage),
				review(undefined, br + t('fox ran.')),
			);
			expect(conflicts.formatting).toBe(1);
			expect(styled(acceptAllRevisions(model))).toEqual(['', '', '']);
			expect(styled(acceptAllRevisions(rejectAllRevisions(model, { authors: ['Ann'] })))).toEqual([
				'quick',
				'',
				'',
			]);
		});

		it('keeps the other changes in the passage aligned', async () => {
			const changes =
				`<w:ins ${by('Bo')}>${t(' red')}</w:ins>` +
				t(' ') +
				`<w:del ${by('Bo')}><w:r><w:delText xml:space="preserve">fox </w:delText></w:r></w:del>` +
				t('ran.');
			const { model, conflicts } = await both(move(), review(undefined, changes));
			const all = acceptAllRevisions(model);
			expect(bodyText(all)).toEqual(['Middle.', 'The quick red ran.', 'End.']);
			expect(styled(all)).toEqual(['', 'quick', '']);
			expect(conflicts).toEqual({ text: 1, formatting: 0 });
		});

		it('honours the chosen copy for just the overlapping characters', async () => {
			const ann = move(t('The qu') + format('Ann', 'ick', '<w:i/>') + t(' fox ran.'));
			for (const keep of ['original', 'revised'] as const) {
				const { model, conflicts } = await both(ann, review(), keep);
				const preferBo = (keep === 'original') === turned;
				const accepted = acceptAllRevisions(model);
				expect(conflicts).toEqual({ text: 0, formatting: 1 });
				expect(styled(accepted)).toEqual(['', preferBo ? 'quick' : 'qu', '']);
				expect(styled(accepted, 'italic')).toEqual(['', preferBo ? '' : 'ick', '']);
			}
		});

		it('counts an unequal move without guessing which word to style', async () => {
			const { model, conflicts } = await both(move(t('The fox ran.')), review());
			expect(conflicts.formatting).toBe(1);
			expect(styled(acceptAllRevisions(model))).toEqual(['', '', '']);
			expect(styled(acceptAllRevisions(rejectAllRevisions(model, { authors: ['Ann'] })))).toEqual([
				'quick',
				'',
				'',
			]);
		});
	},
);
