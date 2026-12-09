import { describe, expect, it } from 'vitest';
import { acceptAllRevisions, createDocument, rejectAllRevisions } from './index';
import type { DocumentModel, Paragraph, TextRun } from './index';

// A footer (or note) resolved through the model: "X" typed after "I" and "E" deleted in "IRESP",
// tracked. Resolving it must leave the runs an untracked edit leaves (one text node per
// formatting in the editor), or the part is saved split into other runs.
const ins = { kind: 'insert', id: '1', author: 'Ann' } as const;
const del = { kind: 'delete', id: '2', author: 'Ann' } as const;
const props = { fontSize: 8, revisionSessionId: '00B33635' };
const footer = (runs: TextRun[]): DocumentModel => {
	const model = createDocument();
	const paragraph: Paragraph = { type: 'paragraph', id: 'f-p0', runs };
	model.sections = [
		{
			...(model.sections?.[0] ?? {}),
			footers: { default: { partName: 'word/footer1.xml', blocks: [paragraph] } },
		} as NonNullable<DocumentModel['sections']>[number],
	];
	return model;
};
const runsOf = (model: DocumentModel) =>
	(model.sections![0]!.footers!.default!.blocks[0] as Paragraph).runs;

describe('resolving revisions joins the runs an untracked edit would leave', () => {
	const tracked = () =>
		footer([
			{ text: 'I', ...props },
			{ text: 'X', ...props, revision: ins },
			{ text: 'R', ...props },
			{ text: 'E', ...props, revision: del },
			{ text: 'SP', ...props },
			{ text: '5', fontSize: 8, revisionSessionId: '009C161B' },
			{ text: '', fieldChar: 'begin', ...props },
			{ text: ' PAGE ', ...props, fieldCode: ' PAGE ' } as TextRun,
		]);
	it('accept', () => {
		expect(runsOf(acceptAllRevisions(tracked())).map((run) => run.text)).toEqual([
			'IXRSP',
			'5',
			'',
			' PAGE ',
		]);
	});
	it('reject', () => {
		expect(runsOf(rejectAllRevisions(tracked())).map((run) => run.text)).toEqual([
			'IRESP',
			'5',
			'',
			' PAGE ',
		]);
	});
	it('leaves a paragraph without a resolved revision as it is', () => {
		const model = footer([
			{ text: 'A', ...props },
			{ text: 'B', ...props },
		]);
		expect(runsOf(acceptAllRevisions(model)).map((run) => run.text)).toEqual(['A', 'B']);
	});
});
