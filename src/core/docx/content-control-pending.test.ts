import { describe, expect, it } from 'vitest';
import {
	acceptAllRevisions,
	createDocument,
	loadDocx,
	rejectAllRevisions,
	saveDocx,
} from './index';
import type { ContentControl } from './content-control-model';
import { pendingEditOf, withPending } from './content-control-pending';
import type { DocumentModel, Paragraph, Revision } from './model';

const revision = (kind: Revision['kind'], id: string): Revision => ({ kind, id, author: 'Ada' });
const box: ContentControl = { id: '7', level: 'block', kind: 'checkbox', checked: true };
/** A check box ticked with Track Changes on. */
function ticked(): DocumentModel {
	const paragraph: Paragraph = {
		type: 'paragraph',
		id: 'p',
		runs: [
			{ text: '\u2612', revision: revision('insert', '2') },
			{ text: '\u2610', revision: revision('delete', '1') },
		],
		contentControl: withPending(box, { revisions: ['1', '2'], before: { checked: false } }),
	};
	return { ...createDocument(), blocks: [paragraph] };
}
const first = (model: DocumentModel) => model.blocks[0] as Paragraph;

describe('a tracked edit of a control', () => {
	it('gives back its state with its text', () => {
		expect(first(rejectAllRevisions(ticked())).contentControl).toEqual({ ...box, checked: false });
		expect(first(acceptAllRevisions(ticked())).contentControl).toEqual(box);
	});

	it('leaves the control alone when its revisions are not in the document', () => {
		const model = ticked();
		first(model).runs = [{ text: '\u2612', revision: revision('insert', '9') }];
		expect(first(rejectAllRevisions(model)).contentControl!.checked).toBe(true);
	});

	it('is not written to the file', async () => {
		const { model } = await loadDocx(await saveDocx(ticked()));
		expect(JSON.stringify(model)).not.toContain('pendingEdit');
	});
});

it.each([
	5,
	{},
	{ revisions: 'x', before: {} },
	{ revisions: ['1'], before: null },
	{ revisions: Array(2000).fill('1'), before: {} },
])('reads no pending edit from %j', (pendingEdit) => {
	expect(pendingEditOf({ ...box, pendingEdit } as unknown as ContentControl)).toBeUndefined();
});

it('reads only the state a control has', () => {
	const pendingEdit = {
		revisions: ['1', 2],
		before: { checked: 'yes', fullDate: 'x'.repeat(65), extra: 1 },
		after: { showingPlaceholder: true },
	};
	expect(pendingEditOf({ ...box, pendingEdit } as unknown as ContentControl)).toEqual({
		revisions: ['1'],
		before: {},
		after: { showingPlaceholder: true },
	});
});
