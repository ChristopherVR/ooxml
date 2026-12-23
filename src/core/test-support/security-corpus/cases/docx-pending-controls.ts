import { createDocument, rejectRevision } from '../../../docx';
import type { ContentControl } from '../../../docx/content-control-model';
import type { DocumentModel, Paragraph } from '../../../docx/model';
import type { SecurityCase } from '../case';

const CONTROLS = 20_000;
const revision = (id: string) => ({ kind: 'insert' as const, id, author: 'Mallory' });

/** A paragraph in a check box whose tick is a tracked change, as a co-author's editor sends it. */
const ticked = (index: number): Paragraph => {
	const contentControl: ContentControl = {
		id: String(index),
		level: 'block',
		kind: 'checkbox',
		checked: true,
		pendingEdit: { revisions: [`r${index}`], before: { checked: false } },
	};
	const runs = [{ text: 'x', revision: revision(`r${index}`) }];
	return { type: 'paragraph', id: `p${index}`, runs, contentControl };
};

export const cases: readonly SecurityCase[] = [
	{
		// The whole document was read again for each control.
		name: 'rejecting one change among many pending controls reads the document once',
		limits: { ms: 5_000, heapMb: 512 },
		run() {
			const model: DocumentModel = {
				...createDocument(),
				blocks: Array.from({ length: CONTROLS }, (_, index) => ticked(index)),
			};
			const blocks = rejectRevision(model, 'r7').blocks as Paragraph[];
			const pending = blocks.filter(({ contentControl }) => contentControl?.pendingEdit).length;
			return { pending, given: blocks[7]?.contentControl?.checked };
		},
		expected: { pending: CONTROLS - 1, given: false },
	},
];
