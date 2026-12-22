// Canonical modern DOCX implementation; legacy CFB codecs live in ole2.
// LISTNUM counts outside the main document (measured, Word 16.0.20625): a page's footer counts on
// from its header, and all text boxes of a story count as one.
import { documentParagraphs, mapStoryBlocks } from '../cell-blocks';
import { fieldName } from '../field-runs';
import { fieldResultSpans } from '../field-result-spans';
import type { ListNumberFields } from '../list-number-fields';
import type { Block, DocumentModel } from '../model';
import { computeListNumbering } from '../numbering-format';

/** Where a story's LISTNUM fields find what they show. */
export type ListNumberResults = Pick<ListNumberFields, 'result'>;

/** Whether a LISTNUM field stands in `blocks` themselves, text boxes not included. */
export const hasListNumber = (blocks: readonly Block[]) =>
	documentParagraphs(blocks).some((paragraph) =>
		fieldResultSpans(paragraph.runs, { resultless: true }).some(
			(field) => fieldName(field.instr) === 'LISTNUM',
		),
	);

/**
 * The LISTNUM results of each of `stories`, counted through all of them in order. Paragraph ids
 * need only be unique within one story.
 */
export function countListNumbersTogether(
	model: DocumentModel,
	stories: readonly (readonly Block[])[],
): ListNumberResults[] {
	const blocks = stories.flatMap((story, index) =>
		mapStoryBlocks(
			[...story],
			(paragraph) => ({ ...paragraph, id: `${index}:${paragraph.id}` }),
			(id) => `${index}:${id}`,
		),
	);
	const { listNumbers } = computeListNumbering({ ...model, blocks });
	return stories.map((_, index) => ({
		result: (id, from) => listNumbers.result(`${index}:${id}`, from),
	}));
}
