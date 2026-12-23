// How the blocks of a story that a co-author's editor sent are put together: what is no paragraph
// and no table is left out before anything reads it.
import type { Block } from '../model';

/** Tables in tables: more than any page has room for, and few enough to go through them all. */
const MAX_DEPTH = 100;

const all = (value: unknown, test: (item: unknown) => boolean): boolean =>
	Array.isArray(value) && value.every(test);

/** Whether `value` is made as a paragraph or a table is; its fields may still hold anything. */
export function isBlock(value: unknown, depth = 0): value is Block {
	const block = value as Partial<Record<'type' | 'runs' | 'rows', unknown>> | null;
	if (block?.type === 'paragraph')
		return all(block.runs, (run) => typeof (run as { text?: unknown } | null)?.text === 'string');
	return (
		block?.type === 'table' &&
		depth < MAX_DEPTH &&
		all(block.rows, (row) =>
			all(row, (cell) => {
				const { paragraphs, sourceBlocks } = (cell ?? {}) as Record<string, unknown>;
				return (
					all(paragraphs, (item) => isBlock(item, depth) && item.type === 'paragraph') &&
					(sourceBlocks === undefined || all(sourceBlocks, (item) => isBlock(item, depth + 1)))
				);
			}),
		)
	);
}
