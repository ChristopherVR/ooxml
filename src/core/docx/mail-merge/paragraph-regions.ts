import type { Block } from '../model';
import type { MailMergeRecord } from './data-source';

interface Region {
	name: string;
	from: number;
	to: number;
	firstRun: number;
	lastRun: number;
}

interface Position {
	block: number;
	run: number;
}

interface Fragment {
	blocks: Block[];
	/** Its first paragraph joins the previously emitted paragraph. */
	join: boolean;
	record?: MailMergeRecord;
}

function sliceBlocks(blocks: Block[], from: Position, to: Position): Block[] {
	const sliced: Block[] = [];
	for (let at = from.block; at <= to.block && at < blocks.length; at++) {
		const block = blocks[at]!;
		if (block.type !== 'paragraph') {
			sliced.push(block);
			continue;
		}
		const start = at === from.block ? from.run : 0;
		const end = at === to.block ? to.run : block.runs.length;
		if (start === 0 && end === block.runs.length && (start < end || at < to.block))
			sliced.push(block);
		else if (start < end) sliced.push({ ...block, runs: block.runs.slice(start, end) });
	}
	return sliced;
}

/** Emits disjoint pieces of a story so outside fields keep the document-wide record. */
export function* paragraphRegionFragments(
	blocks: Block[],
	regions: Region[],
	rowsFor: (name: string) => readonly MailMergeRecord[],
): Generator<Fragment> {
	let cursor: Position = { block: 0, run: 0 };
	let continues = false;
	const joinsPrevious = (piece: Block[]) => continues && piece[0]?.id === blocks[cursor.block]?.id;
	for (const region of regions) {
		const start = { block: region.from, run: region.firstRun };
		const end = { block: region.to, run: region.lastRun + 1 };
		const before = sliceBlocks(blocks, cursor, start);
		if (before.length) yield { blocks: before, join: joinsPrevious(before) };
		const joinsBefore: boolean = before.length
			? before.at(-1)?.id === blocks[start.block]?.id
			: continues && cursor.block === start.block;
		const rows = rowsFor(region.name);
		const source = sliceBlocks(blocks, start, end);
		for (const [index, record] of rows.entries()) {
			yield { blocks: source, join: index === 0 ? joinsBefore : region.from !== region.to, record };
		}
		// Removing a region also removes the paragraph breaks in it, leaving one continuous range.
		continues = rows.length > 0 || joinsBefore;
		cursor = end;
	}
	const after = sliceBlocks(blocks, cursor, { block: blocks.length, run: 0 });
	if (after.length) yield { blocks: after, join: joinsPrevious(after) };
}
