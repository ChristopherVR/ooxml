import type { Block } from '../model';
import type { MailMergeRecord } from './data-source';
import type { RegionRows } from './region-data';

export interface Region {
	children: Region[];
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
	rowsFor: RegionRows,
	cursor: Position = { block: 0, run: 0 },
	stop: Position = { block: blocks.length, run: 0 },
	parent?: MailMergeRecord,
	continues = false,
): Generator<Fragment> {
	const piece = (part: Block[]): Fragment => ({
		blocks: part,
		join: continues && part[0]?.id === blocks[cursor.block]?.id,
		...(parent && { record: parent }),
	});
	for (const region of regions) {
		const start = { block: region.from, run: region.firstRun };
		const end = { block: region.to, run: region.lastRun + 1 };
		const before = sliceBlocks(blocks, cursor, start);
		if (before.length) yield piece(before);
		const joinsBefore: boolean = before.length
			? before.at(-1)?.id === blocks[start.block]?.id
			: continues && cursor.block === start.block;
		const rows = rowsFor(region.name, parent);
		for (const [index, record] of rows.entries()) {
			const join = index === 0 ? joinsBefore : region.from !== region.to;
			yield* paragraphRegionFragments(blocks, region.children, rowsFor, start, end, record, join);
		}
		// Removing a region also removes the paragraph breaks in it.
		continues = rows.length > 0 || joinsBefore;
		cursor = end;
	}
	const after = sliceBlocks(blocks, cursor, stop);
	if (after.length) yield piece(after);
}
