// Repeating regions of the headless merge: the content between `MERGEFIELD TableStart:<name>` and
// `MERGEFIELD TableEnd:<name>` repeats once per row of `regions[<name>]`. Markers in the rows of
// one table repeat those rows; markers in the paragraphs of one story repeat the blocks between
// them. Copies get new ids, and the writer is told which source block or row each copies, so a
// copy keeps every property and XML child of its source.
import { rowEditKey, type BlockCopy } from '../block-copies';
import { cellSourceBlocks, documentParagraphs, mapStoryBlocks } from '../cell-blocks';
import { fieldResultSpans, type FieldResultSpan } from '../field-result-spans';
import type { Block, DocumentModel, Paragraph, Table, TableCell, TextRun } from '../model';
import type { MailMergeRecord } from './data-source';
import { allRegions, blockMarkers, pairMarkers, regionMarker, rowMarkers } from './region-markers';
import { paragraphRegionFragments, type Region } from './paragraph-regions';
import type { RegionRows } from './region-data';
import { forEachBlockList, mapBlockLists, type MergeStory } from './stories';

export interface MergeRegionInfo {
	name: string;
	/** `rows`: the markers sit in the rows of one table; `paragraphs`: in one story's paragraphs. */
	kind: 'rows' | 'paragraphs';
	story: MergeStory;
}

export interface MergeRegionResult extends MergeRegionInfo {
	/** How many times the region was written: the number of rows given for it. */
	rows: number;
}

export { regionMarker } from './region-markers';

/** Each region's info, in story order. */
export function listMergeRegions(model: DocumentModel): MergeRegionInfo[] {
	const regions: MergeRegionInfo[] = [];
	forEachBlockList(model, (blocks, list) => {
		for (const block of blocks)
			if (block.type === 'table')
				for (const pair of allRegions(pairMarkers(rowMarkers(block), true)))
					regions.push({ name: pair.name, kind: 'rows', story: list.story });
		if (list.cell) return;
		for (const pair of allRegions(pairMarkers(blockMarkers(blocks))))
			regions.push({ name: pair.name, kind: 'paragraphs', story: list.story });
	});
	return regions;
}

export interface ExpandedRegions {
	model: DocumentModel;
	/** The record each copied paragraph's fields read. */
	scope: Map<string, MailMergeRecord>;
	copies: Map<string, BlockCopy>;
	regions: MergeRegionResult[];
	/** Each repeated start paragraph joins the previous record's end paragraph after projection. */
	seams: ReadonlyMap<string, string>;
}

function idSuffix(model: DocumentModel): string {
	const ids: string[] = [];
	forEachBlockList(model, (blocks) => {
		for (const block of blocks) ids.push(block.id);
	});
	let suffix = '-mm';
	while (ids.some((id) => id.includes(suffix))) suffix += 'm';
	return suffix;
}

/** Repeats every region of `model` for its rows; the markers themselves are left in place. */
export function expandRegions(model: DocumentModel, rowsFor: RegionRows): ExpandedRegions {
	const scope = new Map<string, MailMergeRecord>();
	const copies = new Map<string, BlockCopy>();
	const regions: MergeRegionResult[] = [];
	const seams = new Map<string, string>();
	const suffix = idSuffix(model);
	let serial = 0;
	const copyKey = () => {
		const tag = `${suffix}${serial++}`;
		return (id: string) => `${id}${tag}`;
	};
	let remaining = 2_000_000;
	const charge = (block: Block) => {
		for (const paragraph of documentParagraphs([block])) {
			remaining -= 1 + paragraph.runs.length;
			if (remaining < 0) throw new RangeError('Expanded merge template is too large.');
		}
	};
	function hasRegion(table: Table): boolean {
		return (
			rowMarkers(table).length > 0 ||
			table.rows.some((row) =>
				row.some((cell) =>
					cell.sourceBlocks?.some((item) => item.type === 'table' && hasRegion(item)),
				),
			)
		);
	}
	const expanded = mapBlockLists(model, (blocks, list) => {
		if (list.cell) return blocks;
		const pairs = pairMarkers(blockMarkers(blocks));
		const tables = new Set(
			blocks.filter((block) => block.type === 'table' && hasRegion(block)).map((block) => block.id),
		);
		if (!pairs.length && !tables.size) return blocks;
		const used = new Set<string>();
		const output: Block[] = [];
		for (const fragment of paragraphRegionFragments(blocks, pairs, (name, parent) => {
			const records = rowsFor(name, parent);
			regions.push({ name, kind: 'paragraphs', story: list.story, rows: records.length });
			return records;
		})) {
			if (fragment.record) for (const block of fragment.blocks) charge(block);
			const pieces = copyBlocks(fragment.blocks, used);
			const start = pieces[0];
			const previous = output.at(-1);
			if (fragment.join && start?.type === 'paragraph' && previous?.type === 'paragraph')
				seams.set(start.id, previous.id);
			for (const [index, block] of pieces.entries()) {
				if (block.type === 'table' && tables.has(fragment.blocks[index]!.id)) {
					const table = repeatRows(block, list.story, fragment.record);
					if (table.rows.length) output.push(table);
				} else {
					if (fragment.record)
						for (const paragraph of documentParagraphs([block]))
							scope.set(paragraph.id, fragment.record);
					output.push(block);
				}
			}
		}
		if (output.length) return output;
		const first = blocks.find((block): block is Paragraph => block.type === 'paragraph');
		return [{ type: 'paragraph', id: first?.id ?? copyKey()('empty'), runs: [{ text: '' }] }];
	});

	function copyBlocks(source: Block[], used: Set<string>): Block[] {
		const rekey = copyKey();
		return source.map((block) => {
			if (!used.has(block.id)) {
				used.add(block.id);
				return block;
			}
			const [copy] = mapStoryBlocks(
				[block],
				(paragraph) => ({ ...paragraph, id: rekey(paragraph.id) }),
				rekey,
			);
			const id = rekey(block.id);
			copies.set(id, { sourceId: block.id, rekey });
			return { ...copy!, id };
		});
	}

	function repeatRows(table: Table, story: MergeStory, parent?: MailMergeRecord): Table {
		const pairs = pairMarkers(rowMarkers(table), true);
		if (pairs.length) copies.set(rowEditKey(table.id), { sourceId: '', rekey: (id) => id });
		const rows: TableCell[][] = [];
		const properties: NonNullable<Table['rowProperties']> = [];
		const used = new Set<number>();
		function append(index: number, record: MailMergeRecord | undefined, rekey: BlockCopy['rekey']) {
			const source = { ...table, rows: [table.rows[index]!] };
			charge(source);
			const copy = used.has(index);
			used.add(index);
			const [mapped] = mapStoryBlocks(
				[source],
				(paragraph) => {
					const id = copy ? rekey(paragraph.id) : paragraph.id;
					if (copy) copies.set(id, { sourceId: paragraph.id, rekey });
					if (record) scope.set(id, record);
					return copy ? { ...paragraph, id } : paragraph;
				},
				copy ? rekey : undefined,
			);
			rows.push(
				(mapped as Table).rows[0]!.map((cell) => {
					if (!cell.sourceBlocks) return cell;
					const sourceBlocks: Block[] = [];
					for (const item of cellSourceBlocks(cell)) {
						if (item.type === 'paragraph' || !hasRegion(item)) sourceBlocks.push(item);
						else {
							const child = repeatRows(item, story, record);
							if (child.rows.length) sourceBlocks.push(child);
						}
					}
					return { ...cell, sourceBlocks };
				}),
			);
			if (table.rowProperties) properties.push(table.rowProperties[index] ?? {});
		}
		function emit(
			at: number,
			end: number,
			children: Region[],
			owner: MailMergeRecord | undefined,
			rekey: BlockCopy['rekey'],
		) {
			for (const pair of children) {
				while (at < pair.from) append(at++, owner, rekey);
				const records = rowsFor(pair.name, owner);
				regions.push({ name: pair.name, kind: 'rows', story, rows: records.length });
				for (const record of records)
					emit(pair.from, pair.to + 1, pair.children, record, copyKey());
				at = pair.to + 1;
			}
			while (at < end) append(at++, owner, rekey);
		}
		emit(0, table.rows.length, pairs, parent, copyKey());
		return { ...table, rows, ...(table.rowProperties && { rowProperties: properties }) };
	}

	return { model: expanded, scope, copies, regions, seams };
}

/** Joins the two partial boundary paragraphs once their fields have read their own records. */
export function joinRegionSeams(
	model: DocumentModel,
	seams: ReadonlyMap<string, string>,
	touched: Set<string>,
): DocumentModel {
	if (!seams.size) return model;
	return mapBlockLists(model, (blocks) => {
		if (!blocks.some((block) => seams.has(block.id))) return blocks;
		const result: Block[] = [];
		for (const block of blocks) {
			const previous = result.at(-1);
			if (
				block.type !== 'paragraph' ||
				previous?.type !== 'paragraph' ||
				previous.id !== seams.get(block.id)
			) {
				result.push(block);
				continue;
			}
			if (touched.has(previous.id)) touched.add(block.id);
			const runs = [...previous.runs, ...block.runs].filter(
				(run) => run.text || Object.keys(run).some((key) => key !== 'text'),
			);
			result[result.length - 1] = { ...block, runs: runs.length ? runs : [{ text: '' }] };
		}
		return result;
	});
}

/** The runs without the fields of `span`s that `remove` picks; the paragraph itself if none. */
export function withoutFields(
	paragraph: Paragraph,
	remove: (span: FieldResultSpan) => boolean,
): Paragraph {
	const spans = fieldResultSpans(paragraph.runs, { resultless: true }).filter(remove);
	if (!spans.length) return paragraph;
	const dropped = new Set<number>();
	for (const span of spans) for (let at = span.from; at <= span.to; at++) dropped.add(at);
	const runs: TextRun[] = paragraph.runs.filter((_, index) => !dropped.has(index));
	return { ...paragraph, runs: runs.length ? runs : [{ text: '' }] };
}

/** Removes every region marker field. */
export const withoutRegionMarkers = (model: DocumentModel): DocumentModel =>
	mapBlockLists(model, (blocks) => {
		let changed = false;
		const next = blocks.map((block) => {
			if (block.type !== 'paragraph') return block;
			const paragraph = withoutFields(block, (span) => regionMarker(span.instr) !== undefined);
			changed ||= paragraph !== block;
			return paragraph;
		});
		return changed ? next : blocks;
	});
