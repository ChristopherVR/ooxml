// Filling an already filled document again: its structure comes back from the template it was
// filled from. In each story, every block that holds a content control is the template's (so an
// optional block a previous fill removed is back where it was, and repeated copies go, to be made
// again from the new items), and every block without one is the document's: the text the user
// typed outside the controls stays, between the controlled blocks it followed. A table that lost
// every control (its repeated rows filled with no item) is still the template's: it has the rows
// of the template's table that hold no control and nothing else. The template's blocks get ids of
// their own and are written from the model.
import { documentParagraphs, mapStoryBlocks } from '../cell-blocks';
import type { ContentControl } from '../content-control-model';
import { mapBlockLists } from '../mail-merge/stories';
import type { Block, DocumentModel, Paragraph, Table, TableCell, TextRun } from '../model';
import { chainOf, groupAt, inlineChain } from './chains';
import { blocksText, cellBlocks, forEachControl } from './controls';
import { keptFormatting, type KeptFormatting } from './fill-value';

interface Node {
	blocks: Block[];
	/** The id of the control that holds it, or of the first control inside it. */
	key?: string;
}

function nodesOf(blocks: readonly Block[]): Node[] {
	return groupAt(blocks, 0, chainOf).flatMap((group): Node[] => {
		if (group.control) return [{ blocks: group.items, key: group.control.id }];
		return group.items.map((block) => {
			let key: string | undefined;
			forEachControl([block], (control) => (key ??= control.id));
			return key === undefined ? { blocks: [block] } : { blocks: [block], key };
		});
	});
}

const rowText = (row: readonly TableCell[]) =>
	row.map((cell) => blocksText(cellBlocks(cell))).join('\t');

function rowHasControl(table: Table, index: number): boolean {
	if (chainOf(table.rowProperties?.[index]).length) return true;
	let found = false;
	for (const cell of table.rows[index] ?? []) {
		if (cell.contentControl) return true;
		forEachControl(cellBlocks(cell), () => (found = true));
	}
	return found;
}

/**
 * Whether `own`, a table with no control, is what a fill left of the template's table `theirs`:
 * the same grid, and exactly the rows of `theirs` that hold no control.
 */
function isLeftOf(own: Node, theirs: Node): boolean {
	const [table, source] = [own.blocks[0], theirs.blocks[0]];
	if (own.key !== undefined || own.blocks.length !== 1 || theirs.blocks.length !== 1) return false;
	if (table?.type !== 'table' || source?.type !== 'table') return false;
	if ((table.grid?.length ?? 0) !== (source.grid?.length ?? 0)) return false;
	const kept = source.rows.filter((_, index) => !rowHasControl(source, index)).map(rowText);
	const rows = table.rows.map(rowText);
	return rows.length === kept.length && rows.every((text, index) => text === kept[index]);
}

/** The story lists of a model (not cells or text boxes), in the order they are mapped. */
function storyLists(model: DocumentModel): Block[][] {
	const lists: Block[][] = [];
	mapBlockLists(model, (blocks, list) => {
		if (!list.cell && list.story !== 'textBox') lists.push(blocks);
		return blocks;
	});
	return lists;
}

function merge(
	document: readonly Block[],
	template: readonly Block[],
	rekey: (id: string) => string,
): Block[] {
	const own = nodesOf(document);
	const theirs = nodesOf(template);
	const output: Block[] = [];
	let cursor = 0;
	const keep = (until: number) => {
		for (; cursor < until; cursor++) {
			const node = own[cursor]!;
			if (node.key === undefined) output.push(...node.blocks);
		}
	};
	const copy = (node: Node) =>
		mapStoryBlocks(node.blocks, (paragraph) => ({ ...paragraph, id: rekey(paragraph.id) }), rekey);
	// A block the document lost (an optional block removed) comes back before the next block both
	// have, after the text typed before that one; at the end, before the trailing text.
	let pending: Node[] = [];
	for (const node of theirs) {
		if (node.key === undefined) continue;
		let at = own.findIndex((item, index) => index >= cursor && item.key === node.key);
		// A table the last fill emptied of controls stands in for the template's, before the next
		// controlled block.
		for (let index = cursor; at < 0 && index < own.length; index++) {
			const item = own[index]!;
			if (item.key !== undefined) break;
			if (isLeftOf(item, node)) at = index;
		}
		if (at < 0) {
			pending.push(node);
			continue;
		}
		keep(at);
		cursor = at + 1;
		output.push(...pending.flatMap(copy), ...copy(node));
		pending = [];
	}
	output.push(...pending.flatMap(copy));
	keep(own.length);
	return output.length ? output : [...document];
}

/** `document` with the structure of `template` (see above). */
export function reconcile(document: DocumentModel, template: DocumentModel): DocumentModel {
	const lists = storyLists(template);
	const ids: string[] = [];
	mapBlockLists(document, (blocks) => {
		for (const block of blocks) ids.push(block.id);
		return blocks;
	});
	let suffix = '-tpl';
	while (ids.some((id) => id.includes(suffix))) suffix += 'l';
	const rekey = (id: string) => `${id}${suffix}`;
	let index = 0;
	const reconciled = mapBlockLists(document, (blocks, list) => {
		if (list.cell || list.story === 'textBox') return blocks;
		const theirs = lists[index++];
		return theirs ? merge(blocks, theirs, rekey) : blocks;
	});
	// The document's lists include the template's (and the ones earlier HTML values added).
	const numbering = document.numberingCatalog ?? template.numberingCatalog;
	return numbering ? { ...reconciled, numberingCatalog: numbering } : reconciled;
}

/**
 * By id, for each control of `ids` that `document` holds, what its value there gives the value it
 * is filled with again (`keptFormatting`). None for a control showing its placeholder or without
 * text: it takes the template's formatting.
 */
export function valueFormatting(
	document: DocumentModel,
	ids: ReadonlySet<string>,
): Map<string, KeptFormatting> {
	const content = new Map<string, { control: ContentControl; paragraphs: Paragraph[] }>();
	const add = (control: ContentControl, paragraphs: readonly Paragraph[]) => {
		if (!ids.has(control.id)) return;
		const entry = content.get(control.id) ?? { control, paragraphs: [] };
		entry.paragraphs.push(...paragraphs);
		content.set(control.id, entry);
	};
	mapBlockLists(document, (blocks) => {
		for (const block of blocks) {
			for (const control of chainOf(block)) add(control, documentParagraphs([block]));
			if (block.type === 'paragraph') {
				const addRuns = (runs: readonly TextRun[], depth: number) => {
					for (const { control, items } of groupAt(runs, depth, inlineChain)) {
						if (!control) continue;
						add(control, [{ ...block, runs: items }]);
						addRuns(items, depth + 1);
					}
				};
				addRuns(block.runs, 0);
			} else
				for (const cell of block.rows.flat())
					if (cell.contentControl) add(cell.contentControl, cell.paragraphs);
		}
		return blocks;
	});
	const kept = new Map<string, KeptFormatting>();
	for (const [id, { control, paragraphs }] of content) {
		const formatting = control.showingPlaceholder ? undefined : keptFormatting(paragraphs);
		if (formatting) kept.set(id, formatting);
	}
	return kept;
}
