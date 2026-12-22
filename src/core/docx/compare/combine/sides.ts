// A story of one of the two inputs as the combination aligns it: the content both copies started
// from, unit by unit, with that copy's own tracked insertions held beside the unit they precede.
import type { Block, Paragraph, Revision, Table, TextRun } from '../../model';
import type { CompareContext } from '../context';
import { diffKeys } from '../diff';
import { atomicKey, END_KEY, isAtomicRun, linkKey, MARK_KEY, splitText, tableKey } from '../tokens';
import {
	baseTable,
	insertedTableOf,
	insertionOf,
	isInsertedTable,
	markInsertionOf,
	originOf,
} from './revisions';

export type Item =
	/** `whole` runs and marks belong to a paragraph that is shown inserted whole. */
	| { kind: 'run'; run: TextRun; whole: boolean }
	| { kind: 'mark'; paragraph: Paragraph; whole: boolean }
	| { kind: 'table'; table: Table };

/**
 * Content between two shared units, one entry per UTF-16 unit, object, paragraph mark or table:
 * `inserted` with tracking, or merely `extra` in this copy.
 */
export interface Entry {
	item: Item;
	text: string;
	key: string;
	state: 'inserted' | 'extra' | 'point';
	/** Whose insertion it is, and when it was made (`originOf`). */
	origin?: string | undefined;
}

/** Parallel arrays, one entry per UTF-16 unit, object, paragraph mark or table of the base text. */
export interface Side {
	chars: string[];
	keys: string[];
	items: Item[];
	/** Tracked insertions (and comment points) by the index of the base unit they precede. */
	inserts: Map<number, Entry[]>;
}

/** Prefix of keys that match nothing, for paragraphs shown inserted whole. */
const WHOLE = '\u0004';

const emptySide = (): Side => ({ chars: [], keys: [], items: [], inserts: new Map() });

function insertAt(side: Side, index: number, entry: Entry): void {
	const entries = side.inserts.get(index);
	if (entries) entries.push(entry);
	else side.inserts.set(index, [entry]);
}

/**
 * Splits a story after each paragraph mark of the base text; each base table is its own segment.
 * `revised` tells the revised document's story, whose paragraphs `context.whole` names.
 */
export function segmentsOf(
	blocks: readonly Block[],
	context: CompareContext,
	revised: boolean,
): Side[] {
	const segments: Side[] = [];
	let side = emptySide();
	const flush = () => {
		if (side.items.length || side.inserts.size) segments.push(side);
		side = emptySide();
	};
	const unit = (item: Item, char: string, key: string) => {
		side.items.push(item);
		side.chars.push(char);
		side.keys.push(key);
	};
	const beside = (item: Item, text: string, key: string, insertion?: Revision) =>
		insertAt(side, side.items.length, {
			item,
			text,
			key,
			state: insertion ? 'inserted' : 'point',
			origin: originOf(insertion),
		});
	for (const [index, block] of blocks.entries()) {
		if (block.type === 'table') {
			const item: Item = { kind: 'table', table: block };
			if (isInsertedTable(block)) {
				const { insertion, table } = insertedTableOf(block);
				beside(item, '', tableKey(table, context.granularity), insertion);
				continue;
			}
			if (side.items.length) flush();
			unit(item, '', tableKey(baseTable(block), context.granularity));
			flush();
			continue;
		}
		const whole = revised && context.whole.has(block.id);
		const keyOf = (key: string) => (whole ? `${WHOLE}${block.id}:${side.items.length}` : key);
		for (const run of block.runs) {
			const item: Item = { kind: 'run', run, whole };
			const link = linkKey(run);
			const insertion = insertionOf(run);
			if (!isAtomicRun(run) && !run.text) beside(item, '', atomicKey(run) + link);
			else if (isAtomicRun(run)) {
				const key = atomicKey(run) + link;
				if (insertion) beside(item, run.text, key, insertion);
				else unit(item, run.text, keyOf(key));
			} else
				for (const char of run.text.split(''))
					if (insertion) beside(item, char, char + link, insertion);
					else unit(item, char, keyOf(char + link));
		}
		const mark: Item = { kind: 'mark', paragraph: block, whole };
		if (index === blocks.length - 1) unit(mark, '', END_KEY);
		else if (markInsertionOf(block)) {
			beside(mark, '', MARK_KEY, markInsertionOf(block));
			continue;
		} else unit(mark, '', keyOf(MARK_KEY));
		flush();
	}
	flush();
	return segments;
}

/** Moves what precedes the first unit of `side` to a side without units, to join a gap before it. */
export function takeLead(side: Side): Side {
	const lead = emptySide();
	const entries = side.inserts.get(0);
	if (entries) {
		lead.inserts.set(0, entries);
		side.inserts.delete(0);
	}
	return lead;
}

/** One copy's own content from base unit `from` to `to`, insertions at both ends included. */
export function entriesOf(side: Side, from: number, to: number): Entry[] {
	const entries: Entry[] = [];
	for (let index = from; index <= to; index++) {
		for (const entry of side.inserts.get(index) ?? []) entries.push(entry);
		if (index < to)
			entries.push({
				item: side.items[index]!,
				text: side.chars[index]!,
				key: side.keys[index]!,
				state: 'extra',
			});
	}
	return entries;
}

/** Consecutive segments as one side. */
export function joinSides(sides: readonly Side[]): Side {
	const joined = emptySide();
	for (const side of sides) {
		const offset = joined.items.length;
		for (const [index, entries] of side.inserts)
			for (const entry of entries) insertAt(joined, offset + index, entry);
		// Not spread into push: a segment can hold more units than a call takes arguments.
		for (let index = 0; index < side.items.length; index++) {
			joined.items.push(side.items[index]!);
			joined.chars.push(side.chars[index]!);
			joined.keys.push(side.keys[index]!);
		}
	}
	return joined;
}

interface UnitToken {
	key: string;
	start: number;
	length: number;
}

/** The units grouped as the comparison groups text: words, spaces and punctuation, or characters. */
function unitTokens(side: Side, context: CompareContext): UnitToken[] {
	const tokens: UnitToken[] = [];
	const isText = (index: number) => {
		const item = side.items[index];
		return item?.kind === 'run' && !item.whole && !isAtomicRun(item.run);
	};
	const linkOf = (index: number) => side.keys[index]!.slice(side.chars[index]!.length);
	for (let start = 0; start < side.items.length;) {
		if (!isText(start)) {
			tokens.push({ key: side.keys[start]!, start: start++, length: 1 });
			continue;
		}
		const link = linkOf(start);
		let end = start + 1;
		while (end < side.items.length && isText(end) && linkOf(end) === link) end++;
		for (const part of splitText(side.chars.slice(start, end).join(''), context.granularity)) {
			tokens.push({ key: part + link, start, length: part.length });
			start += part.length;
		}
		start = end;
	}
	return tokens;
}

/** Gives the tables of a changed stretch one key per position, so an edited table still pairs. */
function pairTablesInOrder(a: Side, b: Side): void {
	const tables = (side: Side) =>
		side.items.flatMap((item, index) => (item.kind === 'table' ? [index] : []));
	const [left, right] = [tables(a), tables(b)];
	if (left.length !== right.length) return;
	for (const [order, index] of left.entries()) {
		a.keys[index] = `\u0001table#${order}`;
		b.keys[right[order]!] = `\u0001table#${order}`;
	}
}

/** The units of two sides that are the same content, as increasing index pairs. */
export function matchUnits(a: Side, b: Side, context: CompareContext): [number, number][] {
	pairTablesInOrder(a, b);
	const left = unitTokens(a, context);
	const right = unitTokens(b, context);
	const pairs: [number, number][] = [];
	for (const op of diffKeys(
		left.map((token) => token.key),
		right.map((token) => token.key),
	)) {
		if (op.kind !== 'equal') continue;
		const from = left[op.aIndex]!;
		const to = right[op.bIndex]!;
		for (let offset = 0; offset < from.length; offset++)
			pairs.push([from.start + offset, to.start + offset]);
	}
	return pairs;
}
