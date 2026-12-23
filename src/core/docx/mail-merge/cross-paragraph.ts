// A field can span several blocks. Join them into one run sequence with a private-use character
// for each paragraph boundary or table, evaluate the instruction, then restore the selected
// blocks. Each split paragraph takes its formatting from the paragraph mark that ends it.
import { cellSourceBlocks, documentParagraphs } from '../cell-blocks';
import type { Block, Paragraph, Table, TableCell, TextRun } from '../model';
import { CELL_START, closeInFirstCell } from './closing-cell';

const MARK = 0xe100;
/** At most this many blocks are joined; a longer field keeps its source result. */
const MAX_JOINED_BLOCKS = 256;
const MARKS = /[-]/u;
const SPLIT = /([-])/u;

function openAfter(runs: readonly TextRun[], open: number): number {
	for (const run of runs) {
		if (run.fieldChar === 'begin') open++;
		else if (run.fieldChar === 'end' && open > 0) open--;
	}
	return open;
}

function blockOpenAfter(block: Block, open: number): number {
	if (block.type === 'paragraph') return openAfter(block.runs, open);
	for (const row of block.rows)
		for (const cell of row)
			for (const item of cellSourceBlocks(cell)) open = blockOpenAfter(item, open);
	return open;
}

/** Whether `text` holds a block boundary or a table of a joined paragraph. */
export const holdsBlockMark = (text: string) => MARKS.test(text);

const usesMarks = (paragraph: Paragraph) =>
	paragraph.runs.some((run) => MARKS.test(run.text) || MARKS.test(run.fieldCode ?? ''));

/** Tables are opaque to the enclosing field. Their own fields must stay inside the table. */
function tableHasBalancedFields(table: Table): boolean {
	let depth = 0;
	for (const paragraph of documentParagraphs([table])) {
		for (const run of paragraph.runs) {
			if (run.fieldChar === 'begin') depth++;
			if (run.fieldChar === 'end' && --depth < 0) return false;
		}
	}
	return depth === 0;
}

type BlockGroup = readonly [Paragraph, ...Block[]];
type MapParagraph = (value: Paragraph, tableMarks?: ReadonlySet<string>) => Paragraph;
const blockMark = (index: number) => String.fromCharCode(MARK + index);

/** One paragraph holding the runs of `group`, with a mark at each block boundary or table. */
export function joinBlocks(group: BlockGroup): Paragraph {
	const runs: TextRun[] = [];
	// Whether each open field is still in its code (no `separate` yet).
	const fields: boolean[] = [];
	group.forEach((block, index) => {
		if (block.type === 'paragraph') {
			for (const run of block.runs) {
				runs.push(run);
				if (run.fieldChar === 'begin') fields.push(true);
				else if (run.fieldChar === 'separate' && fields.length) fields[fields.length - 1] = false;
				else if (run.fieldChar === 'end') fields.pop();
			}
		}
		if (index === group.length - 1) return;
		const mark = blockMark(index);
		runs.push(fields.at(-1) ? { text: '', fieldCode: mark } : { text: mark });
	});
	return { ...group[0], runs };
}

/** Splits at the remaining marks and projects only the tables written to the result. */
export function splitBlocks(
	joined: Paragraph,
	group: BlockGroup,
	used = new Set<string>(),
	table: (value: Table) => Table = (value) => value,
): Block[] {
	const output: Block[] = [];
	let runs: TextRun[] = [];
	const close = (source: Paragraph) => {
		let id = source.id;
		for (let copy = 1; used.has(id); copy++) id = `${source.id}-merge-${copy}`;
		used.add(id);
		output.push({ ...source, id, runs: runs.length ? runs : [{ text: '' }] });
		runs = [];
	};
	const restore = (mark: string, inCode: boolean) => {
		if (mark.length !== 1 || !MARKS.test(mark)) return false;
		const owner = mark.charCodeAt(0) - MARK;
		const source = group[owner];
		if (!source || owner === group.length - 1) return false;
		if (source.type === 'paragraph') close(source);
		else {
			if (runs.length) {
				for (let index = owner - 1; index >= 0; index--) {
					const preceding = group[index];
					if (preceding?.type !== 'paragraph') continue;
					close(preceding);
					break;
				}
			}
			output.push(inCode ? source : table(source));
		}
		return true;
	};
	for (const run of joined.runs) {
		const code = run.fieldCode;
		if (code !== undefined && !run.text && restore(code, true)) continue;
		if (!MARKS.test(run.text)) {
			runs.push(run);
			continue;
		}
		for (const part of run.text.split(SPLIT)) {
			if (part && !restore(part, false)) runs.push({ ...run, text: part });
		}
	}
	const last = group.at(-1);
	close(last?.type === 'paragraph' ? last : group[0]);
	return output;
}

/**
 * A table of the IF branch that was selected, with the text typed into the IF's code (instruction
 * runs outside the table's own fields) made visible text, as Word shows the field's result.
 */
function codeAsText(table: Table, depth = { open: 0 }): Table {
	const rows = table.rows.map((row) =>
		row.map((cell): TableCell => {
			const blocks = cellSourceBlocks(cell).map((block): Block => {
				if (block.type === 'table') return codeAsText(block, depth);
				const runs = block.runs.map((run): TextRun => {
					if (run.fieldChar === 'begin') depth.open++;
					else if (run.fieldChar === 'end' && depth.open > 0) depth.open--;
					else if (run.fieldCode !== undefined && !depth.open) {
						const { fieldCode, ...rest } = run;
						return { ...rest, text: fieldCode };
					}
					return run;
				});
				return { ...block, runs };
			});
			return {
				...cell,
				paragraphs: blocks.filter((item) => item.type === 'paragraph'),
				...(cell.sourceBlocks && { sourceBlocks: blocks }),
			};
		}),
	);
	return { ...table, rows };
}

function mapTable(table: Table, paragraph: MapParagraph, inspect = false): Table {
	let changed = false;
	const rows = table.rows.map((row) =>
		row.map((cell): TableCell => {
			const original = cellSourceBlocks(cell);
			const source = mapMergeStory(original, paragraph, inspect);
			if (source === original) return cell;
			changed = true;
			return {
				...cell,
				paragraphs: source.filter((item) => item.type === 'paragraph'),
				...(cell.sourceBlocks && { sourceBlocks: source }),
			};
		}),
	);
	return changed ? { ...table, rows } : table;
}

/**
 * Maps a story's paragraphs in order, passing the blocks a complex field spans to `paragraph`
 * as one joined paragraph. Unclosed fields and fields beyond the join limit reach the mapper
 * one paragraph at a time.
 */
export function mapMergeStory(
	blocks: readonly Block[],
	paragraph: MapParagraph,
	inspect = false,
): Block[] {
	const output: Block[] = [];
	let changed = false;
	let open = 0;
	const used = new Set<string>();
	for (let index = 0; index < blocks.length; index++) {
		const block = blocks[index]!;
		if (block.type === 'table') {
			const next = mapTable(block, paragraph, inspect);
			output.push(next);
			changed ||= next !== block;
			open = blockOpenAfter(block, open);
			continue;
		}
		let end = index;
		let depth = open === 0 ? openAfter(block.runs, 0) : 0;
		let tableMarks: Set<string> | undefined;
		if (depth) {
			while (depth > 0 && end + 1 < blocks.length && end - index + 1 < MAX_JOINED_BLOCKS) {
				const next = blocks[end + 1]!;
				if (next.type === 'table') {
					if (!tableHasBalancedFields(next)) break;
					(tableMarks ??= new Set()).add(blockMark(end + 1 - index));
				} else depth = openAfter(next.runs, depth);
				end++;
			}
		}
		let group: BlockGroup = [block, ...blocks.slice(index + 1, end + 1)];
		// The field can still end at the start of the table that stopped the join.
		const following = depth > 0 ? blocks[end + 1] : undefined;
		const closed = following?.type === 'table' ? closeInFirstCell(group, following) : undefined;
		if (closed) {
			group = closed.group;
			depth = 0;
		}
		if (
			(end > index || closed) &&
			depth === 0 &&
			!group.some((item) => item.type === 'paragraph' && usesMarks(item))
		) {
			const joined = joinBlocks(group);
			const projected = paragraph(joined, tableMarks);
			// Inventory must see both branches, even tables the enclosing field hides.
			if (inspect && tableMarks)
				for (const item of group) if (item.type === 'table') mapTable(item, paragraph, true);
			// The field that ends in the cell kept its saved result: the cell keeps its part of it.
			const cell = closed ? projected.runs.indexOf(CELL_START) : -1;
			if (projected === joined) output.push(...blocks.slice(index, end + 1));
			else {
				const above = cell < 0 ? projected : { ...projected, runs: projected.runs.slice(0, cell) };
				output.push(
					...splitBlocks(above, group, used, (value) => mapTable(codeAsText(value), paragraph)),
				);
				changed = true;
			}
			if (closed) {
				const rest = mapTable(closed.table, paragraph, inspect);
				const next = cell < 0 ? rest : closed.reopen(rest, projected.runs.slice(cell + 1));
				output.push(next);
				changed ||= next !== following;
				open = blockOpenAfter(closed.table, 0);
				end++;
			}
			index = end;
			continue;
		}
		const next = paragraph(block);
		changed ||= next !== block;
		output.push(next);
		used.add(next.id);
		open = openAfter(block.runs, open);
	}
	return changed ? output : (blocks as Block[]);
}

/** A field code with the paragraph marks outside its quoted text read as spaces. */
export function markSpaces(instruction: string): string {
	if (!MARKS.test(instruction)) return instruction;
	let quoted = false;
	let output = '';
	for (let at = 0; at < instruction.length; at++) {
		const char = instruction[at]!;
		if (char === '\\' && at + 1 < instruction.length) {
			output += char + instruction[++at];
			continue;
		}
		if (char === '"') quoted = !quoted;
		output += !quoted && MARKS.test(char) ? ' ' : char;
	}
	return output;
}
