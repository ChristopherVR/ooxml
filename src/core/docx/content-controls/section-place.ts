// Where a paragraph sits among the items of a repeating section, whether the section is around
// blocks of a story, blocks of a table cell or the rows of a table, and how to put other blocks in
// place of an item there. A row item is handed out as a table of its rows, so the callers see one
// kind of unit.
import type { ContentControl } from '../content-control-model';
import type { Block, Paragraph, Table, TableCell } from '../model';
import { chainOf, groupAt, asTable, fromTable, rowChain, type Row } from './chains';
import { cellBlocks } from './controls';

/** A list of blocks or rows (as blocks) around a paragraph, and how to replace it. */
export interface Level {
	kind: 'blocks' | 'rows';
	/** The blocks, or one table per row. */
	units: Block[];
	/** The unit that holds the paragraph. */
	index: number;
	chains: (readonly ContentControl[])[];
	/** The blocks of a table cell that has a table among them. */
	besideTable?: boolean;
	/** The rows, or the blocks of a cell, of a table whose cells and paragraphs cannot be changed. */
	fixedTable?: boolean;
	/** The story with this list replaced by `units`. */
	replace(units: readonly Block[]): Block[];
}

const holds = (block: Block, id: string): boolean =>
	block.type === 'paragraph'
		? block.id === id
		: block.rows.some((row) =>
				row.some((cell) => cellBlocks(cell).some((inner) => holds(inner, id))),
			);

/** A story or cell ends with a paragraph: a table cannot be its last block. */
function endingInParagraph(blocks: readonly Block[], before: readonly Block[]): Block[] {
	const last = blocks.at(-1);
	if (last?.type !== 'table' || before.at(-1)?.type !== 'paragraph') return [...blocks];
	return [...blocks, { type: 'paragraph', id: `${last.id}-end`, runs: [{ text: '' }] }];
}

/** Every list around paragraph `id`, outermost first. */
export function levelsAround(blocks: readonly Block[], id: string): Level[] {
	const index = blocks.findIndex((block) => holds(block, id));
	const block = blocks[index];
	if (!block) return [];
	const levels: Level[] = [
		{
			kind: 'blocks',
			units: [...blocks],
			index,
			chains: blocks.map(chainOf),
			replace: (units) => endingInParagraph(units, blocks),
		},
	];
	if (block.type === 'paragraph') return levels;
	const put = (table: Table): Block[] => blocks.map((item, at) => (at === index ? table : item));
	const rows = fromTable(block);
	const fixedTable = block.structureEditable === false && !block.restructurable;
	const at = block.rows.findIndex((row) =>
		row.some((cell) => cellBlocks(cell).some((inner) => holds(inner, id))),
	);
	const withRows = (next: readonly Row[]): Table => {
		const table = asTable(next);
		const { rowProperties: _properties, ...rest } = block;
		const kept = block.rowProperties || next.some((row) => row.props);
		return {
			...rest,
			rows: table.rows,
			...(kept && { rowProperties: table.rowProperties! }),
		};
	};
	levels.push({
		kind: 'rows',
		units: rows.map((row) => asTable([row])),
		index: at,
		chains: rows.map(rowChain),
		fixedTable,
		replace: (units) => put(withRows(units.flatMap((unit) => fromTable(unit as Table)))),
	});
	const row = rows[at]!;
	const column = row.cells.findIndex((cell) => cellBlocks(cell).some((inner) => holds(inner, id)));
	const cell = row.cells[column]!;
	for (const [inner, level] of levelsAround(cellBlocks(cell), id).entries())
		levels.push({
			...level,
			...(inner === 0 && {
				besideTable: level.units.some((unit) => unit.type === 'table'),
				fixedTable,
			}),
			replace: (units) => {
				const next = level.replace(units);
				const changed: TableCell = {
					...cell,
					paragraphs: next.filter((item): item is Paragraph => item.type === 'paragraph'),
					...(cell.sourceBlocks && { sourceBlocks: next }),
				};
				return put(
					withRows(
						rows.map((other, r) =>
							r === at
								? { ...other, cells: other.cells.map((c, i) => (i === column ? changed : c)) }
								: other,
						),
					),
				);
			},
		});
	return levels;
}

/** The item of a repeating section around a paragraph. */
export interface ItemPlace {
	level: Level;
	/** The controls around the section, outermost first, then the section and the item. */
	around: readonly ContentControl[];
	section: ContentControl;
	item: ContentControl;
	/** How many controls are around the item's content: the section's parents, it and the item. */
	depth: number;
	/** The units of the item, `from` to `to` (exclusive) in the level. */
	from: number;
	to: number;
	/** The ids of the section's items, in order. */
	items: string[];
}

/** The innermost repeating section item around paragraph `id`. */
export function itemAround(blocks: readonly Block[], id: string): ItemPlace | undefined {
	let outer: ContentControl[] = [];
	let found: ItemPlace | undefined;
	for (const level of levelsAround(blocks, id)) {
		const chain = level.chains[level.index]!;
		let at = chain.length - 1;
		while (
			at > 0 &&
			(chain[at]!.kind !== 'repeatingSectionItem' || chain[at - 1]!.kind !== 'repeatingSection')
		)
			at--;
		if (at > 0) {
			const section = chain[at - 1]!;
			const item = chain[at]!;
			const within = (index: number, depth: number, control: ContentControl) =>
				level.chains[index]?.[depth]?.id === control.id;
			let from = level.index;
			let to = level.index + 1;
			while (within(from - 1, at, item)) from--;
			while (within(to, at, item)) to++;
			let first = from;
			let last = to;
			while (within(first - 1, at - 1, section)) first--;
			while (within(last, at - 1, section)) last++;
			const groups = groupAt(level.chains.slice(first, last), at, (controls) => controls);
			found = {
				level,
				around: [...outer, ...chain.slice(0, at - 1)],
				section,
				item,
				depth: at + 1,
				from,
				to,
				items: groups.flatMap(({ control }) =>
					control?.kind === 'repeatingSectionItem' ? [control.id] : [],
				),
			};
		}
		outer = [...outer, ...chain];
		// A cell's control is around the lists in the cell.
		if (level.kind === 'rows') {
			const [row] = (level.units[level.index] as Table).rows;
			const cell = row?.find((item) => cellBlocks(item).some((inner) => holds(inner, id)));
			if (cell?.contentControl) outer.push(cell.contentControl);
		}
	}
	return found;
}
