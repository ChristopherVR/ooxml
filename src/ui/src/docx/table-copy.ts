// A table copied in the editor (Ctrl+drag, an internal paste): its own ids, the original's structure.
import type { Table } from 'ooxml-core/docx';

/** Every paragraph and table id in a table, nested tables included. */
function tableBlockIds(table: Table, ids = new Set<string>()): Set<string> {
	ids.add(table.id);
	for (const cell of table.rows.flat()) {
		for (const paragraph of cell.paragraphs) ids.add(paragraph.id);
		for (const block of cell.sourceBlocks ?? [])
			if (block.type === 'table') tableBlockIds(block, ids);
			else ids.add(block.id);
	}
	return ids;
}

/**
 * A copy built from the structure of the table it was copied from keeps, where the editor shows
 * no node of its own (the cells a vertical merge covers, nested tables), that table's paragraph
 * and table ids: they get new ones, as the save refuses repeated ids. A cell's `sourceBlocks`
 * name its paragraphs by id, so a paragraph there takes the id its cell's paragraph now has.
 */
export function withOwnIds(copy: Table, source: Table, freshId: (prefix: string) => string): Table {
	const taken = tableBlockIds(source);
	const renamed = new Map<string, string>();
	const pair = (current: Table, original: Table | undefined) =>
		current.rows.forEach((row, r) =>
			row.forEach((cell, c) => {
				const before = original?.rows[r]?.[c];
				cell.paragraphs.forEach((paragraph, index) => {
					const old = before?.paragraphs[index]?.id;
					if (old && old !== paragraph.id && !taken.has(paragraph.id))
						renamed.set(old, paragraph.id);
				});
			}),
		);
	const fresh = <T extends { id: string }>(block: T, prefix: string): T => {
		if (!taken.has(block.id)) return block;
		let id = renamed.get(block.id);
		if (!id) renamed.set(block.id, (id = freshId(prefix)));
		return { ...block, id };
	};
	const table = (current: Table, original: Table | undefined): Table => {
		pair(current, original);
		return {
			...current,
			rows: current.rows.map((row, r) =>
				row.map((cell, c) => {
					const originalNested = (original?.rows[r]?.[c]?.sourceBlocks ?? []).filter(
						(block): block is Table => block.type === 'table',
					);
					let nested = 0;
					return {
						...cell,
						paragraphs: cell.paragraphs.map((paragraph) => fresh(paragraph, 'p')),
						...(cell.sourceBlocks && {
							sourceBlocks: cell.sourceBlocks.map((block) =>
								block.type === 'table'
									? fresh(table(block, originalNested[nested++]), 't')
									: fresh(block, 'p'),
							),
						}),
					};
				}),
			),
		};
	};
	return table(copy, source);
}
