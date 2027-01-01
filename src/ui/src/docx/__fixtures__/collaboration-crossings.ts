import { expect } from 'vitest';
import { createMemoryHub } from 'ooxml-core/collab';
import { loadDocx } from 'ooxml-core/docx';
import { mount, enterRoom, run, type, rowsOf, tableOf } from './collaboration-tables';
type Editor = ReturnType<typeof mount>;
async function settle(...editors: Editor[]) {
	for (let i = 0; i < 3; i++) {
		for (const editor of editors) editor.resyncCollaboration();
		await new Promise((resolve) => setTimeout(resolve, 0));
	}
}
const complete = ['a1|COL|b1', 'ROW|-|-', 'a2|-|b2'];
async function agree(expected: string[], ...editors: Editor[]) {
	const width = expected[0]!.split('|').length;
	await settle(...editors);
	for (const editor of editors) {
		expect(rowsOf(editor)).toEqual(expected);
		expect(tableOf(editor)!.toJSON()).toEqual(tableOf(editors[0]!)!.toJSON());
		expect(JSON.parse(tableOf(editor)!.attrs.grid)).toHaveLength(width);
		const { model } = await loadDocx(await editor.saveBytes());
		const table = model.blocks.find((block) => block.type === 'table')!;
		// A concurrent deletion can leave an occupied cell outside the surviving grid.
		expect(table.grid).toHaveLength(Math.max(...expected.map((row) => row.split('|').length)));
		expect(
			table.rows.map((row) =>
				row
					.map(
						(cell) =>
							cell.paragraphs.map((p) => p.runs.map((r) => r.text).join('')).join(' ') || '-',
					)
					.join('|'),
			),
		).toEqual(expected);
	}
}

// When the row arrives, its author has not received the column change yet.
function room(reverse = false, wide = false) {
	let blocked = false,
		partitioned = false;
	const hub = createMemoryHub({
		filter: (_data, from) => !partitioned && (!blocked || from !== 0),
	});
	const [a, b] = reverse ? ([6_000_002, 6_000_001] as const) : ([6_000_001, 6_000_002] as const);
	const left = enterRoom(hub, a),
		right = enterRoom(hub, b);
	const column = mount(false, wide),
		row = mount(false, wide);
	column.startYjsCollaboration(left, { documentId: 'source', initializeIfEmpty: true });
	row.startYjsCollaboration(right, { documentId: 'source' });
	let client = 6_000_002;
	return {
		column,
		row,
		left,
		right,
		cross(remove = false, occupied = false, adjacent = false) {
			blocked = true;
			run(column, remove && !occupied ? 'b1' : 'a1', remove ? 'deleteColumn' : 'columnAfter');
			type(column, remove ? (occupied ? 'b1' : 'a1') : '', 'COL');
			if (adjacent) run(column, 'a1', 'columnAfter');
			run(row, 'b1', 'rowAfter');
			type(row, '', occupied ? 'occupied' : 'ROW');
			if (wide) expect(rowsOf(row)).toEqual(['a1|b1|c1|d1', 'ROW|-|-|-', 'a2|b2|c2|d2']);
			else expect(rowsOf(row)).toEqual(['a1|b1', occupied ? 'occupied|-' : 'ROW|-', 'a2|b2']);
		},
		partition() {
			partitioned = true;
		},
		unblock() {
			blocked = false;
			partitioned = false;
		},
		reader() {
			const session = enterRoom(hub, ++client, b);
			const reader = mount(false, wide);
			reader.startYjsCollaboration(session, { documentId: 'source' });
			return reader;
		},
	};
}

export { room, agree, complete, settle, type Editor };
