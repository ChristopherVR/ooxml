// @vitest-environment jsdom
import { expect, it } from 'vitest';
import { room, settle, agree } from './__fixtures__/collaboration-crossings';
import {
	setUpTableEditors,
	run,
	press,
	deleteRange,
	type,
	rowsOf,
} from './__fixtures__/collaboration-tables';

setUpTableEditors();

for (const command of ['deleteRow', 'deleteColumn'] as const) {
	it.each([false, true])(
		`restores overlapping ${command} ranges once (reverse %s)`,
		async (reverse) => {
			const rows = command === 'deleteRow';
			const pair = room(reverse, !rows);
			const { column: a, row: b } = pair;
			const c = pair.reader();
			if (rows) {
				run(c, 'b1', 'rowAfter');
				type(c, '', 'middle');
				await settle(a, b, c);
			}
			const original = rowsOf(a);
			const target = rows ? 'middle' : 'b1';
			pair.partition();
			deleteRange(a, 'a1', rows ? target : 'c1', command);
			deleteRange(b, target, rows ? 'a2' : 'd1', command);
			pair.unblock();
			await settle(a, b, c);
			expect(rowsOf(c)).toEqual([]);
			const first = reverse ? b : a;
			const second = reverse ? a : b;
			press(first, 'Mod-z');
			await settle(a, b, c);
			const partial = rows
				? reverse
					? ['middle|-', 'a2|b2']
					: ['a1|b1', 'middle|-']
				: reverse
					? ['b1|c1|d1', 'b2|c2|d2']
					: ['a1|b1|c1', 'a2|b2|c2'];
			expect(rowsOf(c)).toEqual(partial);
			press(second, 'Mod-z');
			await agree(original, a, b, c, pair.reader());
			press(second, 'Mod-y');
			await settle(a, b, c);
			expect(rowsOf(c)).toEqual(partial);
			press(first, 'Mod-y');
			await settle(a, b, c);
			expect(rowsOf(c)).toEqual([]);
			pair.partition();
			press(a, 'Mod-z');
			press(b, 'Mod-z');
			pair.unblock();
			await agree(original, a, b, c);
			type(c, target, 'Changed ');
			await agree(
				original.map((row) => row.replace(target, 'Changed ' + target)),
				a,
				b,
				c,
			);
			run(c, 'Changed ' + target, command);
			await agree(rows ? ['a1|b1', 'a2|b2'] : ['a1|c1|d1', 'a2|c2|d2'], a, b, c);
		},
	);
}

it('keeps both versions when co-authors edit their separate restorations offline', async () => {
	const pair = room();
	const { column: a, row: b } = pair;
	pair.partition();
	for (const editor of [a, b]) run(editor, 'a1', 'deleteRow');
	pair.unblock();
	await settle(a, b);
	pair.partition();
	for (const editor of [a, b]) press(editor, 'Mod-z');
	type(a, 'a1', 'First ');
	type(b, 'a1', 'Second ');
	pair.unblock();
	await agree(['First a1|b1', 'Second a1|b1', 'a2|b2'], a, b, pair.reader());
});
