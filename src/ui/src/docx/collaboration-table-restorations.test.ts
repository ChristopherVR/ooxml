// @vitest-environment jsdom
import { expect, it } from 'vitest';
import { agree, room, settle } from './__fixtures__/collaboration-crossings';
import {
	run,
	press,
	rowsOf,
	type,
	deleteRange,
	setUpTableEditors,
} from './__fixtures__/collaboration-tables';

setUpTableEditors();

for (const [command, insert, expected] of [
	['deleteRow', 'rowBefore', ['new|-', 'a1|b1', 'a2|b2']],
	['deleteRow', 'rowAfter', ['a1|b1', 'new|-', 'a2|b2']],
	['deleteColumn', 'columnBefore', ['new|a1|b1', '-|a2|b2']],
	['deleteColumn', 'columnAfter', ['a1|new|b1', 'a2|-|b2']],
] as const) {
	it.each([false, true])(
		`keeps ${insert} in place after both authors undo ${command} (reverse %s)`,
		async (reverse) => {
			const pair = room(reverse);
			const { column: a, row: b } = pair;
			pair.partition();
			for (const editor of [a, b]) run(editor, 'a1', command);
			pair.unblock();
			await settle(a, b);
			pair.partition();
			for (const editor of [a, b]) press(editor, 'Mod-z');
			// Let each editor restore its grid before the next command.
			await Promise.resolve();
			run(a, 'a1', insert);
			type(a, '', 'new');
			pair.unblock();
			const reader = pair.reader();
			await agree([...expected], a, b, reader);
			type(reader, 'a1', 'edit ');
			await agree(
				expected.map((row) => row.replace('a1', 'edit a1')),
				a,
				b,
				reader,
			);
			run(reader, 'edit a1', command);
			await agree(command === 'deleteRow' ? ['new|-', 'a2|b2'] : ['new|b1', '-|b2'], a, b, reader);
		},
	);
}

it.each([false, true])(
	'keeps divergent restorations as aligned columns (reverse %s)',
	async (reverse) => {
		const pair = room(reverse, true);
		const { column: a, row: b } = pair;
		pair.partition();
		deleteRange(a, 'a1', 'c1', 'deleteColumn');
		deleteRange(b, 'b1', 'd1', 'deleteColumn');
		pair.unblock();
		await settle(a, b);
		pair.partition();
		press(a, 'Mod-z');
		press(b, 'Mod-z');
		type(a, 'b1', 'one');
		type(b, 'b1', 'two');
		pair.unblock();
		await settle(a, b);
		const versions = reverse ? 'twob1|oneb1' : 'oneb1|twob1';
		const expected = [`a1|${versions}|c1|d1`, 'a2|b2|b2|c2|d2'];
		const reader = pair.reader();
		await agree(expected, a, b, reader);
		type(reader, 'c2', 'edit ');
		await agree([expected[0]!, 'a2|b2|b2|edit c2|d2'], a, b, reader);
	},
);

it.each([false, true])(
	'settles a new column in overlapping restored rows (reverse %s)',
	async (reverse) => {
		const pair = room(reverse);
		const { column: a, row: b } = pair;
		const c = pair.reader();
		run(c, 'a1', 'rowAfter');
		type(c, '', 'middle');
		await settle(a, b, c);
		pair.partition();
		deleteRange(a, 'a1', 'middle', 'deleteRow');
		deleteRange(b, 'middle', 'a2', 'deleteRow');
		pair.unblock();
		await settle(a, b, c);
		pair.partition();
		press(a, 'Mod-z');
		press(b, 'Mod-z');
		run(a, 'a1', 'columnAfter');
		type(a, '', 'new');
		// If the two editors start adding blanks in response to each other,
		// stop delivery before the microtask loop starves the test timeout.
		let updates = 0;
		const guard = () => {
			if (++updates > 20) pair.partition();
		};
		pair.left.doc.on('update', guard);
		pair.unblock();
		await settle(a, b, c);
		pair.left.doc.off('update', guard);
		expect(updates).toBeLessThanOrEqual(20);
		expect(rowsOf(a)).toEqual(['a1|new|b1', 'middle|-|-', 'a2|-|b2']);
		await agree(['a1|new|b1', 'middle|-|-', 'a2|-|b2'], a, b, c, pair.reader());
	},
);
