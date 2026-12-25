// Undo and redo of an editor that shows what others store meanwhile: the history, the comparison of
// versions and the replay of a step together, as the viewer uses them.
import { describe, expect, it } from 'vitest';
import { createVsdx, parseVsdx, type VisioEdit } from '../index';
import { compareDrawings } from './compare-drawings';
import { mergeDrawingSnapshots } from './index';
import { follow, joinLinks, shapeRef } from './drawing-link';
import { Editor, edit } from './test-support/live-editor';
import { facts, generator, randomEdit } from './test-support/random-edits';
import { faultsIn } from './test-support/sound';

const box = (shapeId: string, x: number, name = ''): VisioEdit => ({
	type: 'create-rectangle',
	pageId: '0',
	shapeId,
	x,
	y: 2,
	width: 1,
	height: 1,
	...(name ? { text: name } : {}),
});
/** A connector between the shapes 1 and 2. */
const line: VisioEdit = {
	type: 'create-line',
	pageId: '0',
	shapeId: '3',
	beginX: 1,
	beginY: 2,
	endX: 3,
	endY: 2,
	connect: { begin: '1', end: '2' },
};
const move = (shapeId: string, x: number): VisioEdit => ({
	type: 'move-shape',
	pageId: '0',
	shapeId,
	x,
	y: 4,
});
const placesIn = async (editor: Editor) => {
	const { pages } = await facts(editor.history.current.bytes);
	return [...pages.values()][0]!.shapes.map(({ id, pieces }) => [
		id,
		pieces.find(({ path }) => path === 'c/PinX')?.text.match(/V=["']([^"']*)/)?.[1],
	]);
};

describe('undo after others changed the drawing', () => {
	it('takes back the own change alone and makes it again', async () => {
		const start = await edit(await createVsdx(), box('1', 1), box('2', 3));
		const editor = new Editor(start);
		await editor.edit(move('1', 6));
		await editor.receive(await edit(start, move('2', 8)));
		expect(await placesIn(editor)).toEqual([
			['1', '6'],
			['2', '8'],
		]);
		await editor.step('undo');
		expect(await placesIn(editor)).toEqual([
			['1', '1'],
			['2', '8'],
		]);
		expect(editor.history.state).toMatchObject({ canUndo: false, canRedo: true, dirty: true });
		await editor.step('redo');
		expect(await placesIn(editor)).toEqual([
			['1', '6'],
			['2', '8'],
		]);
	});

	it('lays an own connector to the shape that others moved, and undo keeps their move', async () => {
		const start = await edit(await createVsdx(), box('1', 1), box('2', 3));
		const editor = new Editor(start);
		await editor.edit(line);
		const connector = async (bytes: Uint8Array) => {
			const { shapes } = (await parseVsdx(bytes)).pages[0]!;
			const { lineEnds, transform } = shapes.find(({ id }) => id === '3')!;
			return { lineEnds, transform };
		};
		// As if the shape was moved here.
		const expected = await connector(await edit(editor.history.current.bytes, move('2', 8)));
		expect(await connector(editor.history.current.bytes)).not.toEqual(expected);
		await editor.receive(await edit(start, move('2', 8)));
		expect(await connector(editor.history.current.bytes)).toEqual(expected);
		await editor.step('undo');
		expect(await placesIn(editor)).toEqual([
			['1', '1'],
			['2', '8'],
		]);
		await editor.step('redo');
		expect(await connector(editor.history.current.bytes)).toEqual(expected);
	});

	it('removes an own connector although others moved its shape, but not one they changed', async () => {
		const start = await edit(await createVsdx(), box('1', 1), box('2', 3), line);
		for (const [theirs, isKept] of [
			[[move('2', 8)], false],
			[
				[
					move('2', 8),
					{
						type: 'set-shape-alt-text',
						pageId: '0',
						shapeId: '3',
						title: 'Theirs',
						description: '',
					},
				],
				true,
			],
		] as const) {
			const merged = await mergeDrawingSnapshots(
				start,
				await edit(start, { type: 'delete-shape', pageId: '0', shapeId: '3' }),
				await edit(start, ...theirs),
			);
			expect(merged.status).toBe(isKept ? 'unresolved' : 'merged');
			if (merged.status !== 'merged') continue;
			const { shapes } = (await parseVsdx(merged.bytes)).pages[0]!;
			expect(shapes.map(({ id }) => id)).toEqual(['1', '2']);
		}
	});

	it('finds the own shape when both added one under the same number', async () => {
		const start = await edit(await createVsdx(), box('1', 1));
		const editor = new Editor(start);
		await editor.edit(box('2', 3));
		await editor.edit(move('2', 5));
		await editor.receive(await edit(start, box('2', 8)));
		// The stored shape keeps its number.
		expect(await placesIn(editor)).toEqual([
			['1', '1'],
			['3', '5'],
			['2', '8'],
		]);
		expect(follow(editor.link, shapeRef('0', '2'))).toBe(shapeRef('0', '3'));
		await editor.step('undo');
		expect(await placesIn(editor)).toEqual([
			['1', '1'],
			['3', '3'],
			['2', '8'],
		]);
		await editor.step('undo');
		expect(await placesIn(editor)).toEqual([
			['1', '1'],
			['2', '8'],
		]);
		await editor.step('redo');
		await editor.step('redo');
		expect(await placesIn(editor)).toEqual([
			['1', '1'],
			['3', '5'],
			['2', '8'],
		]);
	});

	it('knows its shape after a save that was combined but not shown', async () => {
		const start = await edit(await createVsdx(), box('1', 1));
		const editor = new Editor(start);
		await editor.edit(box('2', 3));
		const combined = await editor.combine(await edit(start, box('2', 8)));
		// The user went on meanwhile, so the editor still shows what it sent.
		editor.stored = editor.history.current.bytes;
		await editor.edit(move('2', 5));
		await editor.receive(await edit(combined, box('4', 10)));
		expect(await placesIn(editor)).toEqual([
			['1', '1'],
			['3', '5'],
			['2', '8'],
			['4', '10'],
		]);
		await editor.step('undo');
		await editor.step('undo');
		expect((await placesIn(editor)).map(([, x]) => x)).toEqual(['1', '8', '10']);
	});

	it('leaves a shape alone that somebody else changed after it was added', async () => {
		const start = await edit(await createVsdx(), box('1', 1));
		const editor = new Editor(start);
		await editor.edit(box('2', 3));
		editor.stored = editor.history.current.bytes;
		editor.history.markClean();
		await editor.receive(await edit(editor.stored, move('2', 7)));
		expect(editor.history.state.dirty).toBe(false);
		await editor.step('undo');
		expect(await placesIn(editor)).toEqual([
			['1', '1'],
			['2', '7'],
		]);
	});

	it('brings back a deleted shape under a free number and follows it from there', async () => {
		const start = await edit(await createVsdx(), box('1', 1), box('2', 3));
		const editor = new Editor(start);
		await editor.edit(move('2', 5));
		await editor.edit({ type: 'delete-shape', pageId: '0', shapeId: '2' });
		editor.stored = editor.history.current.bytes;
		await editor.receive(await edit(editor.stored, box('2', 9)));
		await editor.step('undo');
		expect(await placesIn(editor)).toEqual([
			['1', '1'],
			['3', '5'],
			['2', '9'],
		]);
		await editor.step('undo');
		expect(await placesIn(editor)).toEqual([
			['1', '1'],
			['3', '3'],
			['2', '9'],
		]);
		await editor.receive(await edit(editor.stored, box('3', 11)));
		await editor.step('redo');
		await editor.step('redo');
		expect((await placesIn(editor)).map(([, x]) => x).sort()).toEqual(['1', '11', '9']);
	});
});

describe('the version to show', () => {
	it('names the pages to read again when only their content differs', async () => {
		const start = await edit(await edit(await createVsdx(), box('1', 1)), {
			type: 'insert-page',
			pageId: '5',
			afterPageId: '0',
			name: 'Next',
		});
		expect(await compareDrawings(start, await edit(start, move('1', 5)))).toEqual({
			link: undefined,
			pages: ['0'],
		});
		const renamed = await edit(start, {
			type: 'rename-page',
			pageId: '5',
			name: 'Other',
		} as VisioEdit);
		expect((await compareDrawings(start, renamed)).pages).toBeUndefined();
	});
	it('says what is gone', async () => {
		const start = await edit(await createVsdx(), box('1', 1), box('2', 3));
		const { link, pages } = await compareDrawings(
			start,
			await edit(start, { type: 'delete-shape', pageId: '0', shapeId: '1' }),
		);
		expect(pages).toEqual(['0']);
		expect(follow(link, shapeRef('0', '1'))).toBeUndefined();
		expect(follow(link, shapeRef('0', '2'))).toBe(shapeRef('0', '2'));
	});
});

it('joins links', () => {
	const first = new Map([
		['p/0', 'p/0'],
		['p/0/1', 'p/0/2'],
		['p/0/3', 'p/0/3'],
	]);
	const second = new Map([
		['p/0', 'p/0'],
		['p/0/2', 'p/0/1'],
	]);
	expect(joinLinks(first, undefined)).toBe(first);
	expect(joinLinks(undefined, second)).toBe(second);
	expect(joinLinks(first, second)).toEqual(
		new Map([
			['p/0', 'p/0'],
			['p/0/1', 'p/0/1'],
		]),
	);
});

it('remembers what went away when nothing else does', () => {
	const kept = new Map([
		['p/0', 'p/0'],
		['p/0/1', 'p/0/1'],
	]);
	const joined = joinLinks(kept, new Map([...kept, ['p/0/3', 'p/0/3']]));
	expect(joined).toEqual(kept);
	expect(follow(joined, shapeRef('0', '2'))).toBeUndefined();
});

const SEEDS = Number(process.env.VISIO_LIVE_SEEDS ?? 12);
const FIRST = Number(process.env.VISIO_LIVE_FIRST ?? 1);
describe('undo of everything, at random', () => {
	it.each(Array.from({ length: SEEDS }, (_, i) => FIRST + i))(
		'seed %i',
		async (seed) => {
			const next = generator(seed * 104_729);
			const change = async (bytes: Uint8Array, name: string) => {
				for (let i = 0; i < 6; i++) {
					const made = randomEdit(await facts(bytes), `${name}${i}`, next, seed % 2 === 0);
					try {
						if (made) return await made.change(bytes);
					} catch {
						// An edit that the editor refuses is none.
					}
				}
				return bytes;
			};
			let start = await createVsdx();
			for (let i = 0; i < 6; i++) start = await change(start, `b${i}`);
			const editor = new Editor(start);
			let remote = start;
			let received = 0;
			for (let round = 0; round < 6; round++) {
				const before = editor.history.current.bytes;
				if (next(3)) {
					const bytes = await change(before, `m${round}`);
					if (bytes !== before) editor.history.append(bytes, []);
				}
				if (next(4) === 0 && editor.history.plan('undo')) await editor.step('undo');
				if (next(4) === 0 && editor.history.plan('redo')) await editor.step('redo');
				if (next(2)) continue;
				const theirs = await change(remote, `t${round}`);
				try {
					await editor.receive(theirs);
					remote = theirs;
					received++;
				} catch {
					// Both changed the same: a conflict, which the live document leaves for a save.
				}
			}
			const known = new Set(
				(await faultsIn(remote)).concat(await faultsIn(editor.history.current.bytes)),
			);
			while (editor.history.plan('undo')) await editor.step('undo');
			const at = `after ${received} versions`;
			const [now, theirs] = [await facts(editor.history.current.bytes), await facts(remote)];
			expect(now.faults, at).toEqual([]);
			expect(
				(await faultsIn(editor.history.current.bytes)).filter(
					(fault) => !known.has(fault) && !fault.startsWith('nothing refers to visio/media/'),
				),
				at,
			).toEqual([]);
			// Everything of the others is still there, as they left it.
			for (const shape of theirs.shapes.values()) {
				const { pin, width, text, page, picture } = now.shapes.get(shape.name) ?? {};
				const { line } = shape;
				expect(
					{ pin: line || pin, width: line || width, text, page, picture },
					`${shape.name} ${at}`,
				).toEqual({
					pin: line || shape.pin,
					width: line || shape.width,
					text: shape.text,
					page: shape.page,
					picture: shape.picture,
				});
			}
		},
		120_000,
	);
});
