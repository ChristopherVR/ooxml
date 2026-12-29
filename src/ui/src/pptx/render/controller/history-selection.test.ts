// What desktop PowerPoint 16 selects after Undo and Redo, measured through its object model.
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';

import { createEditorHistoryController } from './history-controller';
import { restorableSelection } from './history-selection';
import type { HistorySelection } from './history-selection';

interface Step {
	readonly name: string;
}

const on = (slide: number, ...ids: string[]): HistorySelection => ({
	slide,
	ids,
	primary: ids[0] ?? null,
});

describe('the selection after undo and redo', () => {
	let selection: HistorySelection;
	const controller = () => createEditorHistoryController<Step>({ selection: () => selection });

	beforeEach(() => {
		vi.useFakeTimers();
		selection = on(0);
	});
	afterEach(() => {
		vi.useRealTimers();
		vi.unstubAllGlobals();
	});

	/** A command: record, change, select what it leaves selected. */
	const run = (history: ReturnType<typeof controller>, name: string, leaves: HistorySelection) => {
		history.record({ name });
		selection = leaves;
		vi.runAllTimers();
	};

	it('is what was selected when the command ran, whatever was selected since', () => {
		const history = controller();
		selection = on(0, 'a', 'b');
		run(history, 'group', on(0, 'group'));
		selection = on(1, 'c');
		expect(history.undo({ name: 'grouped' })?.selection).toEqual(on(0, 'a', 'b'));
	});

	it.each(['pointerdown', 'keydown'])(
		'is read before a %s that a busy page takes ahead of the timer',
		(type) => {
			const page = new EventTarget();
			vi.stubGlobal('window', page);
			const history = controller();
			selection = on(0, 'a');
			history.record({ name: 'cut' });
			selection = on(0);
			page.dispatchEvent(new Event(type));
			selection = on(0, 'b');
			vi.runAllTimers();
			history.undo({ name: 'cut' });
			expect(history.redo({ name: 'back' })?.selection).toEqual(on(0));
		},
	);

	it('waits for no more input once the command is done', () => {
		const page = new EventTarget();
		vi.stubGlobal('window', page);
		const removed = vi.spyOn(page, 'removeEventListener');
		run(controller(), 'cut', on(0));
		expect(removed.mock.calls.map(([type]) => type)).toEqual(['pointerdown', 'keydown']);
	});

	it('is what the command left selected on redo, also when nothing', () => {
		const history = controller();
		selection = on(0, 'a');
		run(history, 'cut', on(0));
		selection = on(0, 'c');
		expect(history.undo({ name: 'cut' })?.selection).toEqual(on(0, 'a'));
		selection = on(0, 'b');
		expect(history.redo({ name: 'back' })?.selection).toEqual(on(0));
		expect(history.undo({ name: 'cut again' })?.selection).toEqual(on(0, 'a'));
	});

	it('is read at undo for a command that has only just run', () => {
		const history = controller();
		history.record({ name: 'paste' });
		selection = on(0, 'pasted');
		expect(history.undo({ name: 'pasted' })?.selection).toEqual(on(0));
		expect(history.redo({ name: 'empty' })?.selection).toEqual(on(0, 'pasted'));
	});

	it('takes the selection a binding that records afterwards passes', () => {
		const history = controller();
		selection = on(0, 'new');
		history.record({ name: 'insert' }, '', on(0, 'old'));
		expect(history.undo({ name: 'inserted' })?.selection).toEqual(on(0, 'old'));
	});

	it('survives a rewrite of the stored states', () => {
		const history = controller();
		selection = on(0, 'a');
		run(history, 'move', on(0, 'a'));
		history.rewrite((step) => ({ ...step }));
		expect(history.undo({ name: 'moved' })?.selection).toEqual(on(0, 'a'));
	});

	it('is not reported without a reader', () => {
		const history = createEditorHistoryController<Step>();
		history.record({ name: 'move' });
		expect(history.undo({ name: 'moved' })).toEqual({ snapshot: { name: 'move' }, label: '' });
	});
});

describe('restorableSelection', () => {
	const slides = [
		{ id: 's1', elements: [{ id: 'g', children: [{ id: 'm' }] }, { id: 'a' }] },
		{ id: 's2', elements: [{ id: 'b' }] },
	];

	it('keeps group members and inherited elements, and drops what is not on the slide', () => {
		expect(
			restorableSelection(on(0, 'm', 'b', 'layout-1'), slides, { s1: [{ id: 'layout-1' }] }),
		).toEqual({ slide: 0, ids: ['m', 'layout-1'], primary: 'm' });
	});

	it('stays within the deck', () => {
		expect(restorableSelection(on(5, 'b'), slides)).toEqual(on(1, 'b'));
		expect(restorableSelection({ slide: 0, ids: ['x', 'a'], primary: 'x' }, slides)).toEqual(
			on(0, 'a'),
		);
	});
});
