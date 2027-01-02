// @vitest-environment jsdom
// Rows and columns that two people add to one table, or take out of it, at the same time, in a Yjs
// room and in a step session: both have the same table, it is a whole one, and no text is lost.
import { TextSelection } from 'prosemirror-state';
import { describe, expect, it } from 'vitest';
import { createMemoryHub } from 'ooxml-core/collab';
import { loadDocx, type Table } from 'ooxml-core/docx';
import { loadWordTableTools, wordYjsPluginKey } from 'ooxml-core/docx/ui';
import { CollaborationAuthority, type DocxEditorElement } from './index';
import type { EditorCore } from './editor-core';
import { runRibbonCommand } from './editor-commands';
import { modelToDoc } from './model-adapter';
import {
	canExecuteTableCommand,
	executeTableCommand,
	tableCommandUnavailableReason,
} from './table-commands';
import { keepCells } from './table-navigation';
import { applyColumnMove } from './table-resize-edit';

import {
	enterRoom,
	viewOf,
	mount,
	tableOf,
	rowsOf,
	run,
	caretIn,
	type,
	press,
	setUpTableEditors,
} from './__fixtures__/collaboration-tables';
setUpTableEditors();
const tick = () => new Promise((resolve) => setTimeout(resolve, 0));

interface Pair {
	a: DocxEditorElement;
	b: DocxEditorElement;
	meet(): Promise<void>;
}
/** `turned`: the other of the two comes first where one of them has to. */
function yjsPair(turned = false): Pair {
	let online = true;
	const hub = createMemoryHub({ filter: () => online });
	const [first, second] = [
		enterRoom(hub, turned ? 6_000_002 : 6_000_001),
		enterRoom(hub, turned ? 6_000_001 : 6_000_002),
	];
	const [a, b] = [mount(), mount()];
	a.startYjsCollaboration(first, { documentId: 'source', initializeIfEmpty: true });
	b.startYjsCollaboration(second, { documentId: 'source' });
	online = false;
	return {
		a,
		b,
		async meet() {
			online = true;
			for (let round = 0; round < 3; round++) {
				a.resyncCollaboration();
				b.resyncCollaboration();
				await tick();
			}
			online = false;
		},
	};
}
function stepPair(turned = false): Pair {
	const [a, b] = [mount(), mount()];
	const authority = new CollaborationAuthority({
		sessionId: 'tables',
		doc: modelToDoc(a.documentModel!),
	});
	a.startCollaboration({ sessionId: 'tables', clientId: 'a' });
	b.startCollaboration({ sessionId: 'tables', clientId: 'b' });
	return {
		a,
		b,
		async meet() {
			for (let round = 0; round < 6; round++) {
				for (const sender of turned ? [b, a] : [a, b]) {
					const pending = sender.getPendingCollaboration();
					const result = pending && authority.submit(pending);
					if (result?.status !== 'accepted') continue;
					for (const editor of [a, b])
						expect(editor.receiveCollaboration(result.batch)).toBe('applied');
				}
				await tick();
			}
			expect([a, b].map((editor) => editor.getPendingCollaboration())).toEqual([null, null]);
		},
	};
}

for (const [name, pair] of [
	['Yjs room', yjsPair],
	['step session', stepPair],
] as const)
	describe.each([false, true])(`two people in one table of a ${name} (turned: %s)`, (turned) => {
		/** Both have `rows`, or one of them where what comes first is up to the session. */
		const agree = async ({ a, b, meet }: Pair, ...rows: string[][]) => {
			await meet();
			expect(rowsOf(a)).toEqual(rowsOf(b));
			expect(rows).toContainEqual(rowsOf(a));
			expect(viewOf(a).state.doc.toJSON()).toEqual(viewOf(b).state.doc.toJSON());
			const { grid } = tableOf(a)!.attrs;
			expect(JSON.parse(grid)).toHaveLength(tableOf(a)!.child(0).childCount);
		};
		const saved = async (editor: DocxEditorElement) => {
			const { model } = await loadDocx(await editor.saveBytes());
			const table = model.blocks.find((block) => block.type === 'table') as Table;
			expect(table.grid).toHaveLength(table.rows[0]!.length);
			return table.rows.map((row) =>
				row
					.map((item) =>
						item.paragraphs.map((block) => block.runs.map(({ text }) => text).join('')).join(' '),
					)
					.map((text) => text || '-')
					.join('|'),
			);
		};

		const dialog = (editor: DocxEditorElement) =>
			editor.shadowRoot?.querySelector('office-ui-message-dialog')?.shadowRoot;
		const choose = async (editor: DocxEditorElement, choice: 'confirm' | 'cancel') => {
			await tick();
			const prompt = dialog(editor);
			expect(prompt?.querySelector('.message')?.textContent).toContain('table');
			prompt!.querySelector<HTMLButtonElement>('button.' + choice)!.click();
			await tick();
		};
		const ribbonUndo = (editor: DocxEditorElement) =>
			runRibbonCommand(viewOf(editor), { type: 'history', key: 'undo' });

		it.each([
			['rowAfter', ['a1|b1', '-|-', 'a2|b2', '-|-', '-|-']],
			['columnAfter', ['a1|-|b1|-|-', 'a2|-|b2|-|-']],
		] as const)('adds as many as are selected: %s', async (command, rows) => {
			const { a, b, meet } = pair(turned);
			caretIn(a, 'a1');
			const { state, dispatch } = viewOf(a);
			const to = state.doc.content.size - 'After'.length - 'b2'.length - 4;
			dispatch(state.tr.setSelection(TextSelection.create(state.doc, state.selection.from, to)));
			expect(executeTableCommand(viewOf(a), command)).toBe(true);
			run(b, 'a1', command);
			await agree({ a, b, meet }, [...rows]);
		});

		it.each(['rowAfter', 'columnAfter', 'table'] as const)(
			'asks before undoing %s with shared text and keeps the history on Cancel',
			async (action) => {
				const { a, b, meet } = pair(turned);
				if (action === 'table') {
					caretIn(a, 'Before');
					runRibbonCommand(viewOf(a), { type: 'table', rows: 1, columns: 1 });
				} else run(a, 'a1', action);
				await meet();
				type(b, '', 'Remote');
				type(b, 'b2', 'Control ');
				await meet();
				const before = viewOf(a).state.doc;
				expect(before.textContent).toContain('Remote');
				expect(before.eq(viewOf(b).state.doc)).toBe(true);
				const room = wordYjsPluginKey.getState(viewOf(a).state);
				if (room) expect(room.undo()).toBe(false);
				press(a, 'Mod-z');
				expect(viewOf(a).state.doc.eq(before)).toBe(true);
				await choose(a, 'cancel');
				await meet();
				for (const editor of [a, b]) {
					expect(viewOf(editor).state.doc.eq(before)).toBe(true);
					const { model } = await loadDocx(await editor.saveBytes());
					const text = model.blocks.flatMap((block) =>
						block.type === 'table'
							? block.rows.flatMap((row) =>
									row.flatMap((entry) =>
										entry.paragraphs.map((p) => p.runs.map((r) => r.text).join('')),
									),
								)
							: [],
					);
					expect(text).toEqual(expect.arrayContaining(['Remote', 'Control b2']));
				}
				ribbonUndo(a);
				await choose(a, 'confirm');
				await meet();
				for (const editor of [a, b]) {
					expect(viewOf(editor).state.doc.textContent).not.toContain('Remote');
					expect(viewOf(editor).state.doc.textContent).toContain('Control b2');
				}
				press(a, 'Mod-y');
				await meet();
				for (const editor of [a, b]) expect(viewOf(editor).state.doc.eq(before)).toBe(true);
				// Redo must not turn the other person's text into disposable local typing.
				press(a, 'Mod-z');
				await choose(a, 'cancel');
				expect(viewOf(a).state.doc.eq(before)).toBe(true);
			},
		);

		it('does not apply a stale confirmation to later typing', async () => {
			const { a, b, meet } = pair(turned);
			run(a, 'a1', 'rowAfter');
			await meet();
			type(b, '', 'first');
			await meet();
			ribbonUndo(a);
			type(b, 'first', 'second ');
			await meet();
			await choose(a, 'confirm');
			await meet();
			for (const editor of [a, b]) expect(rowsOf(editor)).toContain('second first|-');
			press(a, 'Mod-z');
			await choose(a, 'cancel');
			type(a, 'b2', 'Local ');
			await meet();
			press(a, 'Mod-z');
			await meet();
			expect(rowsOf(b)).toEqual(['a1|b1', 'second first|-', 'a2|b2']);
		});

		it('undoes an untouched addition without asking when a peer typed elsewhere', async () => {
			const { a, b, meet } = pair(turned);
			run(a, 'a1', 'rowAfter');
			await meet();
			type(b, 'a2', 'Peer ');
			await meet();
			ribbonUndo(a);
			await meet();
			expect(dialog(a)).toBeUndefined();
			expect(rowsOf(b)).toEqual(['a1|b1', 'Peer a2|b2']);
		});

		it('keeps a column of one and what the other types, also when saved', async () => {
			const both = pair(turned);
			run(both.a, 'a1', 'columnAfter');
			type(both.b, 'b2', 'typed ');
			type(both.b, 'a1', 'x');
			await agree(both, ['xa1|-|b1', 'a2|-|typed b2']);
			for (const editor of [both.a, both.b])
				expect(await saved(editor)).toEqual(['xa1|-|b1', 'a2|-|typed b2']);
		});

		it('keeps the columns both add, in one place and in two', async () => {
			const both = pair(turned);
			run(both.a, 'a1', 'columnAfter');
			run(both.b, 'a1', 'columnAfter');
			await agree(both, ['a1|-|-|b1', 'a2|-|-|b2']);
			run(both.a, 'a1', 'columnBefore');
			run(both.b, 'b2', 'columnAfter');
			await agree(both, ['-|a1|-|-|b1|-', '-|a2|-|-|b2|-']);
			expect(await saved(both.b)).toEqual(['-|a1|-|-|b1|-', '-|a2|-|-|b2|-']);
		});

		it('gives a new row of one the new column of the other', async () => {
			const both = pair(turned);
			run(both.a, 'a1', 'columnAfter');
			run(both.b, 'b1', 'rowAfter');
			await agree(both, ['a1|-|b1', '-|-|-', 'a2|-|b2']);
			press(both.a, 'Mod-z');
			await agree(both, ['a1|b1', '-|-', 'a2|b2']);
			press(both.a, 'Mod-y');
			await agree(both, ['a1|-|b1', '-|-|-', 'a2|-|b2']);
			press(both.b, 'Mod-z');
			await agree(both, ['a1|-|b1', 'a2|-|b2']);
		});

		it.each([
			['rowBefore', ['-|-', 'Beforea1|b1', 'a2|b2']],
			['columnBefore', ['-|Beforea1|b1', '-|a2|b2']],
		] as const)('moves text into the first cell beside a new %s', async (command, rows) => {
			const both = pair(turned);
			run(both.b, 'a1', command);
			type(both.b, '', 'new');
			caretIn(both.a, 'Before');
			const { state, dispatch } = viewOf(both.a);
			const end = state.selection.from + 'Before'.length;
			dispatch(state.tr.setSelection(TextSelection.create(state.doc, end)));
			expect(keepCells(1)(viewOf(both.a).state, dispatch)).toBe(true);
			await agree(both, [rows[0].replace('-', 'new'), ...rows.slice(1)]);
			expect(viewOf(both.a).state.doc.firstChild!.type.name).toBe('table');
		});

		it('takes the deleted column of one from the new row of the other', async () => {
			const both = pair(turned);
			run(both.a, 'a1', 'deleteColumn');
			run(both.b, 'b1', 'rowAfter');
			await agree(both, ['b1', '-', 'b2']);
			press(both.a, 'Mod-z');
			await agree(both, ['a1|b1', '-|-', 'a2|b2']);
		});

		it('keeps a new column beside one that the other deletes', async () => {
			const both = pair(turned);
			run(both.a, 'a1', 'columnAfter');
			run(both.b, 'b1', 'deleteColumn');
			await agree(both, ['a1|-', 'a2|-']);
			press(both.b, 'Mod-z');
			await agree(both, ['a1|-|b1', 'a2|-|b2'], ['a1|b1|-', 'a2|b2|-']);
			press(both.a, 'Mod-z');
			await agree(both, ['a1|b1', 'a2|b2']);
		});

		it('deletes a column once when both do, and it comes back whole', async () => {
			const both = pair(turned);
			run(both.a, 'a1', 'deleteColumn');
			run(both.b, 'a2', 'deleteColumn');
			await agree(both, ['b1', 'b2']);
			expect(await saved(both.a)).toEqual(['b1', 'b2']);
		});

		it('goes on when one types where the other deletes', async () => {
			const both = pair(turned);
			run(both.a, 'a1', 'deleteColumn');
			type(both.b, 'a2', 'lost ');
			type(both.b, 'b2', 'kept ');
			await agree(both, ['b1', 'kept b2']);
			type(both.b, 'b1', 'more ');
			await agree(both, ['more b1', 'kept b2']);
			press(both.a, 'Mod-z');
			// What was typed there is gone, as it is in a paragraph that somebody deletes, unless the
			// session put the typing before the deletion: that then took it out, and brings it back.
			const typedFirst = name === 'step session' && turned;
			await agree(both, ['a1|more b1', `${typedFirst ? 'lost ' : ''}a2|kept b2`]);
		});

		it('deletes a row beside a new column, and brings it back with its text', async () => {
			const both = pair(turned);
			run(both.a, 'a1', 'deleteRow');
			run(both.b, 'b1', 'columnAfter');
			await agree(both, ['a2|b2|-']);
			press(both.a, 'Mod-z');
			await agree(both, ['a1|b1|-', 'a2|b2|-']);
			expect(await saved(both.b)).toEqual(['a1|b1|-', 'a2|b2|-']);
		});

		it('leaves a document that can be saved when both together delete all of it', async () => {
			for (const commands of [
				[
					['a1', 'deleteRow'],
					['a2', 'deleteRow'],
				],
				[
					['a1', 'deleteColumn'],
					['b1', 'deleteColumn'],
				],
			] as const) {
				const both = pair(turned);
				run(both.a, commands[0][0], commands[0][1]);
				run(both.b, commands[1][0], commands[1][1]);
				await both.meet();
				expect(viewOf(both.a).state.doc.toJSON()).toEqual(viewOf(both.b).state.doc.toJSON());
				type(both.b, 'After', 'Still ');
				await both.meet();
				for (const editor of [both.a, both.b]) {
					const { model } = await loadDocx(await editor.saveBytes());
					expect(JSON.stringify(model.blocks)).toContain('Still After');
					// Word refuses a row without a cell.
					expect(
						model.blocks.every(
							(block) => block.type !== 'table' || block.rows.every(({ length }) => length),
						),
					).toBe(true);
				}
			}
		});

		it('tracks deleted and new rows and a new column as in a document of one person', async () => {
			const track = async () => {
				const both = pair(turned);
				const view = viewOf(both.a);
				view.dispatch(view.state.tr.setDocAttribute('trackChanges', true));
				await both.meet();
				return both;
			};
			const kindsOf = (editor: DocxEditorElement) =>
				tableOf(editor)!.children.map(({ attrs }) => attrs.properties?.revision?.kind);
			let both = await track();
			run(both.a, 'a1', 'deleteRow');
			await agree(both, ['a1|b1', 'a2|b2']);
			expect(kindsOf(both.b)).toEqual(['delete', undefined]);
			both = await track();
			run(both.a, 'a1', 'rowAfter');
			await agree(both, ['a1|b1', '-|-', 'a2|b2']);
			expect(kindsOf(both.b)).toEqual([undefined, 'insert', undefined]);
			both = await track();
			run(both.a, 'a1', 'columnAfter');
			await agree(both, ['a1|-|b1', 'a2|-|b2']);
			expect(tableOf(both.b)!.attrs.propertyRevision).toBeTruthy();
		});

		it('keeps what one types while the other drags a border', async () => {
			const both = pair(turned);
			const tools = await loadWordTableTools();
			const { core } = both.a as unknown as { core: EditorCore };
			let tablePos = -1;
			viewOf(both.a).state.doc.descendants((node, pos) => {
				if (node.type.name === 'table') tablePos = pos;
			});
			const at = { table: tableOf(both.a)!, tablePos, nested: false };
			type(both.b, 'b2', 'typed ');
			expect(
				applyColumnMove(core, tools, at, { edge: 1, deltaTwips: 300, mode: 'neighbour' }),
			).toBe(true);
			await agree(both, ['a1|b1', 'a2|typed b2']);
			for (const editor of [both.a, both.b])
				expect(tableOf(editor)!.attrs.grid).toBe('[1800,1200]');
		});

		it('adds a column and a row from the ribbon', async () => {
			const both = pair(turned);
			for (const [editor, at, key] of [
				[both.a, 'a1', 'columnAfter'],
				[both.b, 'b2', 'rowAfter'],
			] as const) {
				caretIn(editor, at);
				const { ids } = (editor as unknown as { core: EditorCore }).core.collab;
				expect(ids).toBeDefined();
				runRibbonCommand(viewOf(editor), { type: 'tableEdit', key }, ids);
			}
			await agree(both, ['a1|-|b1', 'a2|-|b2', '-|-|-']);
		});

		it('pastes tables with merged cells into both copies, which can then be saved', async () => {
			const both = pair(turned);
			const html = (cell: string) =>
				`<table><tr><td rowspan="2">${cell}</td><td>x</td></tr><tr><td>y</td></tr></table>`;
			for (const [editor, at] of [
				[both.a, 'Before'],
				[both.b, 'After'],
			] as const) {
				caretIn(editor, at);
				viewOf(editor).pasteHTML(html(at), new Event('paste') as ClipboardEvent);
			}
			await both.meet();
			expect(viewOf(both.a).state.doc.eq(viewOf(both.b).state.doc)).toBe(true);
			for (const editor of [both.a, both.b]) {
				const { model } = await loadDocx(await editor.saveBytes());
				const tables = model.blocks.filter((block): block is Table => block.type === 'table');
				expect(tables.map(({ rows }) => rows[0]![0]!.paragraphs[0]!.runs[0]?.text)).toEqual([
					'Before',
					'a1',
					'After',
				]);
			}
		});

		it('says why cells cannot be merged or split', () => {
			const { a } = pair(turned);
			caretIn(a, 'a1');
			for (const command of ['mergeCells', 'splitCell', 'insertCellsDown'] as const) {
				expect(canExecuteTableCommand(viewOf(a), command)).toBe(false);
				expect(tableCommandUnavailableReason(command, true)).toBe('tableTab.shared');
			}
			expect(canExecuteTableCommand(viewOf(a), 'deleteTable')).toBe(true);
		});
	});
