import { describe, expect, it } from 'vitest';
import { Fragment, Slice } from 'prosemirror-model';
import { EditorState, TextSelection } from 'prosemirror-state';
import type { DocumentModel, Paragraph, Table } from 'ooxml-core/docx';
import { createDocument, sectionsOf } from 'ooxml-core/docx';
import {
	anchorsCurrent,
	commentIdsFromNode,
	createCollaborationIdGenerator,
	editRestrictionPlugin,
	paragraphAnchors,
	repairCollaborativeDocumentIds,
	separateDuplicateIds,
	withSeparateIds,
} from 'ooxml-core/docx/ui';
import { modelToDoc } from './model-adapter';
import { schema } from './schema';

describe('collaboration document identities', () => {
	it('namespaces inserted IDs by client and repairs duplicate split paragraph IDs', () => {
		const doc = schema.nodes.doc.create(null, [
			schema.nodes.paragraph.create({ id: 'original' }, [schema.text('split')]),
		]);
		const state = EditorState.create({ doc, selection: TextSelection.create(doc, 3) });
		const split = state.tr.split(3);
		const splitState = state.apply(split);
		const left = repairCollaborativeDocumentIds(splitState, 'peer/left')!;
		const right = repairCollaborativeDocumentIds(splitState, 'peer:right')!;
		const leftDoc = splitState.apply(left).doc;
		const rightDoc = splitState.apply(right).doc;
		const ids = (value: typeof doc) => {
			const result: string[] = [];
			value.descendants((node) => {
				if (node.type === schema.nodes.paragraph) result.push(node.attrs.id);
			});
			return result;
		};
		expect(new Set(ids(leftDoc)).size).toBe(2);
		expect(new Set(ids(rightDoc)).size).toBe(2);
		expect(ids(leftDoc)[1]).not.toBe(ids(rightDoc)[1]);
		expect(ids(leftDoc)[1]).toMatch(/^dve-paragraph-/);
	});

	it('leaves the id to the paragraph that had it, and to its text', () => {
		const paragraph = (id: string, value: string) =>
			schema.nodes.paragraph.create({ id }, value ? [schema.text(value)] : []);
		const doc = schema.nodes.doc.create(null, [
			paragraph('a', 'one'),
			paragraph('b', 'two'),
			paragraph('c', 'three'),
		]);
		const state = EditorState.create({ doc });
		const after = (tr: typeof state.tr) => {
			const edited = state.apply(tr);
			const from = { doc, maps: tr.mapping.maps };
			const repair = repairCollaborativeDocumentIds(edited, 'peer', undefined, from);
			return (repair ? edited.apply(repair) : edited).doc.children.map(
				(node) => `${node.textContent}:${node.attrs.id.length === 1 ? node.attrs.id : 'new'}`,
			);
		};
		const three = 'three:c';
		expect(after(state.tr.insert(0, doc.child(1)))).toEqual(['two:new', 'one:a', 'two:b', three]);
		expect(after(state.tr.split(7))).toEqual(['one:a', 't:b', 'wo:new', three]);
		expect(after(state.tr.split(6))).toEqual(['one:a', ':new', 'two:b', three]);
		// "two" dragged with its mark to the start of "one", whose paragraph then begins with it.
		const slice = new Slice(Fragment.from([doc.child(1), paragraph('c', '')]), 1, 1);
		expect(after(state.tr.delete(5, 10).replace(1, 1, slice))).toEqual(['two:b', 'one:a', three]);
	});

	it('leaves the id of a paragraph that ends a section to the part with its end', () => {
		const base = createDocument();
		const page = sectionsOf(base)[0]!;
		const doc = modelToDoc({
			...base,
			blocks: [text('a', 'one'), text('b', 'two'), text('c', 'three')],
			sections: [
				{ ...page, endsAtBlockId: 'b' },
				{ ...page, endsAtBlockId: 'c' },
			],
		});
		const state = EditorState.create({ doc });
		const after = (tr: typeof state.tr, undone = false) => {
			const edited = state.apply(tr);
			const from = { doc, maps: tr.mapping.maps, undone };
			const repair = repairCollaborativeDocumentIds(edited, 'peer', undefined, from);
			return (repair ? edited.apply(repair) : edited).doc.children.map(
				(node) => `${node.textContent}:${node.attrs.id.length === 1 ? node.attrs.id : 'new'}`,
			);
		};
		expect(after(state.tr.split(7))).toEqual(['one:a', 't:new', 'wo:b', 'three:c']);
		expect(after(state.tr.join(5))).toEqual(['onetwo:b', 'three:c']);
		expect(after(state.tr.join(10))).toEqual(['one:a', 'twothree:b']);
		// An undo puts back the paragraphs with the ids that they had.
		expect(after(state.tr.split(7), true)).toEqual(['one:a', 't:b', 'wo:new', 'three:c']);
	});

	it('repairs ids that were repeated before the edit, whatever is typed', () => {
		const paragraph = (id: string, value: string) =>
			schema.nodes.paragraph.create({ id }, [schema.text(value)]);
		const doc = schema.nodes.doc.create(null, [
			paragraph('a', 'one'),
			paragraph('b', 'two'),
			paragraph('a', 'one'),
		]);
		const state = EditorState.create({ doc });
		// Typing in the first, in the second and beside both; then the first one goes.
		const edits = [
			state.tr.insertText('!', 4),
			state.tr.insertText('!', 14),
			state.tr.insertText('!', 9),
		];
		for (const tr of edits) {
			const edited = state.apply(tr);
			const from = { doc, maps: tr.mapping.maps };
			const repair = repairCollaborativeDocumentIds(edited, 'peer', undefined, from)!;
			const ids = edited.apply(repair).doc.children.map((node) => node.attrs.id);
			expect(ids.slice(0, 2)).toEqual(['a', 'b']);
			expect(ids[2]).toMatch(/^dve-paragraph-/);
		}
		const tr = state.tr.delete(0, 5);
		const from = { doc, maps: tr.mapping.maps };
		expect(repairCollaborativeDocumentIds(state.apply(tr), 'peer', undefined, from)).toBeNull();
	});

	const text = (id: string, value: string): Paragraph => ({
		type: 'paragraph',
		id,
		runs: [{ text: value }],
	});
	const table = (id: string, ...paragraphs: Paragraph[]): Table => ({
		type: 'table',
		id,
		rows: [paragraphs.map((paragraph) => ({ paragraphs: [paragraph] }))],
	});
	const modelOf = (...blocks: DocumentModel['blocks']): DocumentModel => ({
		...createDocument(),
		blocks,
	});

	it('gives a saved copy the ids that an editor in the room would give', () => {
		const model = modelOf(
			text('a', 'one'),
			text('a-2', 'two'),
			text('a', 'three'),
			table('t', text('c', 'four'), text('a', 'five')),
			table('t', text('c', 'six')),
		);
		const saved = withSeparateIds(model);
		expect(saved.blocks).toEqual([
			text('a', 'one'),
			text('a-2', 'two'),
			text('a-3', 'three'),
			table('t', text('c', 'four'), text('a-4', 'five')),
			table('t-2', text('c-2', 'six')),
		]);
		const state = EditorState.create({ doc: modelToDoc(model) });
		const ids = (doc: typeof state.doc) => {
			const found: string[] = [];
			doc.descendants((node) => {
				if (node.type.name === 'paragraph' || node.type.name === 'table') found.push(node.attrs.id);
			});
			return found;
		};
		expect(ids(state.apply(separateDuplicateIds(state)!).doc)).toEqual(ids(modelToDoc(saved)));
	});

	it('gives paragraphs around a nested table ids of their own, in both lists of the cell', () => {
		const [first, second] = [text('a', 'one'), text('a', 'three')];
		const nested = table('n', text('a', 'two'));
		const outer: Table = {
			...table('t'),
			rows: [[{ paragraphs: [first, second], sourceBlocks: [first, nested, second] }]],
		};
		const [block] = withSeparateIds(modelOf(outer)).blocks as [Table];
		const cell = block.rows[0]![0]!;
		const found = [
			...cell.paragraphs,
			...(cell.sourceBlocks!.find(({ type }) => type === 'table') as Table).rows[0]![0]!.paragraphs,
		];
		expect(new Set(found.map(({ id }) => id)).size).toBe(3);
		expect(cell.sourceBlocks!.filter(({ type }) => type === 'paragraph')).toEqual(cell.paragraphs);
		expect(found.map(({ runs }) => runs[0]!.text)).toEqual(['one', 'three', 'two']);
	});

	it('leaves a comment and a bookmark on the first of two copies, in the room and in a save', () => {
		const held = (id: string, value: string, own: string[] = []): Paragraph => {
			const runs = [
				{ text: value, commentIds: ['c1', ...own] },
				{ text: '', commentIds: ['c1'] },
				{ text: ' plain' },
			];
			return {
				...text(id, value),
				runs,
				bookmarks: ['mark', ...own],
				bookmarkAnchors: paragraphAnchors(
					runs,
					['mark', ...own].flatMap((name) => [
						{ name, edge: 'start' as const, offset: 0 },
						{ name, edge: 'end' as const, offset: 2 },
					]),
				),
			};
		};
		const model = modelOf(held('a', 'one'), text('b', 'two'), held('a', 'three', ['z']));
		const check = ([first, , second]: DocumentModel['blocks']) => {
			const [kept, copy] = [first, second] as [Paragraph, Paragraph];
			const comments = (paragraph: Paragraph) => [
				...new Set(paragraph.runs.flatMap((run) => run.commentIds ?? [])),
			];
			expect(copy.id).toBe('a-2');
			expect(comments(kept)).toEqual(['c1']);
			expect(kept.bookmarks).toEqual(['mark']);
			// What only the later copy holds stays.
			expect(comments(copy)).toEqual(['z']);
			expect(copy.bookmarks).toEqual(['z']);
			expect(copy.bookmarkAnchors?.anchors.map(({ name }) => name)).toEqual(['z', 'z']);
			expect(anchorsCurrent(copy.runs, copy.bookmarkAnchors)).toBe(true);
			expect(copy.runs.map((run) => run.text).join('')).toBe('three plain');
		};
		check(withSeparateIds(model).blocks);
		const state = EditorState.create({ doc: modelToDoc(model) });
		const next = state.apply(separateDuplicateIds(state)!).doc;
		const copy = next.child(2);
		expect(copy.attrs.bookmarks).toEqual(['z']);
		const ids = (node: typeof next) => {
			const found = new Set<string>();
			node.descendants((child) => commentIdsFromNode(child).forEach((id) => found.add(id)));
			return [...found];
		};
		expect([ids(next.child(0)), ids(copy)]).toEqual([['c1'], ['z']]);
		expect(copy.textContent).toBe('three plain');
	});

	it('separates the copies in a protected document, and lets nothing else through with it', () => {
		const held = (value: string): Paragraph => ({
			...text('a', value),
			runs: [{ text: value, commentIds: ['c1'] }],
		});
		const state = EditorState.create({
			doc: modelToDoc(modelOf(held('one'), held('two'))),
			plugins: [
				editRestrictionPlugin(
					() => ({ edit: 'readOnly', enforced: true }),
					() => undefined,
				),
			],
		});
		const separated = state.applyTransaction(separateDuplicateIds(state)!).state;
		expect(separated.doc.child(1).attrs.id).toBe('a-2');
		const more = separateDuplicateIds(state)!.insertText('x', 1);
		expect(state.applyTransaction(more).transactions).toEqual([]);
	});

	it('separates copies that formatting protection would not let anyone write', () => {
		const bold = (value: string): Paragraph => ({
			...text('a', value),
			align: 'center',
			runs: [{ text: value, bold: true, commentIds: ['c1'] }],
		});
		const state = EditorState.create({
			doc: modelToDoc(modelOf(text('z', 'plain'), bold('one'), bold('two'))),
			plugins: [
				editRestrictionPlugin(
					() => ({ edit: 'none', enforced: true, formatting: true }),
					() => undefined,
					() => ({ locked: () => false }),
				),
			],
		});
		const { doc } = state.applyTransaction(separateDuplicateIds(state)!).state;
		expect(doc.child(2).attrs).toMatchObject({ id: 'a-2', align: 'center' });
	});

	it('returns a model without duplicates as it is', () => {
		const model = modelOf(text('a', 'one'), table('t', text('b', 'two')));
		expect(withSeparateIds(model)).toBe(model);
	});

	it('provides a reusable per-client ID generator for table and cell insertions', () => {
		const left = createCollaborationIdGenerator('left');
		const right = createCollaborationIdGenerator('right');
		const leftIds = [left('table'), left('cell'), left('cell')];
		const rightIds = [right('table'), right('cell'), right('cell')];
		expect(new Set(leftIds).size).toBe(leftIds.length);
		expect(new Set(rightIds).size).toBe(rightIds.length);
		expect(leftIds.every((id) => !rightIds.includes(id))).toBe(true);
	});

	it('repairs table and cell paragraph IDs from the persistent client generator', () => {
		const table = schema.nodes.table.create(null, [
			schema.nodes.tableRow.create(null, [
				schema.nodes.tableCell.create(null, schema.nodes.paragraph.create(null)),
			]),
		]);
		const doc = schema.nodes.doc.create(null, [table]);
		const clientIds = createCollaborationIdGenerator('table-peer');
		const state = EditorState.create({ doc });
		const transaction = repairCollaborativeDocumentIds(state, 'table-peer', clientIds)!;
		const repaired = state.apply(transaction).doc;
		const tableId = repaired.firstChild!.attrs.id;
		let paragraphId: string | null = null;
		repaired.descendants((node) => {
			if (node.type === schema.nodes.paragraph) paragraphId = node.attrs.id;
		});
		expect(paragraphId).not.toBeNull();
		expect(tableId).toMatch(/^dve-table-/);
		expect(paragraphId).toMatch(/^dve-paragraph-/);
		expect(tableId).not.toBe(paragraphId);
		const next = clientIds('table');
		expect(next).not.toBe(tableId);
	});
});
