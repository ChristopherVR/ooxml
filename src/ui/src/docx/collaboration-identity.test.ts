import { describe, expect, it } from 'vitest';
import { EditorState, TextSelection } from 'prosemirror-state';
import type { DocumentModel, Paragraph, Table } from 'ooxml-core/docx';
import { createDocument } from 'ooxml-core/docx';
import {
	createCollaborationIdGenerator,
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
