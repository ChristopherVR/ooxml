import { expect, it } from 'vitest';
import { Schema } from 'prosemirror-model';
import { EditorState } from 'prosemirror-state';
import * as Y from 'yjs';
import { prosemirrorToYXmlFragment } from 'y-prosemirror';
import { projectRoomTables, roomBody } from './yjs-table-projection';

const schema = new Schema({
	nodes: {
		doc: { content: 'block+' },
		paragraph: { group: 'block', content: 'text*' },
		table: { group: 'block', content: 'tableRow*', attrs: { id: {} } },
		tableRow: { content: 'tableCell*' },
		tableCell: { content: 'paragraph+', attrs: { sourceCellKey: {} } },
		text: {},
	},
});

it('keeps independent rows and cells even with identical text and repeated source ids', () => {
	const room = new Y.Doc();
	const body = room.getXmlFragment('docx:body');
	const paragraph = schema.node('paragraph', null, schema.text('Same'));
	const cell = schema.node('tableCell', { sourceCellKey: 'same' }, paragraph);
	const row = schema.node('tableRow', null, [cell, cell]);
	const original = schema.node('doc', null, [schema.node('table', { id: 't' }, [row, row])]);
	prosemirrorToYXmlFragment(original, body);
	expect(projectRoomTables(original, body).doc.eq(original)).toBe(true);
	room.destroy();
});

it('keeps adjacent emptied tables in room order without sharing the caret paragraph', () => {
	const body = schema.node('doc', null, [
		schema.node('table', { id: 'rows' }),
		schema.node('table', { id: 'columns' }, [schema.node('tableRow')]),
	]);
	const { doc, plugin } = projectRoomTables(body);
	const state = EditorState.create({ doc, plugins: [plugin] });
	expect(doc.children.map((node) => node.type.name)).toEqual(['paragraph']);
	expect(roomBody(state)?.doc.eq(body)).toBe(true);
	const typed = state.apply(state.tr.insertText('Kept'));
	const full = roomBody(typed)!.doc;
	expect(full.textContent).toBe('Kept');
	expect(
		full.children.filter((node) => node.type.name === 'table').map((node) => node.attrs.id),
	).toEqual(['rows', 'columns']);
});
