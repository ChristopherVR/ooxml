import { expect, it } from 'vitest';
import * as Y from 'yjs';
import { createEditSession } from '../edit/session';
import type { EditSession } from '../edit/types';
import type { Workbook } from '../model';
import { createWorkbook } from '../workbook';
import { type WorkbookCollabHost, bindWorkbookSession } from './bind';

interface Peer {
	doc: Y.Doc;
	edit: EditSession;
	undo: () => boolean;
}

function peer(workbook: Workbook, from?: Peer): Peer {
	const doc = new Y.Doc();
	if (from) Y.applyUpdate(doc, Y.encodeStateAsUpdate(from.doc));
	const host = {
		doc,
		synced: true,
		canWrite: () => true,
		on: () => () => undefined,
		updatePresence: () => undefined,
		peers: () => [],
	} as unknown as WorkbookCollabHost;
	const edit = createEditSession(workbook);
	const binding = bindWorkbookSession(host, edit);
	return { doc, edit, undo: binding.undo };
}

function sync(...peers: Peer[]): void {
	for (const a of peers)
		for (const b of peers)
			if (a !== b) Y.applyUpdate(b.doc, Y.encodeStateAsUpdate(a.doc, Y.encodeStateVector(b.doc)));
}

it('shares Show/Hide Note, including a note that had no saved box', () => {
	const a = peer(createWorkbook());
	const b = peer(createWorkbook(), a);
	a.edit.setComment(0, { row: 1, col: 1 }, 'Hello', 'Ana');
	sync(a, b);
	a.edit.setNotesVisible(0, true);
	sync(a, b);
	expect(b.edit.workbook.sheets[0]!.comments[0]!.noteBox?.visible).toBe(true);
	b.edit.setNotesVisible(0, false);
	sync(a, b);
	expect(a.edit.workbook.sheets[0]!.comments[0]!.noteBox?.visible).toBe(false);
});
