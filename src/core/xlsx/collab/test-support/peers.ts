// Bound peers for the shared-workbook tests: each one has its own Y.Doc and edit session.
import * as Y from 'yjs';
import { createEditSession } from '../../edit/session';
import type { EditSession, WorkbookChange } from '../../edit/types';
import type { Workbook } from '../../model';
import { type WorkbookBinding, type WorkbookCollabHost, bindWorkbookSession } from '../bind';

export interface Peer {
	doc: Y.Doc;
	edit: EditSession;
	room: WorkbookBinding;
	errors: unknown[];
	leftOut: string[];
	/** What was shown because the room could not be read. */
	unread: string[];
	changes: WorkbookChange[];
	/** Each call names the PivotTables that need a refresh. */
	mixed: (readonly string[])[];
	/** Opens or closes the write gate; opening announces it as a session does. */
	gate: (open: boolean) => void;
}

export function peer(workbook: Workbook, from?: Peer, clientID?: number, canWrite = true): Peer {
	const doc = new Y.Doc();
	// Which of two concurrent writes wins depends on the ids, so tests that care fix them.
	if (clientID !== undefined) doc.clientID = clientID;
	if (from) Y.applyUpdate(doc, Y.encodeStateAsUpdate(from.doc));
	let open = canWrite;
	const ready = new Set<() => void>();
	const host = {
		doc,
		synced: true,
		canWrite: () => open,
		on: (event: string, listener: () => void) => {
			if (event === 'ready') ready.add(listener);
			return () => ready.delete(listener);
		},
		updatePresence: () => undefined,
		peers: () => [],
	} as unknown as WorkbookCollabHost;
	const edit = createEditSession(workbook, { autoRowHeight: false });
	const errors: unknown[] = [];
	const leftOut: string[] = [];
	const unread: string[] = [];
	const changes: WorkbookChange[] = [];
	const mixed: (readonly string[])[] = [];
	const room = bindWorkbookSession(host, edit, {
		onError: (error) => errors.push(error),
		onLeftOut: (values) => leftOut.push(...values.map((v) => `${v.part}.${v.field}`)),
		onUnread: (message) => unread.push(message),
		onMixedPivots: (names) => mixed.push(names),
	});
	edit.onChange((change) => changes.push(change));
	const gate = (next: boolean): void => {
		open = next;
		if (open) for (const listener of ready) listener();
	};
	return { doc, edit, room, errors, leftOut, unread, changes, mixed, gate };
}

export function sync(...peers: Peer[]): void {
	// Applying an update writes nothing back, but three peers need a second pass to relay.
	for (let pass = 1; pass < peers.length; pass++)
		for (const a of peers)
			for (const b of peers)
				if (a !== b) Y.applyUpdate(b.doc, Y.encodeStateAsUpdate(a.doc, Y.encodeStateVector(b.doc)));
}
