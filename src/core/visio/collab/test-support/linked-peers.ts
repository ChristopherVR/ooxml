// Peers with real bindings whose network the test controls, so "before their changes sync" is
// exact instead of a race: `offline` holds the updates back, `late` delivers them to the room but
// holds the rebuild, so a peer publishes its next edit from a drawing that lacks them.
import type JSZip from 'jszip';
import * as Y from 'yjs';
import type { VisioEdit } from '../../index';
import { type DrawingBinding, VISIO_EDIT_ORIGIN, bindDrawingSession } from '../bind';
import { loadConnectorRepair } from '../connector-repair';
import { readSharedDrawing, sharedDrawing } from '../index';
import { makeEditor } from './peers';
import {
	VISIO_EDIT_ORIGIN as RELEASED_ORIGIN,
	bindDrawingSession as bindReleasedSession,
} from './released/bind';

/** Edits through the edit API, or a change of the package itself. */
export type Change =
	| VisioEdit[]
	| ((zip: JSZip) => Promise<void>)
	| { bytes: (bytes: Uint8Array) => Promise<Uint8Array> };
export type Link = 'live' | 'offline' | 'late';

export interface LinkedPeer {
	session: { doc: Y.Doc };
	binding: DrawingBinding;
	side: ReturnType<typeof makeEditor>;
	errors: unknown[];
	conflicts: { recordsetId: string; pageId: string; shapeId: string }[][];
}

const turn = () => new Promise<void>((resolve) => setImmediate(resolve));

/** Waits until a whole round changes no room and no drawing. */
async function settle(peers: readonly LinkedPeer[]): Promise<void> {
	const progress = () =>
		peers
			.map((p) => `${Y.encodeStateVector(p.session.doc).join()}|${p.side.editor.version()}`)
			.join(';');
	let rounds = 0;
	for (let before = ''; before !== progress();) {
		if (++rounds > 200) throw new Error('The peers keep changing the room.');
		before = progress();
		for (const peer of peers) await peer.binding.idle();
		await turn();
	}
}

export async function linkedPeers(
	count: number,
	seed: Uint8Array,
	/** Peers that run the code of a released client. */
	released: ReadonlySet<number> = new Set(),
) {
	// Fetched beside the bindings' own work, which they do not wait for: a test must not either.
	await loadConnectorRepair();
	let link: Link = 'live';
	const peers: LinkedPeer[] = [];
	/** The peer whose own undo or redo is running: that waits for its own rebuild. */
	let replaying: Y.Doc | undefined;
	const held: { doc: Y.Doc; run: () => void }[] = [];
	const deliver = (update: Uint8Array, from: Y.Doc): void => {
		for (const { session } of peers)
			if (session.doc !== from) Y.applyUpdate(session.doc, update, 'network');
	};
	for (let i = 0; i < count; i++) {
		const doc = new Y.Doc();
		// Conflicts resolve by client id: fixed ones make every run the same.
		doc.clientID = i + 1;
		if (peers[0]) Y.applyUpdate(doc, Y.encodeStateAsUpdate(peers[0].session.doc), 'network');
		const side = makeEditor(seed);
		const errors: unknown[] = [];
		const conflicts: LinkedPeer['conflicts'] = [];
		doc.on('update', (update: Uint8Array, origin: unknown) => {
			if (origin !== 'network' && link !== 'offline') deliver(update, doc);
		});
		const bind = (
			released.has(i) ? bindReleasedSession : bindDrawingSession
		) as typeof bindDrawingSession;
		const binding = bind(
			{ doc, synced: true, canWrite: () => true, on: () => () => undefined },
			side.editor,
			{
				onError: (error) => errors.push(error),
				onDataLinkConflicts: (links) => conflicts.push([...links]),
				schedule: (run) => {
					if (link === 'late' && replaying !== doc) held.push({ doc, run });
					else setImmediate(run);
				},
			},
		);
		peers.push({ session: { doc }, binding, side, errors, conflicts });
		await settle(peers);
	}
	return {
		peers,
		/** Runs `act` with the peers cut off from each other as `mode` says, then syncs them. */
		async apart(mode: Link, act: () => Promise<void>): Promise<void> {
			link = mode;
			await act();
			link = 'live';
			for (const { run } of held.splice(0)) run();
			for (const { session } of peers) deliver(Y.encodeStateAsUpdate(session.doc), session.doc);
			await settle(peers);
		},
		/** One local edit, published to the peer's own room. */
		async edit(peer: LinkedPeer, change: Change): Promise<void> {
			// Not `idle()`, which would wait for a rebuild that `late` holds back.
			let late: ReturnType<typeof setTimeout> | undefined;
			const published = new Promise<void>((resolve, reject) => {
				late = setTimeout(
					() => reject(new Error(`Not published. ${peer.errors.map(String).join()}`)),
					5000,
				);
				const done = (transaction: Y.Transaction): void => {
					if (transaction.origin !== VISIO_EDIT_ORIGIN && transaction.origin !== RELEASED_ORIGIN)
						return;
					peer.session.doc.off('afterTransaction', done);
					resolve();
				};
				peer.session.doc.on('afterTransaction', done);
			});
			try {
				if ('bytes' in change) await peer.side.rewrite(change.bytes);
				else if (typeof change !== 'function') await peer.side.edit(...change);
				else await peer.side.patch(change);
				await published;
			} finally {
				clearTimeout(late);
			}
		},
		/** An undo or redo, also while the rebuilds of the other peers are held back. */
		async replay(peer: LinkedPeer, kind: 'undo' | 'redo'): Promise<boolean> {
			replaying = peer.session.doc;
			try {
				return await peer.binding[kind]();
			} finally {
				replaying = undefined;
			}
		},
		/** Whether a rebuild of `peer` is held back (an undo would wait for it). */
		waiting: (peer: LinkedPeer) => held.some((item) => item.doc === peer.session.doc),
		settle: () => settle(peers),
		destroy(): void {
			for (const { binding, session } of peers.splice(0)) {
				binding.dispose();
				session.doc.destroy();
			}
		},
	};
}

/** What a room shows: pages, shapes (by key, with their content), connects and master ids. */
export function shown(peer: LinkedPeer): unknown {
	const drawing = readSharedDrawing(sharedDrawing(peer.session.doc))!;
	return drawing.pages.map((page) => ({
		xml: page.xml,
		shell: page.body.shell,
		shapes: page.shapes
			.map((s) =>
				[s.parent ?? '', s.open, ...[...s.entries].map(([k, e]) => [k, e.xml ?? e.open])]
					.flat()
					.join('\n'),
			)
			.sort(),
		order: page.shapes.map((s) => s.id),
		connects: page.connects.map((c) => `${c.from}.${c.entry.fc}>${c.to}.${c.entry.tc}`).sort(),
	}));
}
