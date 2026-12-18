// Peers with real bindings whose network the test controls, so "before their changes sync" is
// exact instead of a race: `offline` holds the updates back, `late` delivers them to the room but
// holds the rebuild, so a peer publishes its next edit from a drawing that lacks them.
import type JSZip from 'jszip';
import * as Y from 'yjs';
import type { VisioEdit } from '../../index';
import { type DrawingBinding, bindDrawingSession } from '../bind';
import { readSharedDrawing, sharedDrawing } from '../index';
import { makeEditor } from './peers';

/** Edits through the edit API, or a change of the package itself. */
export type Change = VisioEdit[] | ((zip: JSZip) => Promise<void>);
export type Link = 'live' | 'offline' | 'late';

export interface LinkedPeer {
	session: { doc: Y.Doc };
	binding: DrawingBinding;
	side: ReturnType<typeof makeEditor>;
	errors: unknown[];
}

const turn = () => new Promise<void>((resolve) => setImmediate(resolve));

/** Waits until a whole round changes no room and no drawing. */
async function settle(peers: readonly LinkedPeer[]): Promise<void> {
	const progress = () =>
		peers
			.map((p) => `${Y.encodeStateVector(p.session.doc).join()}|${p.side.editor.version()}`)
			.join(';');
	for (let before = ''; before !== progress();) {
		before = progress();
		for (const peer of peers) await peer.binding.idle();
		await turn();
	}
}

export async function linkedPeers(count: number, seed: Uint8Array) {
	let link: Link = 'live';
	const peers: LinkedPeer[] = [];
	const held: (() => void)[] = [];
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
		doc.on('update', (update: Uint8Array, origin: unknown) => {
			if (origin !== 'network' && link !== 'offline') deliver(update, doc);
		});
		const binding = bindDrawingSession(
			{ doc, synced: true, canWrite: () => true, on: () => () => undefined },
			side.editor,
			{
				onError: (error) => errors.push(error),
				schedule: (run) => {
					if (link === 'late') held.push(run);
					else setImmediate(run);
				},
			},
		);
		peers.push({ session: { doc }, binding, side, errors });
		await settle(peers);
	}
	return {
		peers,
		/** Runs `act` with the peers cut off from each other as `mode` says, then syncs them. */
		async apart(mode: Link, act: () => Promise<void>): Promise<void> {
			link = mode;
			await act();
			link = 'live';
			for (const run of held.splice(0)) run();
			for (const { session } of peers) deliver(Y.encodeStateAsUpdate(session.doc), session.doc);
			await settle(peers);
		},
		/** One local edit, published to the peer's own room. */
		async edit(peer: LinkedPeer, change: Change): Promise<void> {
			const before = Y.encodeStateVector(peer.session.doc).join();
			await (typeof change === 'function' ? peer.side.patch(change) : peer.side.edit(...change));
			// `idle()` would wait for a rebuild that `late` holds back.
			while (Y.encodeStateVector(peer.session.doc).join() === before) await turn();
		},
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
