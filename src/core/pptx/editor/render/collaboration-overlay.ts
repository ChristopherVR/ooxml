import { PptxHandler, type PptxHandlerLoadOptions } from 'ooxml-core/pptx';
import { Awareness } from 'y-protocols/awareness';
import * as Y from 'yjs';

import { writeSlidesToYDoc, type YDocLike } from './collaboration-sync';
import {
	openBaseOverlay,
	type BaseOverlay,
	type BaseOverlayOptions,
} from '../../../collab/base-overlay';
import type { ExternalSession } from '../../../collab/external-provider';
import { encodeBase64 } from '../../../digest/base64';
import { sha256 } from '../../../digest/sha256';

export interface PptxOverlayOptions extends Omit<BaseOverlayOptions, 'base' | 'baseId'> {
	/** Immutable original .pptx package. Never substitute its latest exported revision. */
	source: Uint8Array;
	limits?: PptxHandlerLoadOptions['limits'];
}

export interface PptxOverlay extends BaseOverlay {
	/** Use this awareness with the room provider and the editor's externalSession. */
	readonly awareness: Awareness;
	/** The host supplies readiness and subscriptions, just as for ordinary host-owned sessions. */
	session: (connection: Pick<ExternalSession, 'getSnapshot' | 'subscribe'>) => ExternalSession;
}

/**
 * Parse the same immutable file locally on each peer, before any viewer-specific hydration.
 * The fixed writer ID is used only by a disposable seed document. The editable replicas
 * have independent random IDs. A differing import (including a different item order) fails
 * the overlay fingerprint check instead of applying edits to the wrong Yjs items.
 */
export async function openPptxOverlay(options: PptxOverlayOptions): Promise<PptxOverlay> {
	const { source, limits, ...host } = options;
	if (host.room.clientID === 0) {
		throw new Error('The room client ID is reserved for the immutable base.');
	}
	const bytes = Uint8Array.from(source);
	const baseId = 'pptx:1:' + encodeBase64(sha256(bytes));
	const handler = new PptxHandler();
	const seed = new Y.Doc();
	let base: Uint8Array;
	try {
		// Page-local object URLs would turn into different media tokens on each import.
		const data = await handler.load(bytes.buffer, {
			eagerDecodeImages: false,
			preferDataUrls: true,
			limits,
		});
		seed.clientID = 0;
		writeSlidesToYDoc(data.slides, seed as unknown as YDocLike, {
			createArray: () => new Y.Array(),
			createMap: () => new Y.Map(),
			createText: () => new Y.Text(),
		});
		base = Y.encodeStateAsUpdate(seed);
	} finally {
		seed.destroy();
		handler.dispose();
	}
	const listeners = new Set<() => void>();
	const overlay = openBaseOverlay({
		...host,
		baseId,
		base,
		onError(error) {
			for (const notify of listeners) notify();
			host.onError(error);
		},
	});
	// y-websocket asks awareness for room.clientID at handshake and disconnect.
	// Use the host's unique, per-peer ID in both documents, never the seed writer.
	overlay.doc.clientID = host.room.clientID;
	const awareness = new Awareness(overlay.doc);
	return {
		doc: overlay.doc,
		awareness,
		get error() {
			return overlay.error;
		},
		session: (connection) => ({
			doc: overlay.doc,
			awareness,
			getSnapshot: () =>
				overlay.error ? { status: 'error', synced: false } : connection.getSnapshot(),
			subscribe(listener) {
				const unsubscribe = connection.subscribe(listener);
				listeners.add(listener);
				return () => {
					listeners.delete(listener);
					unsubscribe();
				};
			},
		}),
		// Awareness observes the document's destroy event and releases its heartbeat there.
		destroy: overlay.destroy,
	};
}
