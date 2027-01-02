/** People in a shared presentation, each with a file of their own. */
import { readFileSync } from 'node:fs';
import path from 'node:path';

import JSZip from 'jszip';
import { vi } from 'vitest';
import * as Y from 'yjs';

import {
	parseRelationships,
	relationshipSource,
	resolvePartPath,
} from '../../../opc/relationships';
import { PptxHandler } from '../../core/PptxHandler';
import type { PptxSlide } from '../../core/types';
import {
	configureCollaborationMedia,
	YDOC_PARTS_KEY,
} from '../../editor/render/collaboration-media';
import { attachRoomParts } from '../../editor/render/collaboration-parts';
import { reconcileSlidesInYDoc } from '../../editor/render/collaboration-reconcile';
import { REMOTE_PART_MISSING } from '../../editor/render/collaboration-remote-values';
import {
	continueRoomValues,
	observeYDocSlides,
	readSlidesFromYDoc,
	writeSlidesToYDoc,
} from '../../editor/render/collaboration-sync';
import { asDoc, factories } from './package-collaboration';

const LEFT_OUT = 'SAVE_SHARED_PART_LEFT_OUT';
const NETWORK = 'network';

export const read = (name: string): Uint8Array<ArrayBuffer> =>
	Uint8Array.from(readFileSync(path.resolve(__dirname, '../fixtures/corpus', name)));

const cleanups: (() => void)[] = [];
/** For `beforeEach`. */
export function quiet(): void {
	vi.spyOn(console, 'warn').mockReturnValue();
	vi.spyOn(console, 'info').mockReturnValue();
}
/** For `afterEach`. */
export function cleanUp(): void {
	for (const cleanup of cleanups.splice(0).reverse()) cleanup();
	vi.restoreAllMocks();
}

interface Options {
	maxBytes?: number;
	mayWrite?: boolean;
	/** A room that keeps files with the host only. */
	isHostOnly?: boolean;
	/** Whether their file is open by now. */
	isOpen?: () => boolean;
	/** The same page again, in the next session: somebody whose file is open already. */
	before?: { handler: PptxHandler; slides: PptxSlide[] };
	/** A client of a release that knows nothing of parts. */
	isOld?: boolean;
}

/** Somebody with `file` open, or with a new presentation. */
export async function person(file: Uint8Array<ArrayBuffer> | undefined, options: Options = {}) {
	const { maxBytes, mayWrite = true, isOpen = () => true, isOld, isHostOnly, before } = options;
	const opened = before
		? before.handler
		: file
			? new PptxHandler()
			: (await PptxHandler.create({ initialSlideCount: 1 })).handler;
	const loaded = file ? (await opened.load(file.slice().buffer)).slides : [];
	const doc = new Y.Doc();
	const room = asDoc(doc);
	if (maxBytes !== undefined) configureCollaborationMedia(room, { maxBytes });
	if (isHostOnly)
		configureCollaborationMedia(room, { storage: 'host-only', storeMedia: async () => 'stored' });
	if (before) continueRoomValues(room, before.slides);
	const leave = isOld
		? () => {}
		: attachRoomParts(room, {
				source: () => (isOpen() ? opened.copySource() : undefined),
				mayWrite,
				addLayout: (layout) => opened.addSharedLayout(layout),
			});
	const sent: Uint8Array[] = [];
	doc.on('update', (update: Uint8Array, origin: unknown) => {
		if (origin !== NETWORK) sent.push(update);
	});
	const me = {
		handler: opened,
		doc,
		leave,
		sent,
		slides: loaded,
		share: () => writeSlidesToYDoc(me.slides, room, factories, 'local'),
		edit(slides: PptxSlide[]) {
			me.slides = slides;
			reconcileSlidesInYDoc(slides, room, factories, 'local');
		},
		/** As every binding saves in a room; `replacesSharedFile` is the write-back of its owner. */
		async save(replacesSharedFile = false) {
			const options = { sharedSession: true, replacesSharedFile };
			const zip = await JSZip.loadAsync(await opened.save(me.slides, options));
			const places = opened
				.getCompatibilityWarnings()
				.filter(({ code }) => code === LEFT_OUT)
				.map(({ place }) => place);
			return {
				zip,
				/** The objects, and the layouts, that could not be saved as they are. */
				lost: places.filter((place) => !place?.isLayout),
				lostLayouts: places.filter((place) => place?.isLayout),
			};
		},
		parts: (kind: 'm' | 'w' | 'b' | 'l' | 'k' | 'c') =>
			new Map([...doc.getMap(YDOC_PARTS_KEY)].filter(([key]) => key.startsWith(`${kind}:`))),
		missing: () =>
			me.slides
				.flatMap(({ warnings }) => warnings ?? [])
				.filter(({ code }) => code === REMOTE_PART_MISSING)
				.map(({ place }) => place),
	};
	const stop = observeYDocSlides(room, (_events, transaction) => {
		if (transaction?.origin !== 'local') me.slides = readSlidesFromYDoc(room);
	});
	cleanups.push(() => {
		leave();
		stop();
		doc.destroy();
		if (!before) opened.dispose();
	});
	return me;
}

/** Both have the same room from now on. */
export function connect(one: Y.Doc, other: Y.Doc): void {
	for (const [from, to] of [
		[one, other],
		[other, one],
	] as const) {
		Y.applyUpdate(to, Y.encodeStateAsUpdate(from), NETWORK);
		from.on('update', (update: Uint8Array, origin: unknown) => {
			if (origin !== NETWORK) Y.applyUpdate(to, update, NETWORK);
		});
	}
}

export const settled = (check: () => void) => vi.waitFor(check, { timeout: 15_000, interval: 50 });

/** Every relationship that leads to no part. */
export async function dangling(zip: JSZip): Promise<string[]> {
	const lost: string[] = [];
	for (const name of Object.keys(zip.files).filter((part) => part.endsWith('.rels'))) {
		const source = relationshipSource(name)!;
		const relationships = parseRelationships(await zip.file(name)!.async('string'));
		for (const { id, mode, target } of relationships.values())
			if (mode !== 'External' && !zip.file(resolvePartPath(source, target)))
				lost.push(`${name} ${id}`);
	}
	return lost;
}
export const partsIn = (zip: JSZip, folder: string): string[] =>
	Object.keys(zip.files).filter(
		(name) => name.startsWith(folder) && !name.includes('_rels') && !name.endsWith('/'),
	);
