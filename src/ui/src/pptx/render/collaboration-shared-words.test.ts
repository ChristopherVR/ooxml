/** A session keeps the words whole that two people change in an open editor at the same moment. */
import type { PptxSlide } from 'ooxml-core/pptx';
import { sharedTextsOf } from 'ooxml-core/pptx/editor/render/collaboration-shared-texts';
import { afterEach, expect, it, vi } from 'vitest';
import * as Y from 'yjs';

import type { CollaborationConfig } from '../types';
import { LOCAL_SYNC_ORIGIN, reconcileSlidesInYDoc } from './collaboration-reconcile';
import { readSlidesFromYDoc } from './collaboration-sync';
import { createCollaborationTextTarget } from './collaboration-text-target';
import type { CollabYSession } from './collaboration-yjs-session';
import { openCollaborationYSession } from './collaboration-yjs-session';

const config = { roomId: 'r', serverUrl: 'wss://x', userName: 'A' } as CollaborationConfig;
const opened: { dispose(): void }[] = [];
afterEach(() => opened.splice(0).forEach((item) => item.dispose()));

const open = async (clientID: number): Promise<CollabYSession & { doc: Y.Doc }> => {
	const session = await openCollaborationYSession(config, 'websocket', {
		loadYjs: () => Promise.resolve(Y),
		createProvider: () => Promise.resolve({ awareness: {}, destroy: () => {} } as never),
	} as never);
	opened.push(session);
	(session.doc as unknown as Y.Doc).clientID = clientID;
	return session as unknown as CollabYSession & { doc: Y.Doc };
};
const deck = (text: string): PptxSlide[] =>
	[
		{
			id: 's',
			elements: [{ id: 'a', type: 'text', text, textSegments: [{ text, style: {} }] }],
		},
	] as unknown as PptxSlide[];

it('keeps one whole number of two that are typed, and says so to the other one', async () => {
	const people = [await open(10), await open(11)] as const;
	const [ann, bob] = people;
	reconcileSlidesInYDoc(deck('Total 120 euro'), ann.doc as never, ann.factories);
	Y.applyUpdate(bob.doc, Y.encodeStateAsUpdate(ann.doc));
	const type = ({ doc, factories }: typeof ann, number: string): void => {
		const target = createCollaborationTextTarget({
			doc: doc as never,
			factories,
			slideId: 's',
			elementId: 'a',
			isWritable: () => true,
			origin: LOCAL_SYNC_ORIGIN,
		})!;
		opened.unshift(target);
		for (let length = 1; length <= number.length; length++) {
			target.adoptMerged(target.readMerged()!);
			const insert = `Total ${number.slice(0, length)} euro`;
			const to = length === 1 ? 9 : 5 + length;
			expect(target.applyLocalDelta([{ insert }], { from: 5 + length, to })).toBe(true);
		}
	};
	type(ann, '150');
	type(bob, '725');
	people.forEach(({ doc }) => sharedTextsOf(doc)?.finish());
	for (let round = 0; round < 3; round++) {
		const updates = people.map(({ doc }) => Y.encodeStateAsUpdate(doc));
		people.forEach(({ doc }) => updates.forEach((update) => Y.applyUpdate(doc, update, 'remote')));
	}
	const shown = people.map(({ doc }) => {
		const [slide] = readSlidesFromYDoc(doc as never);
		const [element] = slide!.elements as unknown as [{ textSegments: { text: string }[] }];
		return {
			text: element.textSegments.map((run) => run.text).join(''),
			isTold: (slide!.warnings ?? []).some(({ code }) => code === 'COLLABORATION_EDIT_DROPPED'),
		};
	});
	expect(shown[1]!.text).toBe(shown[0]!.text);
	expect(['Total 150 euro', 'Total 725 euro']).toContain(shown[0]!.text);
	expect(shown.map(({ isTold }) => isTold)).toStrictEqual([
		shown[0]!.text.includes('725'),
		shown[0]!.text.includes('150'),
	]);
});

it('leaves the document alone when the session is over', async () => {
	const session = await open(10);
	expect(sharedTextsOf(session.doc)).toBeDefined();
	session.dispose();
	expect(sharedTextsOf(session.doc)).toBeUndefined();
});

it('opens the session of a host at once, and keeps its words whole until it is over', async () => {
	const openHost = (doc: Y.Doc): Promise<CollabYSession> =>
		openCollaborationYSession(
			{
				...config,
				externalSession: { doc, awareness: { clientID: 1, getLocalState: () => null } },
			} as never,
			'websocket',
			{ loadYjs: () => Promise.resolve(Y) } as never,
		);
	const doc = new Y.Doc();
	const closed = await openHost(doc);
	closed.dispose();
	const session = await openHost(doc);
	expect(session.doc).toBe(doc);
	await vi.waitFor(() => expect(sharedTextsOf(doc)).toBeDefined(), { timeout: 15_000 });
	session.dispose();
	expect(sharedTextsOf(doc)).toBeUndefined();
	expect(doc.isDestroyed).toBe(false);
	doc.destroy();
});
