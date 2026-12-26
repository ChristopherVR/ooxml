/**
 * Reads another version of the open deck and shows it as changes, in one step at the end. The live
 * changes of a file use it, and the audience window of a slide show for the deck of its presenter.
 */
import type { PptxHandler } from 'ooxml-core/pptx';
import {
	readVersion,
	type DeckState,
	type DeckVersion,
	type ReadDeck,
} from 'ooxml-core/pptx/editor/live';

import {
	deckFieldsOf,
	versionFields,
	type OpenDeckFields,
	type RewrittenStep,
	type VersionFields,
} from './deck-fields';
import type { PreparedAudienceDeck } from '../render/controller/presenter-session-controller';
import type { LiveDeckHost } from './live-session';
import { createVersionResources } from './version-resources';

export interface DeckUpdate extends VersionFields {
	/** What the version is compared with, as it was read. */
	readonly open: OpenDeckFields;
	readonly next: ReadDeck;
	/** Puts it on screen. The open deck must still be the one it was read for. */
	install(): void;
	/** It is not shown after all. */
	discard(): void;
}

/**
 * `before` is what a save of the open deck writes, or the version it shows. Throws
 * `VersionNotComparableError` when the version cannot be shown as changes.
 */
export async function readDeckUpdate(
	host: LiveDeckHost,
	handler: PptxHandler,
	before: Uint8Array | ReadDeck,
	bytes: Uint8Array,
): Promise<DeckUpdate> {
	const open = host.fields();
	const steps: DeckState[] = [];
	host.rewriteHistory((step) => {
		steps.push(step);
		return step as RewrittenStep;
	});
	const resources = createVersionResources(handler, host.mediaUrls());
	const fieldsOf = async (reader: PptxHandler, { data }: ReadDeck) =>
		deckFieldsOf(data, await resources.tableStyles(reader, data));
	let version: DeckVersion | undefined;
	const discard = (): void => {
		version?.discard();
		resources.release();
	};
	try {
		const next = await readVersion({
			handler,
			open,
			before,
			bytes,
			steps,
			load: host.load(),
			resolve: resources.resolve,
		});
		version = next;
		const was = await fieldsOf(next.handler, next.before);
		const now = await fieldsOf(next.handler, next.next);
		const fields = versionFields(next, was, now, open);
		return {
			...fields,
			open,
			next: next.next,
			install() {
				const { urls, created } = resources.media(next.handler);
				next.install();
				host.install({
					...fields,
					handler: next.handler,
					data: next.next.data,
					mediaUrls: urls,
					blobUrls: created,
				});
				resources.release(next.handler);
				handler.dispose();
			},
			discard,
		};
	} catch (error) {
		discard();
		throw error;
	}
}

/**
 * Audience window: gets the presenter's changed deck ready while the slide on screen stays, and
 * gives the function that shows it. A deck that is not shown has to be discarded.
 */
export async function prepareAudienceDeck(
	host: LiveDeckHost,
	bytes: Uint8Array,
): Promise<PreparedAudienceDeck> {
	const handler = host.handler();
	if (!handler) throw new Error('The audience window has no presentation yet');
	const update = await readDeckUpdate(host, handler, await host.serialize(), bytes);
	const show = (): void => {
		if (host.handler() === handler) update.install();
		// Another deck took its place meanwhile, which this one says nothing about.
		else update.discard();
	};
	return Object.assign(show, { discard: update.discard });
}
