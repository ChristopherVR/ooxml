/**
 * collaboration-room-values.ts: who put a link to a program, a macro or a file into the room.
 *
 * A save keeps what the person at this page made, and leaves out what came from the others
 * (`core/core/runtime/shared-content-guard`). The room itself does not say who wrote a value, so
 * this page notes each one the first time it meets it: read from the room it is someone else's,
 * about to be written while the room does not have it, it is this page's own. The record goes with
 * the open deck from room to room. A room opened again after a reload, or in a second tab, counts
 * as someone else's; the save then says what it left out.
 */
import type { PptxSlide } from 'ooxml-core/pptx';

import { sharedWeakMap } from '../../../opc/shared-state';
import { actingFacts } from '../../core/core/runtime/acting-content';
import type { ElementCopySource } from '../../core/carried/copy-source';
import {
	type AddLayout,
	originsOf,
	shareModel,
	type SharedParts,
	type ValueOrigins,
} from '../../core/utils/shared-model';
import { type DeckParts, noDeckParts, roomParts } from './collaboration-parts';
import { decodeDelta, type DeltaOp } from './collaboration-text-codec';

interface Facts {
	readonly local: Set<string>;
	readonly foreign: Set<string>;
	/** Slides looked at already. An edit puts a new object in the place of a slide. */
	readonly noted: WeakSet<object>;
	/** The rooms the deck is or was in. A room that was left does not have to be kept for this. */
	readonly rooms: Set<WeakRef<object>>;
	readonly parts: DeckParts;
}

const noFacts = (): Facts => ({
	local: new Set(),
	foreign: new Set(),
	noted: new WeakSet(),
	rooms: new Set(),
	parts: noDeckParts(),
});

/**
 * The record of one open deck on this page, for every room the deck is shared in while it is open.
 * The slides carry it (`shareModel`), so a deck that leaves a room takes it to the next one.
 */
export class RoomValues implements ValueOrigins {
	private facts = noFacts();

	/** @param readRoom - Pass every slide a room has now to {@link received}. */
	constructor(private readonly readRoom: (ydoc: object, values: RoomValues) => void) {}

	/** The rooms the deck is or was in, as far as this page still has them. */
	rooms(): object[] {
		return [...this.facts.rooms].flatMap((room) => room.deref() ?? []);
	}

	enter(ydoc: object): void {
		if (!this.rooms().includes(ydoc)) {
			this.facts.rooms.add(new WeakRef(ydoc));
		}
	}

	/** Go on with the record of the deck that is shown in this room; what that one knows counts. */
	continueWith(deck: RoomValues): void {
		const [mine, known] = [this.facts, deck.facts];
		if (mine === known) return;
		for (const fact of mine.local) if (!known.foreign.has(fact)) known.local.add(fact);
		for (const fact of mine.foreign) if (!known.local.has(fact)) known.foreign.add(fact);
		for (const room of mine.rooms) known.rooms.add(room);
		for (const [part, manifest] of mine.parts.manifests) known.parts.manifests.set(part, manifest);
		for (const [digest, bundle] of mine.parts.bundles) known.parts.bundles.set(digest, bundle);
		for (const [tag, layouts] of mine.parts.layouts) known.parts.layouts.set(tag, layouts);
		this.facts = known;
	}

	/** The parts of its elements that the deck knows. */
	get parts(): DeckParts {
		return this.facts.parts;
	}

	async complete(
		slides: readonly PptxSlide[],
		source: ElementCopySource | undefined,
		forEveryone: boolean,
		addLayout: AddLayout,
	): Promise<SharedParts> {
		const { completeSharedSlides } = await import('./collaboration-parts-work');
		return completeSharedSlides(
			this.parts,
			this.rooms().map(roomParts),
			slides,
			source,
			forEveryone,
			addLayout,
		);
	}

	/** Another file was opened in the room. */
	startOver(ydoc: object): void {
		this.facts = noFacts();
		this.enter(ydoc);
	}

	received(slide: PptxSlide): void {
		const { local, foreign, noted } = this.facts;
		for (const fact of actingFacts(slide)) if (!local.has(fact)) foreign.add(fact);
		noted.add(shareModel(slide, this));
	}

	/** Call before the room gets `slides`. */
	publishing(slides: readonly PptxSlide[]): void {
		for (const slide of slides) {
			if (this.facts.noted.has(slide)) continue;
			actingFacts(slide).forEach((fact) => this.isLocal(fact));
			this.facts.noted.add(shareModel(slide, this));
		}
	}

	/** Call before the room gets `delta`, text of an editor that is still open. */
	typing(delta: readonly DeltaOp[]): void {
		const linked = delta.filter(({ attributes = {} }) =>
			Object.entries(attributes).some(
				([key, value]) => key.startsWith('eq') || /hyperlink|hlink/iu.test(String(value)),
			),
		);
		if (linked.length === 0) return;
		actingFacts({ textSegments: decodeDelta(linked) }).forEach((fact) => this.isLocal(fact));
	}

	isLocal(fact: string): boolean {
		const { local, foreign } = this.facts;
		if (local.has(fact)) return true;
		if (foreign.has(fact)) return false;
		try {
			for (const ydoc of this.rooms()) this.readRoom(ydoc, this);
		} catch {
			return false;
		}
		if (foreign.has(fact)) return false;
		local.add(fact);
		return true;
	}
}

const records = sharedWeakMap<object, RoomValues>('pptx.roomValues.v2');

/** The record that is used in the room of `ydoc`. */
export function roomValues(
	ydoc: object,
	readRoom: (ydoc: object, values: RoomValues) => void,
): RoomValues {
	let values = records.get(ydoc);
	if (!values) {
		records.set(ydoc, (values = new RoomValues(readRoom)));
		values.enter(ydoc);
	}
	return values;
}

/** The record the shown deck brings from a room it was in before, if it was in one. */
export function valuesOfDeck(slides: readonly PptxSlide[]): RoomValues | undefined {
	const origins = originsOf(slides);
	return origins && 'continueWith' in origins ? (origins as RoomValues) : undefined;
}
