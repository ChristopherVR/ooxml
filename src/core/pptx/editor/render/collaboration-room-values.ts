/**
 * collaboration-room-values.ts: who put a link to a program, a macro or a file into the room.
 *
 * A save keeps what the person at this page made, and leaves out what came from the others
 * (`core/core/runtime/shared-content-guard`). The room itself does not say who wrote a value, so
 * this page notes each one the first time it meets it: read from the room it is someone else's,
 * about to be written while the room does not have it, it is this page's own. A room opened
 * again after a reload counts as someone else's; the save then says what it left out.
 */
import type { PptxSlide } from 'ooxml-core/pptx';

import { sharedWeakMap } from '../../../opc/shared-state';
import { actingFacts } from '../../core/core/runtime/acting-content';
import { shareModel, type ValueOrigins } from '../../core/utils/shared-model';
import { decodeDelta, type DeltaOp } from './collaboration-text-codec';

export class RoomValues implements ValueOrigins {
	private readonly local = new Set<string>();
	private readonly foreign = new Set<string>();
	/** Slides looked at already. An edit puts a new object in the place of a slide. */
	private readonly noted = new WeakSet<object>();

	/** @param readRoom - Pass every slide the room has now to {@link received}. */
	constructor(private readonly readRoom: () => void) {}

	received(slide: PptxSlide): void {
		for (const fact of actingFacts(slide)) if (!this.local.has(fact)) this.foreign.add(fact);
		this.noted.add(shareModel(slide, this));
	}

	/** Call before the room gets `slides`. */
	publishing(slides: readonly PptxSlide[]): void {
		for (const slide of slides) {
			if (this.noted.has(slide)) continue;
			actingFacts(slide).forEach((fact) => this.isLocal(fact));
			this.noted.add(shareModel(slide, this));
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
		if (this.local.has(fact)) return true;
		if (this.foreign.has(fact)) return false;
		try {
			this.readRoom();
		} catch {
			return false;
		}
		if (this.foreign.has(fact)) return false;
		this.local.add(fact);
		return true;
	}
}

const rooms = sharedWeakMap<object, RoomValues>('pptx.roomValues.v1');

/** The one record of `ydoc`; `readRoom` is used by the first call only. */
export function roomValues(ydoc: object, readRoom: (values: RoomValues) => void): RoomValues {
	let values = rooms.get(ydoc);
	if (!values) {
		const created: RoomValues = new RoomValues(() => readRoom(created));
		rooms.set(ydoc, (values = created));
	}
	return values;
}
