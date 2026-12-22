/**
 * One batch at work: the deck it edits, loaded from the session's saved presentation, and the data
 * attached to its parts. Nothing reaches the session before `finish` returns the new file.
 */
import { openZip } from '../../../../opc/zip-limits';
import { preservedOfficeExtension } from '../../../../opc/vba-edit-apply';
import { PptxHandler } from '../../../index';
import type { PptxData, PptxElement, PptxSlide } from '../../../index';
import { arrayBufferOf, saveDeckBytes } from '../../execution';
import { PRESENTATION_PART, readSlideParts, type PartOwner } from '../../package/part-owner';
import { PowerPointApiError } from '../errors';
import type { ObjectModelLimits } from '../limits';
import { AttachedData, type DataOwner, type OwnerLookup } from './attached-data';
import { nextShapeId, repairShapeIds, shapeIdsIn } from './shape-ids';

interface LoadedDeck {
	data: PptxData;
	attached: AttachedData;
	/** Slides by their key: `p:sldId/@id`, or a provisional one until the slide is saved. */
	keys: Map<PptxSlide, string>;
	/** The next free shape id of each slide, layout or master a call has looked into. */
	nextShapeIds: Map<string, number>;
	/** Shapes got ids the file does not have yet. */
	repaired: boolean;
}

const isProvisional = (key: string) => key.startsWith('new-');

export class DeckTransaction {
	readonly #original: Uint8Array;
	#bytes: Uint8Array;
	#deck: LoadedDeck | undefined;
	#edited = false;
	#changed = false;
	#loadedValues = 0;
	#provisional = 0;
	/** Where ids were repaired; once each, as a kind of shape may not keep its id. */
	readonly #repairedParts = new Set<string>();
	/** Provisional slide keys and the ids their slides were saved with. */
	readonly aliases: Map<string, string>;
	readonly #deliveries: (() => void)[] = [];
	readonly #rollbacks: (() => void)[] = [];

	constructor(
		bytes: Uint8Array,
		aliases: ReadonlyMap<string, string>,
		private readonly limits: ObjectModelLimits,
	) {
		this.#original = bytes;
		this.#bytes = bytes;
		this.aliases = new Map(aliases);
	}

	/** Runs once the whole batch has succeeded: hands results to the script's objects. */
	deliver(run: () => void): void {
		this.#deliveries.push(run);
	}

	/** Runs when the batch fails. */
	onFailure(run: () => void): void {
		this.#rollbacks.push(run);
	}

	succeed(): void {
		for (const run of this.#deliveries) run();
	}

	fail(): void {
		for (const run of this.#rollbacks.reverse()) run();
	}

	countValue(): void {
		if (++this.#loadedValues > this.limits.loadedValues)
			throw new PowerPointApiError(
				'LimitExceeded',
				`One batch may read ${this.limits.loadedValues} values`,
			);
	}

	async deck(): Promise<PptxData> {
		return (await this.#load()).data;
	}

	/** The deck to change: it is saved when the batch ends. */
	async edit(): Promise<PptxData> {
		const { data } = await this.#load();
		this.#edited = true;
		this.#changed = true;
		return data;
	}

	async #load(): Promise<LoadedDeck> {
		if (this.#deck) return this.#deck;
		const zip = await openZip(this.#bytes);
		const handler = new PptxHandler();
		let data: PptxData;
		try {
			data = await handler.load(arrayBufferOf(this.#bytes));
		} finally {
			handler.dispose();
		}
		const parts = await readSlideParts(zip);
		const idByPart = new Map(parts.map(({ id, part }) => [part, id]));
		const keys = new Map(
			data.slides.map((slide, index) => [
				slide,
				idByPart.get(slide.id) ?? parts[index]?.id ?? slide.id,
			]),
		);
		const partByKey = new Map(parts.map(({ id, part }) => [id, part]));
		const attached = new AttachedData(zip, (owner) => this.#locate(owner, partByKey));
		this.#deck = { data, attached, keys, nextShapeIds: new Map(), repaired: false };
		return this.#deck;
	}

	#resolve(key: string): string {
		return this.aliases.get(key) ?? key;
	}

	#locate(owner: DataOwner, partByKey: ReadonlyMap<string, string>): PartOwner | undefined {
		const part =
			owner.kind === 'presentation'
				? PRESENTATION_PART
				: owner.kind === 'part'
					? owner.key
					: partByKey.get(this.#resolve(owner.key));
		return part === undefined ? undefined : { part, shapeId: owner.shapeId };
	}

	/** Tags and custom XML. Shapes that share an id are told apart in the file first. */
	async attached(): Promise<AttachedData> {
		const { attached, repaired } = await this.#load();
		if (!repaired) return attached;
		this.#edited = true;
		await this.flush();
		return (await this.#load()).attached;
	}

	/** The attached data to change. */
	async editAttached(): Promise<AttachedData> {
		const attached = await this.attached();
		this.#changed = true;
		return attached;
	}

	/** Readies the shapes of a slide, layout or master for being named by id. */
	async prepareShapes({ kind, key }: DataOwner, elements: readonly PptxElement[]): Promise<void> {
		const deck = await this.#load();
		const id = kind === 'slide' ? this.#resolve(key) : key;
		if (deck.nextShapeIds.has(id)) return;
		if (repairShapeIds(elements) && !isProvisional(id) && !this.#repairedParts.has(id)) {
			this.#repairedParts.add(id);
			deck.repaired = true;
		}
		deck.nextShapeIds.set(id, nextShapeId(elements));
	}

	/** Lets go of the data attached to shapes that are being deleted. */
	async forgetShapes(owner: DataOwner, elements: readonly PptxElement[]): Promise<void> {
		const { attached } = await this.#load();
		for (const shapeId of shapeIdsIn(elements)) attached.forgetTags({ ...owner, shapeId });
	}

	/** An id for a new shape. One a deleted shape had is not given again within a batch. */
	async newShapeId(owner: DataOwner, elements: readonly PptxElement[]): Promise<number> {
		await this.prepareShapes(owner, elements);
		const { nextShapeIds } = await this.#load();
		const key = owner.kind === 'slide' ? this.#resolve(owner.key) : owner.key;
		const id = Math.max(nextShapeIds.get(key) ?? 0, nextShapeId(elements));
		nextShapeIds.set(key, id + 1);
		return id;
	}

	async slideKey(slide: PptxSlide): Promise<string> {
		const { keys } = await this.#load();
		let key = keys.get(slide);
		if (key === undefined) {
			key = `new-${this.aliases.size}-${++this.#provisional}`;
			keys.set(slide, key);
		}
		return key;
	}

	async slideByKey(key: string): Promise<PptxSlide | undefined> {
		const { data, keys } = await this.#load();
		const id = this.#resolve(key);
		return data.slides.find((slide) => keys.get(slide) === id);
	}

	/** The id a script sees. A slide the batch added gets its id by being saved. */
	async slideId(slide: PptxSlide): Promise<string> {
		const key = await this.slideKey(slide);
		if (isProvisional(key) && !this.aliases.has(key)) await this.flush();
		return this.#resolve(key);
	}

	/** The working file with every change so far, as the start of the rest of the batch. */
	async flush(): Promise<Uint8Array> {
		const deck = this.#deck;
		if (!deck || !(this.#edited || deck.attached.dirty)) return this.#bytes;
		let bytes = this.#edited
			? await saveDeckBytes({ pptxData: deck.data }, this.#bytes)
			: this.#bytes;
		const zip = await openZip(bytes);
		const parts = await readSlideParts(zip);
		if (parts.length !== deck.data.slides.length)
			throw new Error('The save did not keep every slide');
		deck.data.slides.forEach((slide, index) => {
			const key = deck.keys.get(slide);
			const id = parts[index]?.id;
			if (key !== undefined && isProvisional(key) && id !== undefined) this.aliases.set(key, id);
		});
		if (deck.attached.dirty) {
			const partByKey = new Map(parts.map(({ id, part }) => [id, part]));
			const lookup: OwnerLookup = (owner) => this.#locate(owner, partByKey);
			await deck.attached.writeTo(zip, lookup);
			bytes = await zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
		}
		this.replaceBytes(bytes);
		return bytes;
	}

	/** Goes on with another file, such as one that slides were copied into. */
	replaceBytes(bytes: Uint8Array): void {
		this.#bytes = bytes;
		this.#deck = undefined;
		this.#edited = false;
	}

	markChanged(): void {
		this.#changed = true;
	}

	/** The new file, or undefined when the batch only read. */
	async finish(): Promise<Uint8Array | undefined> {
		if (!this.#changed) return undefined;
		const bytes = await this.flush();
		if (bytes === this.#original) return undefined;
		// A script edits content: macros, signatures and custom ribbons stay as they are.
		await preservedOfficeExtension(this.#original, bytes);
		return bytes;
	}
}
