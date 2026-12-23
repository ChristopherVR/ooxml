/**
 * One batch at work: the deck it edits, loaded from the session's saved presentation, and the data
 * attached to its parts. Nothing reaches the session before `finish` returns the new file.
 */
import { openZip } from '../../../../opc/zip-limits';
import { preservedOfficeExtension } from '../../../../opc/vba-edit-apply';
import { PptxHandler } from '../../../core/PptxHandler';
import type { PptxData, PptxElement, PptxSlide } from '../../../index';
import { arrayBufferOf, saveDeckBytes } from '../../execution';
import { PRESENTATION_PART, readSlideParts, type SlidePart } from '../../package/part-owner';
import { PowerPointApiError } from '../errors';
import type { ObjectModelLimits } from '../limits';
import { AttachedData, type DataOwner, type OwnerLookup } from './attached-data';
import type { SessionIds } from './session-ids';
import { nextShapeId, repairShapeIds, shapeIdsIn } from './shape-ids';

interface LoadedDeck {
	data: PptxData;
	attached: AttachedData;
	/** Slides by the key the session gave them. One the batch added gets its key when it is named. */
	keys: Map<PptxSlide, string>;
	/** `p:sldId/@id` of the slides the file has, by their key. */
	ids: ReadonlyMap<string, string>;
	/** The slides, layouts and masters whose shapes a call has looked into. */
	prepared: Set<string>;
	/** Shapes got ids the file does not have yet. */
	repaired: boolean;
}

/** Slides without an id of their own cannot be told apart by a script, nor be saved safely. */
function checkSlideIds(parts: readonly SlidePart[], slides: number): void {
	const ids = new Set(parts.map(({ id }) => id));
	if (parts.length !== slides || ids.size !== slides || ids.has(''))
		throw new PowerPointApiError(
			'InvalidOperation',
			'The presentation lists slides twice, without an id or that it does not have',
		);
}

const limitExceeded = (message: string) => new PowerPointApiError('LimitExceeded', message);

/** Finds the part of an owner among the slides of a file and their keys. */
function ownerLookup(slideKeys: readonly string[], parts: readonly SlidePart[]): OwnerLookup {
	const partByKey = new Map(slideKeys.map((key, index) => [key, parts[index]?.part]));
	return ({ kind, key, shapeId }) => {
		const part =
			kind === 'presentation' ? PRESENTATION_PART : kind === 'part' ? key : partByKey.get(key);
		return part === undefined ? undefined : { part, shapeId };
	};
}

export class DeckTransaction {
	readonly #original: Uint8Array;
	#bytes: Uint8Array;
	#deck: LoadedDeck | undefined;
	#slideKeys: readonly string[] | undefined;
	#firstKeys: readonly string[] | undefined;
	#edited = false;
	#changed = false;
	#loadedValues = 0;
	#createdCells = 0;
	#saves = 0;
	#exported = 0;
	/** Where ids were repaired; once each, as a kind of shape may not keep its id. */
	readonly #repairedParts = new Set<string>();
	readonly #deliveries: (() => void)[] = [];
	readonly #rollbacks: (() => void)[] = [];

	/** `slideKeys` are those of the slides of `bytes`, in order, when a batch has read it before. */
	constructor(
		bytes: Uint8Array,
		slideKeys: readonly string[] | undefined,
		private readonly ids: SessionIds,
		private readonly limits: ObjectModelLimits,
	) {
		this.#original = bytes;
		this.#bytes = bytes;
		this.#slideKeys = slideKeys;
		this.#firstKeys = slideKeys;
	}

	/** The keys of the slides the batch started from; undefined when it did not look. */
	get firstKeys(): readonly string[] | undefined {
		return this.#firstKeys;
	}

	/** The keys of the slides in the file as it is now. */
	get slideKeys(): readonly string[] | undefined {
		return this.#slideKeys;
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

	countValue(count = 1): void {
		this.#loadedValues += count;
		if (this.#loadedValues > this.limits.loadedValues)
			throw limitExceeded(`One batch may read ${this.limits.loadedValues} values`);
	}

	countCreatedCells(count: number): void {
		this.#createdCells += count;
		if (this.#createdCells > this.limits.createdCells)
			throw limitExceeded(`One batch may create ${this.limits.createdCells} table cells`);
	}

	/** Counts writing the whole file: saving the deck, copying slides into it or exporting one. */
	countSave(): void {
		if (++this.#saves > this.limits.saves)
			throw limitExceeded(`One batch may save its changes ${this.limits.saves} times`);
	}

	/** Counts the characters of a presentation handed to the script as Base64. */
	countExported(characters: number): void {
		this.#exported += characters;
		const { packageLength, batchPackageLength } = this.limits;
		if (characters > packageLength || this.#exported > batchPackageLength)
			throw limitExceeded(
				`An exported presentation may have ${packageLength} characters, those of one batch ${batchPackageLength}`,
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
		checkSlideIds(parts, data.slides.length);
		const slideKeys = this.#slideKeys ?? parts.map(() => this.ids.nextSlideKey());
		if (slideKeys.length !== parts.length) throw new Error('The save did not keep every slide');
		this.#slideKeys = slideKeys;
		this.#firstKeys ??= slideKeys;
		this.#deck = {
			data,
			attached: new AttachedData(zip, ownerLookup(slideKeys, parts), this.ids),
			keys: new Map(data.slides.map((slide, index) => [slide, slideKeys[index]!])),
			ids: new Map(parts.map(({ id }, index) => [slideKeys[index]!, id])),
			prepared: new Set(),
			repaired: false,
		};
		return this.#deck;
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
		if (deck.prepared.has(key)) return;
		deck.prepared.add(key);
		const repaired = repairShapeIds(elements, this.ids.firstRepairedId(key, nextShapeId(elements)));
		const saved = kind !== 'slide' || deck.ids.has(key);
		if (repaired && saved && !this.#repairedParts.has(key)) {
			this.#repairedParts.add(key);
			deck.repaired = true;
		}
		this.ids.reserveShapeIds(key, nextShapeId(elements));
	}

	/** Lets go of the data attached to shapes that are being deleted. */
	async forgetShapes(owner: DataOwner, elements: readonly PptxElement[]): Promise<void> {
		const { attached } = await this.#load();
		for (const shapeId of shapeIdsIn(elements)) attached.forgetTags({ ...owner, shapeId });
	}

	/** An id for a new shape, which no shape of the owner had before in this session. */
	async newShapeId(owner: DataOwner, elements: readonly PptxElement[]): Promise<number> {
		await this.prepareShapes(owner, elements);
		return this.ids.takeShapeId(owner.key, nextShapeId(elements));
	}

	/** The name a slide keeps for the whole session, whatever happens to its id, part or place. */
	async slideKey(slide: PptxSlide): Promise<string> {
		return this.#keyOf(await this.#load(), slide);
	}

	#keyOf({ keys }: LoadedDeck, slide: PptxSlide): string {
		let key = keys.get(slide);
		if (key === undefined) {
			key = this.ids.nextSlideKey();
			keys.set(slide, key);
		}
		return key;
	}

	async slideByKey(key: string): Promise<PptxSlide | undefined> {
		const { data, keys } = await this.#load();
		return data.slides.find((slide) => keys.get(slide) === key);
	}

	/** The id a script sees. A slide the batch added gets its id by being saved. */
	async slideId(slide: PptxSlide): Promise<string> {
		const key = await this.slideKey(slide);
		if (!(await this.#load()).ids.has(key)) await this.flush();
		const id = (await this.#load()).ids.get(key);
		if (id === undefined) throw new Error('The save did not keep every slide');
		return id;
	}

	/** The key of the slide with that id in the presentation as it is now. */
	async slideKeyOfId(id: string): Promise<string | undefined> {
		const { data, keys, ids } = await this.#load();
		return data.slides.map((slide) => keys.get(slide)).find((key) => key && ids.get(key) === id);
	}

	/** The working file with every change so far, as the start of the rest of the batch. */
	async flush(): Promise<Uint8Array> {
		const deck = this.#deck;
		if (!deck || !(this.#edited || deck.attached.dirty)) return this.#bytes;
		this.countSave();
		let bytes = this.#edited
			? await saveDeckBytes({ pptxData: deck.data }, this.#bytes)
			: this.#bytes;
		const zip = await openZip(bytes);
		const parts = await readSlideParts(zip);
		if (parts.length !== deck.data.slides.length)
			throw new Error('The save did not keep every slide');
		const slideKeys = deck.data.slides.map((slide) => this.#keyOf(deck, slide));
		if (deck.attached.dirty) {
			await deck.attached.writeTo(zip, ownerLookup(slideKeys, parts));
			bytes = await zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
		}
		this.replaceBytes(bytes);
		this.#slideKeys = slideKeys;
		return bytes;
	}

	/** Goes on with a file that slides were copied into: `count` of them, from position `at`. */
	insertedSlides(bytes: Uint8Array, at: number, count: number): void {
		const added = Array.from({ length: count }, () => this.ids.nextSlideKey());
		const keys = this.#slideKeys;
		this.#slideKeys = keys && [...keys.slice(0, at), ...added, ...keys.slice(at)];
		this.replaceBytes(bytes);
	}

	/** Goes on with another file that has the same slides. */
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
