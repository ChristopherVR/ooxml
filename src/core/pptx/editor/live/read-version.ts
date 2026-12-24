/**
 * Reading a newer version of the open file, up to the point where the editor can show it at once.
 *
 * Everything that takes time happens here and changes nothing: the version is read by a handler of
 * its own, next to the open deck, and what undo steps need from the package that goes is copied.
 * The editor then puts {@link DeckVersion.shown} on screen, brings its undo steps along with
 * {@link DeckVersion.rewrite} and calls {@link DeckVersion.install}, all in one task.
 *
 * @module editor/live/read-version
 */
import { PptxHandler } from 'ooxml-core/pptx';
import type {
	ElementCopySource,
	PptxData,
	PptxElement,
	PptxHandlerLoadOptions,
	PptxSlide,
} from 'ooxml-core/pptx';

import { deepEqual } from '../../../opc/model-equality';
import { PACKAGE_IMAGE_CONTENT_TYPES } from '../../../opc/package-image';
import { pictureUrl } from '../../../opc/picture-url';
import { buildSaveSlides, type TemplateElementMap } from '../render/template-editing';
import { identifySaved, identifyVersion, type IdentifiedDeck } from './deck-identity';
import { createVersionRewrite, type VersionRewrite } from './version-rewrite';

/** The slides of the editor, on screen or in an undo step. */
export interface DeckState {
	readonly slides: readonly PptxSlide[];
	readonly templates: Readonly<TemplateElementMap>;
}

/** A version of the file as it was read, to compare the next one with. */
export interface ReadDeck {
	readonly deck: IdentifiedDeck;
	/** The rest of it. */
	readonly data: PptxData;
}

export interface VersionInput {
	/** The handler of the open deck. */
	readonly handler: PptxHandler;
	readonly open: DeckState;
	/** What a save of the open deck writes, or the version it shows when nothing was edited since. */
	readonly before: Uint8Array | ReadDeck;
	readonly bytes: Uint8Array;
	/** The undo and redo steps. */
	readonly steps: Iterable<DeckState>;
	readonly load: Pick<PptxHandlerLoadOptions, 'allowExternalImages' | 'limits'>;
	/** Loads the pictures of the slides as the viewer does for a deck it opens. */
	readonly resolve: (handler: PptxHandler, slides: PptxSlide[]) => Promise<PptxSlide[]>;
}

export interface DeckVersion {
	readonly handler: PptxHandler;
	/** The version, and the open deck as a save would have written it. */
	readonly next: ReadDeck;
	readonly before: ReadDeck;
	/** What the editor shows now. */
	readonly shown: { readonly slides: PptxSlide[]; readonly templates: TemplateElementMap };
	readonly rewrite: Pick<VersionRewrite, 'slides' | 'templates' | 'value'>;
	/** The editor shows the version: its handler goes on with the deck. */
	install(): void;
	/** The version is not shown after all. */
	discard(): void;
}

/** The version cannot be shown as changes of the open deck; it can still be opened. */
export class VersionNotComparableError extends Error {
	constructor() {
		super('The open presentation cannot be compared with its stored version');
		this.name = 'VersionNotComparableError';
	}
}

/** A deck with many undo steps does not hold up typing and drawing for longer. */
const SLICE_MS = 20;

const bufferOf = (bytes: Uint8Array): ArrayBuffer => bytes.slice().buffer as ArrayBuffer;

/** The elements of the undo steps that only the package before has, as elements of the new one. */
class Adoption {
	readonly #known = new Map<string, { from: PptxElement; to: PptxElement | null }[]>();

	constructor(
		private readonly handler: PptxHandler,
		private readonly source: ElementCopySource,
	) {}

	/** The steps are copies of each other, so the same element is met many times. */
	readonly find = (element: PptxElement): PptxElement | null | undefined =>
		this.#known.get(element.id)?.find(({ from }) => from === element || deepEqual(from, element))
			?.to;

	async add(elements: readonly PptxElement[]): Promise<void> {
		for (const element of elements) {
			if (this.find(element) !== undefined) continue;
			const { elements: adopted } = await this.handler.adoptElements([element], this.source);
			const known = this.#known.get(element.id);
			const entry = { from: element, to: adopted[0] ?? null };
			if (known) known.push(entry);
			else this.#known.set(element.id, [entry]);
		}
	}
}

/** The background pictures of slides that only undo steps have, as data. */
async function readBackgrounds(
	steps: readonly DeckState[],
	isKnown: (id: string) => boolean,
	source: ElementCopySource,
): Promise<ReadonlyMap<string, string>> {
	const urls = new Map<string, string>();
	for (const { slides } of steps) {
		for (const { id, backgroundImagePath: part } of slides) {
			if (part === undefined || urls.has(part) || isKnown(id)) continue;
			const entry = Object.hasOwn(source.files, part) ? source.files[part] : undefined;
			const type = PACKAGE_IMAGE_CONTENT_TYPES[part.slice(part.lastIndexOf('.') + 1).toLowerCase()];
			if (entry && type) urls.set(part, pictureUrl(await entry.async('uint8array'), type, null));
		}
	}
	return urls;
}

/** Reads the version `input.bytes`. Throws {@link VersionNotComparableError} when it has to be opened. */
export async function readVersion(input: VersionInput): Promise<DeckVersion> {
	const { handler, open, bytes, load, resolve } = input;
	const source = handler.copySource();
	if (!source) throw new VersionNotComparableError();
	const opened: PptxHandler[] = [];
	const read = async (content: Uint8Array, like: PptxHandler): Promise<PptxData> => {
		const reader = new PptxHandler();
		opened.push(reader);
		reader.sharePictures(like);
		const data = await reader.load(bufferOf(content), load);
		return { ...data, slides: await resolve(reader, data.slides) };
	};
	try {
		const nextData = await read(bytes, handler);
		const nextHandler = opened[0]!;
		let before: ReadDeck;
		if (input.before instanceof Uint8Array) {
			const data = await read(input.before, nextHandler);
			const deck = identifySaved(data.slides, open.slides, open.templates);
			if (!deck) throw new VersionNotComparableError();
			before = { deck, data };
		} else before = input.before;
		const next: ReadDeck = { deck: identifyVersion(nextData.slides, before.deck), data: nextData };

		const adoption = new Adoption(nextHandler, source);
		const steps = [...input.steps];
		const known = new Set([...before.deck.slides, ...next.deck.slides].map(({ id }) => id));
		const backgrounds = await readBackgrounds(steps, (id) => known.has(id), source);
		const rewrite = createVersionRewrite({
			before: before.deck,
			next: next.deck,
			open: { slides: open.slides, templates: open.templates as TemplateElementMap },
			isPart: (name) => Object.hasOwn(source.files, name),
			adopted: adoption.find,
			background: (part) => backgrounds.get(part),
		});
		let since = Date.now();
		for (const step of [open, ...steps]) {
			rewrite.slides(step.slides, step !== open);
			rewrite.templates(step.templates, step !== open);
			if (Date.now() - since < SLICE_MS) continue;
			await new Promise((resume) => setTimeout(resume));
			since = Date.now();
		}
		await adoption.add(rewrite.strays);
		const shown = {
			slides: rewrite.slides(open.slides),
			templates: rewrite.templates(open.templates),
		};
		for (const reader of opened) if (reader !== nextHandler) reader.dispose();
		return {
			handler: nextHandler,
			next,
			before,
			shown,
			rewrite,
			install() {
				nextHandler.continueInVersion(
					handler,
					next.deck.parts,
					buildSaveSlides(shown.slides, shown.templates),
				);
			},
			discard: () => nextHandler.dispose(),
		};
	} catch (error) {
		for (const reader of opened) reader.dispose();
		throw error;
	}
}
