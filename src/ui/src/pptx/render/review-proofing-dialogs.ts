/** The proofing dialogs over a deck; loaded by `review-proofing` when a command runs. */
import type { PptxSlide } from 'ooxml-core/pptx';
import type { ProofingProviders } from 'ooxml-core/embedding';
import {
	openSpelling,
	openThesaurus,
	openTranslate,
	type ProofingSource,
	type SpellingDocument,
	type SpellingSpot,
} from '../../proofing';
import { applyFindReplacements } from './find-replace';
import type { FindResult } from './find-replace';
import {
	findSlideTextTargets,
	isFindBreak,
	type FindTextTarget,
} from 'ooxml-core/pptx/editor/render/find-replace';
import { inlineCheckerOf } from './inline-proofing-owners';
import type { InlineSelection } from './inline-symbol';
import type { ReviewCommentsHost } from './review-comment-commands';

export interface ReviewProofingDialogInput {
	readonly providers: ProofingProviders;
	readonly host: () => ReviewCommentsHost | null | undefined;
	readonly editable: boolean;
	readonly selection: InlineSelection | undefined;
	readonly locale: string;
	readonly origin: Element;
}

/** One text object of a slide: its text, and where its characters come from. */
interface DeckText {
	/** Names the object across edits of the deck. */
	readonly key: string;
	readonly slideIndex: number;
	readonly text: string;
	readonly target: Omit<FindTextTarget, 'runs'>;
	/** Each run's place in `text`. */
	readonly runs: readonly { index: number; start: number; end: number }[];
}

/** Slide text and notes; chart titles that only their source can change are left out. */
function slideTexts(slide: PptxSlide, slideIndex: number): DeckText[] {
	return [...findSlideTextTargets(slide, true)]
		.filter(({ readOnly }) => !readOnly)
		.map(({ runs, ...target }) => {
			let text = '';
			const places: { index: number; start: number; end: number }[] = [];
			runs.forEach((run, index) => {
				const start = text.length;
				text += isFindBreak(run) ? '\n' : run.text;
				if (!isFindBreak(run)) places.push({ index, start, end: text.length });
			});
			return {
				key: JSON.stringify([slide.id, target]),
				slideIndex,
				text,
				target,
				runs: places,
			};
		});
}

/** The deck's text objects, the current slide first. */
class DeckSpelling implements SpellingDocument {
	/** The object each number stands for. */
	readonly #keys: string[] = [];
	#texts = new Map<string, DeckText>();
	/** The slides `#texts` was read from. */
	#read: readonly PptxSlide[] | undefined;
	/** The slides last written, and the ones the host still shows until its state catches up. */
	#written: { slides: readonly PptxSlide[]; over: readonly PptxSlide[] } | undefined;

	constructor(
		private readonly host: ReviewProofingDialogInput['host'],
		readonly canEdit: boolean,
	) {
		const first = Math.max(0, host()?.currentSlide() ?? 0);
		this.#sync();
		const slideOf = (key: string) => this.#texts.get(key)?.slideIndex ?? 0;
		const before = this.#keys.filter((key) => slideOf(key) < first);
		this.#keys.splice(0, this.#keys.length, ...this.#keys.slice(before.length), ...before);
	}

	/** Reads the deck again after an edit, by this dialog or by someone else. */
	#sync(): readonly PptxSlide[] {
		const live = this.host()?.deck?.slides() ?? [];
		if (live !== this.#written?.over) this.#written = undefined;
		const slides = this.#written?.slides ?? live;
		if (slides !== this.#read) {
			this.#read = slides;
			const known = new Set(this.#keys);
			this.#texts = new Map(slides.flatMap(slideTexts).map((text) => [text.key, text]));
			for (const key of this.#texts.keys()) if (!known.has(key)) this.#keys.push(key);
		}
		return slides;
	}

	#text(piece: number): DeckText | undefined {
		this.#sync();
		return this.#texts.get(this.#keys[piece] ?? '');
	}

	get size(): number {
		this.#sync();
		return this.#keys.length;
	}
	text(piece: number): string | undefined {
		return this.#text(piece)?.text;
	}

	reveal({ piece }: SpellingSpot): void {
		const text = this.#text(piece);
		if (text) this.host()?.goToSlide(text.slideIndex);
	}

	replace(spots: readonly SpellingSpot[], value: string): boolean {
		const deck = this.host()?.deck;
		if (!deck) return false;
		const slides = this.#sync();
		const matches = spots.flatMap((spot) => this.#match(spot));
		const result = applyFindReplacements(slides, matches, value);
		if (!result.replacements) return false;
		this.#written = { slides: result.slides, over: deck.slides() };
		deck.commit(result.slides);
		return true;
	}

	#match({ piece, start, end }: SpellingSpot): FindResult[] {
		const text = this.#text(piece);
		const run = text?.runs.find((place) => start >= place.start && start < place.end);
		if (!text || !run) return [];
		return [
			{
				...text.target,
				slideIndex: text.slideIndex,
				segmentIndex: run.index,
				startOffset: start - run.start,
				length: end - start,
				textOffset: start,
			},
		];
	}
}

/** The text selected in the shape being edited, and its replacement there. */
function sourceOf(selection: InlineSelection | undefined, editable: boolean): ProofingSource {
	if (!selection) return { text: '' };
	return {
		text: selection.text,
		...(editable && selection.text ? { replace: (value) => selection.replace(value) } : {}),
	};
}

export function openReviewProofing(
	command: 'spelling' | 'thesaurus' | 'translate',
	input: ReviewProofingDialogInput,
): void {
	const context = {
		providers: input.providers,
		locale: input.locale,
		host: input.origin,
		closed: () => input.selection?.release(),
	};
	if (command === 'spelling') {
		// The marks in the text pass over the same words, and see a changed dictionary at once.
		const marks = inlineCheckerOf(input.origin);
		openSpelling(
			{
				...context,
				ignoredWords: marks?.ignoredWords,
				dictionaryClosed: () => marks?.refresh(),
			},
			new DeckSpelling(input.host, input.editable),
		);
		return;
	}
	const source = sourceOf(input.selection, input.editable);
	if (command === 'thesaurus') openThesaurus(context, source);
	else openTranslate(context, source);
}
