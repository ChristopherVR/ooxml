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
			return { slideIndex, text, target, runs: places };
		});
}

/** The deck's text objects, the current slide first. */
class DeckSpelling implements SpellingDocument {
	readonly #first: number;
	#texts: DeckText[];
	/** The slides last written, and the ones the host still shows until its state catches up. */
	#written: { slides: readonly PptxSlide[]; over: readonly PptxSlide[] } | undefined;

	constructor(
		private readonly host: ReviewProofingDialogInput['host'],
		readonly canEdit: boolean,
	) {
		this.#first = Math.max(0, host()?.currentSlide() ?? 0);
		this.#texts = this.#read(host()?.deck?.slides() ?? []);
	}

	#read(slides: readonly PptxSlide[]): DeckText[] {
		const texts = slides.map(slideTexts);
		return [...texts.slice(this.#first), ...texts.slice(0, this.#first)].flat();
	}

	get size(): number {
		return this.#texts.length;
	}
	text(piece: number): string | undefined {
		return this.#texts[piece]?.text;
	}

	reveal({ piece }: SpellingSpot): void {
		const text = this.#texts[piece];
		if (text) this.host()?.goToSlide(text.slideIndex);
	}

	replace(spots: readonly SpellingSpot[], value: string): void {
		const deck = this.host()?.deck;
		if (!deck) return;
		const live = deck.slides();
		const slides = this.#written && live === this.#written.over ? this.#written.slides : live;
		// Text someone else changed meanwhile is left alone.
		const texts = this.#read(slides);
		if (texts.length !== this.#texts.length) return;
		const same = spots.filter(({ piece }) => texts[piece]?.text === this.#texts[piece]?.text);
		this.#texts = texts;
		const matches = same.flatMap((spot) => this.#match(spot));
		const result = applyFindReplacements(slides, matches, value);
		if (!result.replacements) return;
		this.#written = { slides: result.slides, over: live };
		this.#texts = this.#read(result.slides);
		deck.commit(result.slides);
	}

	#match({ piece, start, end }: SpellingSpot): FindResult[] {
		const text = this.#texts[piece];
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
		openSpelling(context, new DeckSpelling(input.host, input.editable));
		return;
	}
	const source = sourceOf(input.selection, input.editable);
	if (command === 'thesaurus') openThesaurus(context, source);
	else openTranslate(context, source);
}
