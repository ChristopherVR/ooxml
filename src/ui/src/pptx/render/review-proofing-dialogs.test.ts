// @vitest-environment jsdom
import { afterEach, expect, it } from 'vitest';
import type { PptxSlide } from 'ooxml-core/pptx';
import type { OfficeUiProofingDialog } from '../../proofing/proofing-dialog';
import type { ReviewCommentsHost } from './review-comment-commands';
import { runReviewProofing } from './review-proofing';
import { openReviewProofing } from './review-proofing-dialogs';

afterEach(() => document.body.replaceChildren());

const slide = (id: string, runs: string[], notes = ''): PptxSlide =>
	({
		id,
		notes,
		elements: [
			{
				id: `${id}-text`,
				type: 'text',
				text: runs.join(''),
				textSegments: runs.map((text) => ({ text, style: {} })),
			},
		],
	}) as unknown as PptxSlide;

const spelling = {
	check: async (words: readonly string[]) =>
		Object.fromEntries(words.filter((word) => word === 'teh').map((word) => [word, ['the']])),
};

/** A host whose slides change at once, or only on the next render as React's do. */
function deckHost(slides: PptxSlide[], late = false) {
	const state = { slides, shown: slides, visited: [] as number[] };
	const host: ReviewCommentsHost = {
		slides: () => state.shown,
		currentSlide: () => 1,
		goToSlide: (index) => state.visited.push(index),
		ensureCommentsOpen: () => {},
		applyComments: () => {},
		deck: {
			slides: () => state.shown,
			commit: (next) => {
				state.slides = [...next];
				if (!late) state.shown = state.slides;
			},
		},
	};
	return { host, state };
}

async function press(label: string) {
	const element = document.querySelector<OfficeUiProofingDialog>('office-ui-proofing-dialog')!;
	for (let turn = 0; turn < 5; turn++) await Promise.resolve();
	await element.updateComplete;
	[...element.shadowRoot!.querySelectorAll<HTMLButtonElement>('button')]
		.find((button) => button.textContent!.trim() === label)!
		.click();
	await element.updateComplete;
}
const texts = (slides: PptxSlide[]) =>
	slides.map((entry) =>
		(entry.elements[0] as { textSegments: { text: string }[] }).textSegments.map(
			({ text }) => text,
		),
	);
const open = (host: ReviewCommentsHost) =>
	openReviewProofing('spelling', {
		providers: { spelling },
		host: () => host,
		editable: true,
		selection: undefined,
		locale: 'en',
		origin: document.body,
	});

it.each([false, true])(
	'checks from the current slide and corrects across runs (late host: %s)',
	async (late) => {
		const { host, state } = deckHost(
			[slide('a', ['teh cat']), slide('b', ['te', 'h dog'], 'teh note')],
			late,
		);
		open(host);
		await press('Change');
		expect(texts(state.slides)[1]).toEqual(['the', ' dog']);
		await press('Change');
		expect(state.slides[1]!.notes).toBe('the note');
		await press('Change');
		expect(texts(state.slides)).toEqual([['the cat'], ['the', ' dog']]);
		expect(state.visited).toEqual([1, 1, 0]);
	},
);

it('leaves text alone that someone else changed meanwhile', async () => {
	const { host, state } = deckHost([slide('a', ['x']), slide('b', ['teh'])]);
	open(host);
	for (let turn = 0; turn < 5; turn++) await Promise.resolve();
	state.shown = [state.shown[0]!, slide('b', ['new teh'])];
	const theirs = state.shown;
	await press('Change');
	expect(state.shown).toBe(theirs);
});

it('says so, reads the changed text again and goes on with the rest', async () => {
	const { host, state } = deckHost([slide('a', ['teh cat']), slide('b', ['teh'])]);
	open(host);
	for (let turn = 0; turn < 5; turn++) await Promise.resolve();
	// A co-author inserts a slide before both and edits the text shown.
	state.shown = [slide('new', ['x']), state.shown[0]!, slide('b', ['new teh'])];
	await press('Change');
	const { shadowRoot } = document.querySelector('office-ui-proofing-dialog')!;
	expect(shadowRoot!.querySelector('[role="status"]')!.textContent).toContain('has changed since');
	await press('Change');
	await press('Change');
	expect(texts(state.shown)).toEqual([['x'], ['the cat'], ['new the']]);
});

it('leaves commands to the binding when the host has no service for them', () => {
	const input = {
		providers: {},
		host: () => null,
		editable: true,
		translate: (key: string) => key,
		origin: document.body,
	};
	for (const id of ['review.proofing.spelling', 'review.proofing.thesaurus', 'review.ink.hideInk'])
		expect(runReviewProofing(id, input)).toBe(false);
});
