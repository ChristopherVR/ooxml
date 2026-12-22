// @vitest-environment jsdom
import { afterEach, describe, expect, it, vi } from 'vitest';
import type { ProofingProviders } from 'ooxml-core/embedding';
import {
	openCustomDictionary,
	openSpelling,
	openThesaurus,
	openTranslate,
	type SpellingDocument,
} from './index';
import type { OfficeUiProofingDialog } from './proofing-dialog';
import { proofingText } from './proofing-strings';

afterEach(() => document.body.replaceChildren());

const context = (providers: ProofingProviders, locale = 'en') => ({
	providers,
	locale,
	host: document.body,
});

/** The newest dialog, once its pending request has been answered. */
async function dialog() {
	const element = [
		...document.querySelectorAll<OfficeUiProofingDialog>('office-ui-proofing-dialog'),
	].at(-1)!;
	const settle = async () => {
		for (let turn = 0; turn < 5; turn++) await Promise.resolve();
		await element.updateComplete;
	};
	await settle();
	const root = element.shadowRoot!;
	return {
		element,
		status: () => root.querySelector('[role="status"]')!.textContent!.trim(),
		inputs: () => [...root.querySelectorAll('input')].map((input) => input.value),
		items: () => [...root.querySelectorAll('li span')].map((item) => item.textContent),
		async press(label: string) {
			[...root.querySelectorAll<HTMLButtonElement>('button')]
				.find(
					(button) => (button.getAttribute('aria-label') ?? button.textContent!.trim()) === label,
				)!
				.click();
			await settle();
		},
	};
}

/** A document of plain strings. */
function textDocument(...texts: string[]) {
	const steps: string[][] = [];
	const document: SpellingDocument = {
		size: texts.length,
		canEdit: true,
		text: (piece) => texts[piece],
		reveal: vi.fn(),
		replace(spots, value) {
			for (const { piece, start, end } of [...spots].sort((a, b) => b.start - a.start))
				texts[piece] = texts[piece]!.slice(0, start) + value + texts[piece]!.slice(end);
			steps.push([...texts]);
			return true;
		},
	};
	return { document, texts, steps };
}

describe('Thesaurus', () => {
	it('looks the word up at once and replaces it with the chosen synonym', async () => {
		const lookup = vi.fn(async () => ['quick', 'rapid']);
		const replace = vi.fn(() => true);
		openThesaurus(context({ thesaurus: { lookup }, language: 'en-GB' }), { text: 'fast', replace });
		const shown = await dialog();
		expect(lookup).toHaveBeenCalledWith('fast', expect.objectContaining({ language: 'en-GB' }));
		expect(shown.items()).toEqual(['quick', 'rapid']);
		await shown.press('Replace: rapid');
		expect(replace).toHaveBeenCalledWith('rapid');
		expect(document.querySelector('office-ui-proofing-dialog')).toBeNull();
	});

	it('says when nothing was found, the service failed or the text changed', async () => {
		openThesaurus(context({ thesaurus: { lookup: async () => [] } }), { text: 'x' });
		expect((await dialog()).status()).toBe('No synonyms found.');
		openThesaurus(context({ thesaurus: { lookup: () => Promise.reject(new Error('offline')) } }), {
			text: 'x',
		});
		expect((await dialog()).status()).toBe('The service did not answer. Try again later.');
		openThesaurus(context({ thesaurus: { lookup: async () => ['y'] } }), {
			text: 'x',
			replace: () => false,
		});
		const shown = await dialog();
		await shown.press('Replace: y');
		expect(shown.status()).toBe('The text has changed since, so nothing was replaced.');
	});

	it('shows only text from an answer of another shape', async () => {
		const lookup = async () => ['ok', 3, null, '<b>bold</b>'] as unknown as string[];
		openThesaurus(context({ thesaurus: { lookup } }), { text: 'x' });
		const shown = await dialog();
		expect(shown.items()).toEqual(['ok', '<b>bold</b>']);
		expect(shown.element.shadowRoot!.querySelector('b')).toBeNull();
	});

	it('does not open without a provider, and aborts its request when it closes', async () => {
		openThesaurus(context({}), { text: 'x' });
		expect(document.querySelector('office-ui-proofing-dialog')).toBeNull();
		let signal: AbortSignal | undefined;
		const closed = vi.fn();
		openThesaurus(
			{
				...context({
					thesaurus: {
						lookup: (_word, options) => {
							signal = options?.signal;
							return new Promise(() => {});
						},
					},
				}),
				closed,
			},
			{ text: 'x' },
		);
		(await dialog()).element.remove();
		expect(signal?.aborted).toBe(true);
		expect(closed).toHaveBeenCalledOnce();
	});
});

it('translates only when asked, and then replaces the text', async () => {
	const translate = vi.fn(async () => 'bonjour');
	const replace = vi.fn(() => true);
	const translation = { languages: [{ code: 'fr', name: 'French' }], translate };
	openTranslate(context({ translation }), { text: 'hello', replace });
	const shown = await dialog();
	expect(translate).not.toHaveBeenCalled();
	await shown.press('Translate');
	expect(translate).toHaveBeenCalledWith('hello', expect.objectContaining({ to: 'fr' }));
	await shown.press('Replace');
	expect(replace).toHaveBeenCalledWith('bonjour');
});

describe('Spelling', () => {
	const check = async (words: readonly string[]) =>
		Object.fromEntries(words.filter((word) => word === 'teh').map((word) => [word, ['the']]));

	it('walks the misspelled words and changes one', async () => {
		const { document: source, texts } = textDocument('teh cat', 'a teh dog');
		openSpelling(context({ spelling: { check } }), source);
		const shown = await dialog();
		expect(shown.inputs()).toEqual(['teh', 'the']);
		await shown.press('Ignore Once');
		await shown.press('Change');
		expect(texts).toEqual(['teh cat', 'a the dog']);
		expect(shown.status()).toBe('The spelling check is complete.');
	});

	it('changes every place in one step', async () => {
		const { document: source, texts, steps } = textDocument('teh teh', 'teh');
		openSpelling(context({ spelling: { check } }), source);
		await (await dialog()).press('Change All');
		expect(texts).toEqual(['the the', 'the']);
		expect(steps).toHaveLength(1);
	});

	it('says so and reads the piece again when the word is no longer there', async () => {
		const { document: source, texts, steps } = textDocument('teh cat', 'teh dog');
		const service = vi.fn(check);
		openSpelling(context({ spelling: { check: service } }), source);
		const shown = await dialog();
		texts[0] = 'a wrod and teh cat';
		service.mockImplementation(async () => ({ wrod: ['word'] }));
		await shown.press('Change');
		expect(steps).toEqual([]);
		expect(shown.status()).toBe('The text has changed since, so nothing was replaced.');
		// Only the words that are new were asked about.
		expect(service.mock.lastCall![0]).toEqual(['wrod', 'and']);
		expect(shown.inputs()).toEqual(['wrod', 'word']);
		await shown.press('Change');
		await shown.press('Change');
		await shown.press('Change');
		expect(texts).toEqual(['a word and the cat', 'the dog']);
	});

	it('checks pieces that were added meanwhile', async () => {
		const texts = ['teh'];
		const { document: source } = textDocument('');
		openSpelling(context({ spelling: { check } }), {
			...source,
			get size() {
				return texts.length;
			},
			text: (piece) => texts[piece],
		});
		const shown = await dialog();
		texts.push('late teh');
		await shown.press('Ignore Once');
		expect(shown.inputs()).toEqual(['teh', 'the']);
	});

	it('goes past a word the document refuses to change', async () => {
		const { document: source } = textDocument('teh');
		openSpelling(context({ spelling: { check } }), {
			...source,
			text: () => 'teh',
			replace: () => false,
		});
		const shown = await dialog();
		await shown.press('Change');
		expect(shown.status()).toBe('The text has changed since, so nothing was replaced.');
		expect(shown.inputs()[0]).toBe('');
	});

	it('adds a word to the dictionary of the service', async () => {
		const addWord = vi.fn();
		const { document: source } = textDocument('teh teh');
		openSpelling(context({ spelling: { check, addWord } }), source);
		const shown = await dialog();
		await shown.press('Add to Dictionary');
		expect(addWord).toHaveBeenCalledWith('teh', 'en');
		expect(shown.status()).toBe('The spelling check is complete.');
	});
});

it('lists, adds and removes the words the service keeps', async () => {
	const words = ['ooxml'];
	const spelling = {
		check: async () => ({}),
		userWords: async () => [...words],
		addWord: (word: string) => void words.push(word),
		removeWord: (word: string) => void words.splice(words.indexOf(word), 1),
	};
	openCustomDictionary(context({ spelling }));
	const shown = await dialog();
	expect(shown.items()).toEqual(['ooxml']);
	await shown.press('Remove ooxml');
	expect(shown.items()).toEqual([]);
	expect(shown.status()).toBe('The dictionary is empty.');
});

it('has its text in every language', () => {
	for (const locale of ['fr', 'de', 'es', 'zh-CN', 'ja', 'ko'])
		expect(proofingText(locale)('Custom Dictionary')).not.toBe('Custom Dictionary');
	expect(proofingText('en')('Remove {word}', 'x')).toBe('Remove x');
});
