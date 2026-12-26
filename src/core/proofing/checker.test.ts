import { afterEach, beforeEach, expect, it, vi } from 'vitest';
import type { ProofingPassage, ProofingProviders } from '../embedding/proofing';
import {
	createProofingChecker,
	type ProofingChecker,
	type ProofingCheckerOptions,
} from './checker';
import type { ProofingParagraph } from './paragraph';

beforeEach(() => void vi.useFakeTimers());
afterEach(() => {
	checker?.stop();
	checker = undefined;
	vi.useRealTimers();
});

let checker: ProofingChecker | undefined;

const paragraph = (id: string, text: string, language?: string): ProofingParagraph => ({
	id,
	stretches: [{ text, at: 0, language }],
});

/** A dictionary where every word with `x` in it is wrong. */
const dictionary = () => {
	const asked: { words: readonly string[]; language: string | undefined }[] = [];
	const added: string[] = [];
	const spelling = {
		check: vi.fn(async (words: readonly string[], options?: { language?: string }) => {
			asked.push({ words, language: options?.language });
			return Object.fromEntries(
				words.filter((word) => word.includes('x')).map((word) => [word, [word.replace('x', '')]]),
			);
		}),
		addWord: (word: string) => void added.push(word),
	};
	return { asked, added, spelling };
};

function check(
	providers: ProofingProviders,
	paragraphs: ProofingParagraph[],
	more: Partial<ProofingCheckerOptions> = {},
) {
	const changed = vi.fn();
	checker = createProofingChecker({
		providers,
		language: 'en-US',
		paragraphs: () => paragraphs,
		changed,
		...more,
	});
	checker.update();
	const texts = () => paragraphs.map((one) => checker!.marks(one).map((mark) => mark.text));
	return { checker, changed, texts };
}

it('asks after a pause, the first paragraphs first, each word once', async () => {
	const { asked, spelling } = dictionary();
	const { checker, texts } = check({ spelling }, [
		paragraph('a', 'seen woxrd seen'),
		paragraph('b', 'seen other'),
	]);
	await vi.advanceTimersByTimeAsync(300);
	checker.update();
	await vi.advanceTimersByTimeAsync(400);
	expect(asked).toEqual([]);
	await vi.advanceTimersByTimeAsync(1_000);
	expect(asked).toEqual([{ words: ['seen', 'woxrd', 'other'], language: 'en-US' }]);
	expect(texts()).toEqual([['woxrd'], []]);
	// Known words are not asked about again.
	checker.update();
	await vi.advanceTimersByTimeAsync(2_000);
	expect(asked).toHaveLength(1);
});

it('asks in small batches and for each language by itself', async () => {
	const { asked, spelling } = dictionary();
	const many = Array.from(
		{ length: 150 },
		(_, index) => `w${'abcdefghij'[index % 10]}${'k'.repeat(Math.floor(index / 10) + 1)}`,
	);
	check({ spelling }, [paragraph('a', many.join(' ')), paragraph('b', 'guten Tag', 'de-DE')]);
	await vi.advanceTimersByTimeAsync(5_000);
	expect(Math.max(...asked.map((one) => one.words.length))).toBeLessThanOrEqual(100);
	expect(asked.at(-1)).toEqual({ words: ['guten', 'Tag'], language: 'de-DE' });
	expect(asked.flatMap((one) => one.words)).toHaveLength(152);
});

it('leaves the word being typed alone', async () => {
	const { asked, spelling } = dictionary();
	let typing: { paragraph: string; at: number } | undefined = { paragraph: 'a', at: 8 };
	const { checker, texts } = check({ spelling }, [paragraph('a', 'some hax')], {
		typing: () => typing,
	});
	await vi.advanceTimersByTimeAsync(2_000);
	expect(asked.flatMap((one) => one.words)).toEqual(['some']);
	typing = undefined;
	checker.update();
	await vi.advanceTimersByTimeAsync(2_000);
	expect(texts()).toEqual([['hax']]);
});

it('drops an answer for text that has changed since', async () => {
	const paragraphs = [paragraph('a', 'old boxx')];
	let answer: ((found: Record<string, string[]>) => void) | undefined;
	const spelling = {
		check: () => new Promise<Record<string, string[]>>((resolve) => (answer = resolve)),
	};
	const { texts } = check({ spelling }, paragraphs);
	await vi.advanceTimersByTimeAsync(700);
	paragraphs[0] = paragraph('a', 'new words');
	answer?.({ boxx: ['box'] });
	await vi.advanceTimersByTimeAsync(0);
	expect(texts()).toEqual([[]]);
});

it('waits longer after each failure and goes on when the service is back', async () => {
	let up = false;
	const { spelling } = dictionary();
	const works = spelling.check.getMockImplementation()!;
	spelling.check.mockImplementation((words, options) =>
		up ? works(words, options) : Promise.reject(new Error('down')),
	);
	const { checker, texts } = check({ spelling }, [paragraph('a', 'one boxx')]);
	await vi.advanceTimersByTimeAsync(700);
	expect(spelling.check).toHaveBeenCalledTimes(1);
	// Typing on does not hurry it.
	checker.update();
	await vi.advanceTimersByTimeAsync(4_000);
	expect(spelling.check).toHaveBeenCalledTimes(1);
	await vi.advanceTimersByTimeAsync(1_500);
	expect(spelling.check).toHaveBeenCalledTimes(2);
	await vi.advanceTimersByTimeAsync(9_000);
	expect(spelling.check).toHaveBeenCalledTimes(2);
	up = true;
	await vi.advanceTimersByTimeAsync(2_000);
	expect(texts()).toEqual([['boxx']]);
});

it('ends the request that is out once stopped, and goes on with the next update', async () => {
	let signal: AbortSignal | undefined;
	const spelling = {
		check: vi.fn((_words: readonly string[], options?: { signal?: AbortSignal }) => {
			signal = options?.signal;
			return new Promise<Record<string, string[]>>(() => {});
		}),
	};
	const { checker } = check({ spelling }, [paragraph('a', 'some text')]);
	await vi.advanceTimersByTimeAsync(700);
	checker.stop();
	expect(signal?.aborted).toBe(true);
	await vi.advanceTimersByTimeAsync(60_000);
	expect(spelling.check).toHaveBeenCalledTimes(1);
	// Ending it was no failure of the service, so there is no longer wait.
	checker.update();
	await vi.advanceTimersByTimeAsync(700);
	expect(spelling.check).toHaveBeenCalledTimes(2);
});

/** Marks `go` after `He`, wherever it stands. */
const grammarService = () => {
	const asked: string[] = [];
	return {
		asked,
		grammar: {
			check: async (passages: readonly ProofingPassage[]) => {
				asked.push(...passages.map((one) => one.text));
				return passages.map(({ text }) => {
					const start = text.indexOf('He go ');
					return start < 0
						? []
						: [
								{
									start: start + 3,
									end: start + 5,
									kind: 'grammar' as const,
									suggestions: ['goes'],
									message: 'Agreement',
									rule: 'agreement',
								},
							];
				});
			},
		},
	};
};

it('keeps a grammar mark in place while the rest of the paragraph is typed', async () => {
	const { asked, grammar } = grammarService();
	const paragraphs = [paragraph('a', 'He go home.')];
	const { checker, texts } = check({ grammar }, paragraphs);
	await vi.advanceTimersByTimeAsync(700);
	expect(texts()).toEqual([['go']]);
	paragraphs[0] = paragraph('a', 'Now He go home.');
	expect(checker.marks(paragraphs[0])).toMatchObject([
		{ from: 7, to: 9, suggestions: ['goes'], message: 'Agreement' },
	]);
	paragraphs[0] = paragraph('a', 'Now He goes home.');
	expect(texts()).toEqual([[]]);
	expect(asked).toEqual(['He go home.']);
});

it('does not mark or ask for what the document hides', async () => {
	const { asked, spelling } = dictionary();
	const service = grammarService();
	const { texts } = check({ spelling, grammar: service.grammar }, [paragraph('a', 'He go boxx.')], {
		hidden: () => ({ spelling: true }),
	});
	await vi.advanceTimersByTimeAsync(2_000);
	expect(asked).toEqual([]);
	expect(texts()).toEqual([['go']]);
});

it('ignores one place, or the word everywhere, and adds words to the dictionary', async () => {
	const { added, spelling } = dictionary();
	const paragraphs = [paragraph('a', 'boxx and boxx'), paragraph('b', 'boxx fixx')];
	const { checker, texts } = check({ spelling }, paragraphs);
	await vi.advanceTimersByTimeAsync(2_000);
	checker.ignore(checker.marks(paragraphs[0]!)[0]!);
	expect(checker.marks(paragraphs[0]!)).toMatchObject([{ from: 9 }]);
	// The place stays ignored when the text before it moves it.
	paragraphs[0] = paragraph('a', 'A boxx and boxx');
	expect(checker.marks(paragraphs[0])).toMatchObject([{ from: 11 }]);
	checker.ignoreAll(checker.marks(paragraphs[0])[0]!);
	expect(texts()).toEqual([[], ['fixx']]);
	const [last] = checker.marks(paragraphs[1]!);
	expect(checker.canAdd(last!)).toBe(true);
	await checker.add(last!);
	expect(added).toEqual(['fixx']);
	expect(texts()).toEqual([[], []]);
});

it('ignores a grammar rule everywhere', async () => {
	const { grammar } = grammarService();
	const paragraphs = [paragraph('a', 'He go home.'), paragraph('b', 'He go there.')];
	const { checker, texts } = check({ grammar }, paragraphs);
	await vi.advanceTimersByTimeAsync(2_000);
	const [mark] = checker.marks(paragraphs[0]!);
	expect(checker.canAdd(mark!)).toBe(false);
	checker.ignoreAll(mark!);
	expect(texts()).toEqual([[], []]);
});

it('takes nothing on trust from a service', async () => {
	const grammar = {
		check: async () =>
			[
				[
					{ start: -1, end: 2, kind: 'grammar' },
					{ start: 0, end: 99, kind: 'grammar' },
					{ start: 0.5, end: 2, kind: 'grammar' },
					null,
					{ start: 0, end: 3, kind: 'other', suggestions: [7, '', 'The'] },
				],
			] as never,
	};
	const spelling = { check: async () => 'nothing' as never };
	const { checker, texts } = check({ grammar, spelling }, [paragraph('a', 'Teh end.')]);
	await vi.advanceTimersByTimeAsync(2_000);
	expect(texts()).toEqual([['Teh']]);
	expect(checker.marks(paragraph('a', 'Teh end.'))).toMatchObject([
		{ kind: 'grammar', suggestions: ['The'] },
	]);
});

it('passes over the words the editor names without asking', async () => {
	const { asked, spelling } = dictionary();
	const { texts } = check({ spelling }, [paragraph('a', 'x1x woxrd')], {
		checks: (word) => !/\d/.test(word),
	});
	await vi.advanceTimersByTimeAsync(1_000);
	expect(asked).toEqual([{ words: ['woxrd'], language: 'en-US' }]);
	expect(texts()).toEqual([['woxrd']]);
});
