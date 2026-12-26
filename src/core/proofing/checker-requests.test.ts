import { afterEach, beforeEach, expect, it, vi } from 'vitest';
import type { ProofingProviders } from '../embedding/proofing';
import {
	createProofingChecker,
	type ProofingChecker,
	type ProofingCheckerOptions,
} from './checker';

let checker: ProofingChecker | undefined;
beforeEach(() => void vi.useFakeTimers());
afterEach(() => {
	checker?.stop();
	checker = undefined;
	vi.useRealTimers();
});

const paragraph = (id: string, text: string) => ({ id, stretches: [{ text, at: 0 }] });

function start(
	providers: ProofingProviders,
	paragraphs: ReturnType<typeof paragraph>[],
	more: Partial<ProofingCheckerOptions> = {},
) {
	checker = createProofingChecker({
		providers,
		language: 'en-US',
		paragraphs: () => paragraphs,
		changed: () => {},
		...more,
	});
	checker.update();
	return checker;
}

it('does not take an answer that was on its way when everything was asked again', async () => {
	const requests: {
		answer(found: Record<string, string[]>): void;
		signal: AbortSignal | undefined;
	}[] = [];
	const words = [paragraph('a', 'teh end')];
	const spelling: ProofingProviders['spelling'] = {
		check: (_words, options) =>
			new Promise((answer) => requests.push({ answer, signal: options?.signal })),
	};
	const checking = start({ spelling }, words);
	await vi.advanceTimersByTimeAsync(700);
	checking.refresh();
	await vi.advanceTimersByTimeAsync(700);
	expect(requests).toHaveLength(2);
	expect(requests[0]!.signal!.aborted).toBe(true);
	requests[0]!.answer({ teh: ['the'] });
	await vi.advanceTimersByTimeAsync(0);
	expect(checking.marks(words[0]!)).toEqual([]);
	requests[1]!.answer({ end: ['and'] });
	await vi.advanceTimersByTimeAsync(0);
	expect(checking.marks(words[0]!).map(({ text }) => text)).toEqual(['end']);
});

it('asks nothing while an input method is composing', async () => {
	let composing = true;
	const check = vi.fn(async () => ({}));
	const checking = start({ spelling: { check } }, [paragraph('a', 'half')], {
		composing: () => composing,
	});
	await vi.advanceTimersByTimeAsync(3_000);
	expect(check).not.toHaveBeenCalled();
	composing = false;
	checking.update();
	await vi.advanceTimersByTimeAsync(700);
	expect(check).toHaveBeenCalledOnce();
});

it('shows the grammar error under a word whose spelling is ignored', async () => {
	const words = [paragraph('a', 'teh teh end')];
	const checking = start(
		{
			spelling: { check: async () => ({ teh: ['the'] }) },
			grammar: {
				check: async () => [[{ start: 0, end: 7, kind: 'grammar', message: 'Repeated' }]],
			},
		},
		words,
	);
	await vi.advanceTimersByTimeAsync(2_000);
	const marks = () => checking.marks(words[0]!).map(({ kind, text }) => `${kind}:${text}`);
	expect(marks()).toEqual(['spelling:teh', 'spelling:teh']);
	checking.ignoreAll(checking.marks(words[0]!)[0]!);
	expect(marks()).toEqual(['grammar:teh teh']);
});

it('redraws only for answers that can change a mark', async () => {
	const changed = vi.fn();
	const texts = Array.from({ length: 60 }, (_, index) => paragraph(`p${index}`, `Fine ${index}.`));
	const check = vi.fn(async (passages: readonly unknown[]) => passages.map(() => []));
	start({ grammar: { check } }, texts, { changed });
	await vi.advanceTimersByTimeAsync(20_000);
	expect(check.mock.calls.flatMap(([passages]) => passages)).toHaveLength(60);
	expect(changed).not.toHaveBeenCalled();
});

it('looks at text that never stops changing, as co-authors write it, now and then', async () => {
	const check = vi.fn(async () => ({}));
	const words = [paragraph('a', 'first')];
	const checking = start({ spelling: { check } }, words);
	for (let change = 0; change < 30; change++) {
		await vi.advanceTimersByTimeAsync(400);
		words[0] = paragraph('a', `word${'abcdefghij'[change % 10]}${'k'.repeat(change)}`);
		checking.update();
	}
	// Twelve seconds without a pause: once in each five.
	expect(check).toHaveBeenCalledTimes(2);
});
