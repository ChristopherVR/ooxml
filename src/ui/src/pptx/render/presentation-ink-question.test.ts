import { describe, expect, it } from 'vitest';

import { answerInkQuestion } from './presentation-ink-question';

describe('answerInkQuestion', () => {
	it('discards the ink only when that was asked for', () => {
		expect(answerInkQuestion('discard')).toBe('discard');
		expect(answerInkQuestion('keep')).toBe('keep');
	});

	it('keeps the ink when the question is waved away', () => {
		expect(answerInkQuestion('escape')).toBe('keep');
		expect(answerInkQuestion('close')).toBe('keep');
	});

	it('stays open when the press lands outside of the dialog', () => {
		expect(answerInkQuestion('outside')).toBeNull();
	});
});
