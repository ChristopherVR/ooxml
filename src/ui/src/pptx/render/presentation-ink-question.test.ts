import { describe, expect, it } from 'vitest';

import { answerInkQuestion, asksAboutInk } from './presentation-ink-question';

describe('asksAboutInk', () => {
	it('asks only about ink that the deck can keep', () => {
		expect(asksAboutInk({ hasInk: true, prompt: true, canEdit: true })).toBe(true);
		expect(asksAboutInk({ hasInk: true, prompt: true, canEdit: false })).toBe(false);
		expect(asksAboutInk({ hasInk: true, prompt: false, canEdit: true })).toBe(false);
		expect(asksAboutInk({ hasInk: false, prompt: true, canEdit: true })).toBe(false);
	});
});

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
