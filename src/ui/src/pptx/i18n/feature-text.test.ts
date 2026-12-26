import { SUPPORTED_OFFICE_LOCALES, type OfficeLocale } from 'ooxml-core/i18n';

import { loadCoachText } from '../coach/coach-text';
import { loadDesignerText } from '../designer/designer-text';
import { strings as coach } from '../coach/strings/en';
import { strings as designer } from '../designer/strings/en';
import { loadNarrationText } from '../narration/narration-text';
import { strings as narration } from '../narration/strings/en';
import { loadFeatureText } from './feature-text';

const holes = (text: string) => [...new Set(text.match(/\{\w+\}/gu))].sort();
const others = SUPPORTED_OFFICE_LOCALES.filter((locale) => locale !== 'en');

describe('texts of features that load on demand', () => {
	it.each(others)('has every text with its values in %s', async (locale) => {
		for (const [english, load] of [
			[designer, loadDesignerText],
			[coach, loadCoachText],
			[narration, loadNarrationText],
		] as const) {
			const text = await load(locale);
			expect(text.lang).toBe(locale);
			for (const [key, value] of Object.entries(english)) {
				const translated = text.t(key as never);
				expect(translated.trim(), key).not.toBe('');
				expect(holes(translated), key).toEqual(holes(value));
			}
		}
	});

	it('fills in values and leaves an unknown one readable', async () => {
		const text = await loadDesignerText('en-US');
		expect(text.t('found', { count: 3 })).toBe('Design ideas: 3');
		expect(text.t('from', { provider: '$& {count}' })).toBe('Ideas from $& {count}');
		expect(text.t('from')).toBe('Ideas from {provider}');
	});

	it('is in English when a language does not load', async () => {
		const missing = () => Promise.reject(new Error('offline'));
		const languages = Object.fromEntries(others.map((locale) => [locale, missing])) as Record<
			Exclude<OfficeLocale, 'en'>,
			() => Promise<never>
		>;
		const text = await loadFeatureText('de', { hello: 'Hello' }, languages);
		expect([text.lang, text.t('hello')]).toEqual(['en', 'Hello']);
	});
});
