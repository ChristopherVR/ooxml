import { describe, expect, it, test } from 'vitest';

import {
	translationsDe,
	translationsEs,
	translationsFr,
	translationsJa,
	translationsKo,
	translationsZhCN,
	translationsZhHK,
} from '.';
import { translationsEn } from '../../../../../src/ui/src/pptx/i18n';

const PLACEHOLDER_RE = /\{\{[^}]+\}\}/gu;
const locales = {
	de: translationsDe,
	es: translationsEs,
	fr: translationsFr,
	'zh-CN': translationsZhCN,
	'zh-HK': translationsZhHK,
	ja: translationsJa,
	ko: translationsKo,
};

test('uses PowerPoint’s German label for shape Quick Styles', () => {
	expect(translationsDe['pptx.shape.quickStyles']).toBe('Schnellformatvorlagen');
});

describe('complete locale dictionaries', () => {
	for (const [locale, translations] of Object.entries(locales)) {
		it(`${locale} covers every canonical key`, () => {
			expect(Object.keys(translations).sort()).toStrictEqual(Object.keys(translationsEn).sort());
		});

		it(`${locale} preserves interpolation placeholders`, () => {
			for (const [key, english] of Object.entries(translationsEn)) {
				const expected = [...english.matchAll(PLACEHOLDER_RE)].map(([value]) => value).sort();
				const actual = [...translations[key].matchAll(PLACEHOLDER_RE)]
					.map(([value]) => value)
					.sort();
				expect(actual).toStrictEqual(expected);
			}
		});
	}
});
