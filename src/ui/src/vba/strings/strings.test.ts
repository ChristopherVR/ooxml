import { describe, expect, it } from 'vitest';
import {
	VBA_UI_LOCALES,
	VBA_UI_STRINGS,
	formatVbaString,
	vbaUiLocale,
	vbaUiStrings,
} from './index';

const placeholders = (text: string) => [...text.matchAll(/\{\w+\}/g)].map((m) => m[0]).sort();

describe('VBA strings', () => {
	const english = Object.keys(VBA_UI_STRINGS.en).sort();

	for (const locale of VBA_UI_LOCALES)
		it(`${locale} has every key, no empty text and the English placeholders`, () => {
			const strings = VBA_UI_STRINGS[locale] as Record<string, string>;
			expect(Object.keys(strings).sort()).toEqual(english);
			for (const key of english) {
				expect(strings[key]?.trim(), `${locale}:${key}`).not.toBe('');
				expect(placeholders(strings[key]!), `${locale}:${key}`).toEqual(
					placeholders((VBA_UI_STRINGS.en as Record<string, string>)[key]!),
				);
				expect(strings[key], `${locale}:${key} has an em dash`).not.toContain('—');
			}
		});

	it('maps tags onto its locales and lets a product override a caption', () => {
		expect(vbaUiLocale('fr-CA')).toBe('fr');
		expect(vbaUiLocale('zh-Hans')).toBe('zh-CN');
		expect(vbaUiLocale('zh_TW')).toBe('zh-CN');
		expect(vbaUiLocale('ja-JP')).toBe('ja');
		expect(vbaUiLocale('ko')).toBe('ko');
		expect(vbaUiLocale('it')).toBe('en');
		expect(vbaUiLocale(undefined)).toBe('en');
		expect(vbaUiStrings('de').run).toBe('Ausführen');
		expect(vbaUiStrings('de', { run: 'Los' }).run).toBe('Los');
		expect(formatVbaString('{a} of {b} {c}', { a: 1, b: 'x' })).toBe('1 of x {c}');
	});
});
