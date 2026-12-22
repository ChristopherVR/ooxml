import { describe, expect, it } from 'vitest';
import { DIAGRAM_UI_STRINGS } from '../diagram/strings/index';
import { optionStrings, pictureFormatStrings } from './index';
import {
	DIAGRAM_UI_STRINGS_JA,
	DIAGRAM_UI_STRINGS_KO,
	jaOptionStrings,
	koOptionStrings,
	pictureFormatStringsJaKo,
} from './japanese-korean';

const placeholders = (text: string) => (text.match(/\{\w+\}/g) ?? []).sort().join();
const HANGUL = /\p{Script=Hangul}/u;
const KANA = /[\p{Script=Hiragana}\p{Script=Katakana}]/u;

function expectComplete(
	english: Readonly<Record<string, string>>,
	table: Readonly<Record<string, string>>,
	foreign: RegExp,
): void {
	expect(Object.keys(table).sort()).toEqual(Object.keys(english).sort());
	for (const [key, value] of Object.entries(english)) {
		const text = table[key] ?? '';
		expect(text.trim(), key).not.toBe('');
		expect(placeholders(text), key).toBe(placeholders(value));
		expect(text, key).not.toMatch(foreign);
		expect(text, key).not.toContain(String.fromCharCode(0x2014));
	}
}

describe('the shared Japanese and Korean strings', () => {
	it('translate every File > Options string', () => {
		expectComplete(optionStrings.en, jaOptionStrings, HANGUL);
		expectComplete(optionStrings.en, koOptionStrings, KANA);
	});

	it('translate every SmartArt string', () => {
		expectComplete(DIAGRAM_UI_STRINGS.en, DIAGRAM_UI_STRINGS_JA, HANGUL);
		expectComplete(DIAGRAM_UI_STRINGS.en, DIAGRAM_UI_STRINGS_KO, KANA);
	});

	it('translate every Picture Format label', () => {
		expect(Object.keys(pictureFormatStringsJaKo).sort()).toEqual(
			Object.keys(pictureFormatStrings).sort(),
		);
		for (const [key, [ja, ko]] of Object.entries(pictureFormatStringsJaKo)) {
			expect(ja.trim() && ko.trim(), key).toBeTruthy();
			expect(ja, key).not.toMatch(HANGUL);
			expect(ko, key).not.toMatch(KANA);
		}
	});
});
