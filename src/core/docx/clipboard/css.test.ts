import { describe, expect, it } from 'vitest';
import { cssStringValue, firstFontFamily } from './css';
import { normalizeWordClipboardHtml } from './word-html';

describe('CSS escapes', () => {
	it('reads an escape that is no character as U+FFFD', () => {
		expect(cssStringValue(String.raw`"\110000"`)).toBe('\ufffd');
		expect(cssStringValue(String.raw`"\ffffff x"`)).toBe('\ufffdx');
		expect(cssStringValue(String.raw`"\d800"`)).toBe('\ufffd');
		expect(cssStringValue(String.raw`"\00"`)).toBe('\ufffd');
		expect(cssStringValue(String.raw`"\10ffff"`)).toBe('\u{10ffff}');
		expect(cssStringValue(String.raw`"\0041"`)).toBe('A');
		expect(firstFontFamily(String.raw`\110000, Arial`)).toBe('\ufffd');
	});

	it('does not stop a paste from Word', () => {
		const html = String.raw`<html xmlns:o="urn:schemas-microsoft-com:office:office"><head><meta name="Generator" content="Microsoft Word 15"><style>@list l0:level1{mso-level-number-format:bullet;mso-level-text:"\110000";font-family:"\110000"}</style></head><body><p class=MsoListParagraph style='mso-list:l0 level1 lfo1'>item</p></body></html>`;
		expect(normalizeWordClipboardHtml(html)).toContain('item');
	});
});
