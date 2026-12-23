import { describe, expect, it } from 'vitest';

import { cssDeclarationValue } from './css-declaration';

describe('cssDeclarationValue', () => {
	it('keeps every value that stays in its declaration', () => {
		for (const value of [
			'10px',
			'"A; B", sans-serif',
			"'it\\'s', serif",
			'url(data:image/png;base64,AAAA)',
			'url("data:image/png;base64,AA;}")',
			'drop-shadow(1px 1px rgba(0,0,0,0.5))',
			'[a] 1fr [b]',
			'none !important',
			'\\;x',
			'',
		]) {
			expect(cssDeclarationValue(value), value).toBe(value);
		}
	});

	it('refuses a value that ends its declaration, opens a comment or does not close', () => {
		for (const value of [
			'red;background:blue',
			'red}a{color:blue',
			'red{',
			'red)',
			'rgb(1,2',
			'url("a',
			'"a\nb"',
			'"a\\"',
			'red/*',
		]) {
			expect(cssDeclarationValue(value), value).toBeUndefined();
		}
	});

	it('reads a long string once', () => {
		const picture = `url("data:image/png;base64,${'A'.repeat(4_000_000)}")`;
		expect(cssDeclarationValue(picture)).toBe(picture);
	});
});
