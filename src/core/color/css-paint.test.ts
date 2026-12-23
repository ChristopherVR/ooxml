import { describe, expect, it } from 'vitest';

import { cssPaint } from './css-paint';

describe('cssPaint', () => {
	it('lets colours and gradients through unchanged', () => {
		for (const value of [
			'#ff0000',
			'FF0000',
			'red',
			'transparent',
			'rgba(18, 52, 86, 0.5)',
			'rgb(1 2 3 / 40%)',
			'hsl(120deg 50% 50%)',
			'linear-gradient(90deg, #ff0000 0%, rgba(0,0,0,0.5) 100%)',
			'radial-gradient(circle at 50% 50%, #fff 0%, #000 100%), linear-gradient(#fff, #000)',
			'linear-gradient(calc(90deg + 45deg), #fff, #000)',
			'url("data:image/svg+xml,%3Csvg%20xmlns%3D%22a%22%3E%3C%2Fsvg%3E")',
		]) {
			expect(cssPaint(value), value).toBe(value);
		}
	});

	it('refuses what names an address or leaves its place', () => {
		for (const value of [
			undefined,
			null,
			'',
			3,
			'url(https://example.test/a.png)',
			'url("https://example.test/a.png")',
			'linear-gradient(#fff, #000), url(//example.test/a.png)',
			'image-set("a.png" 1x)',
			'IMAGE-SET(#fff)',
			'var(--x)',
			'red;color:blue',
			'red}a{color:blue',
			'red) blur(1px',
			'rgb(1,2,3',
			'#fff /* x',
			'\\72 ed',
			'url("data:image/svg+xml,%3Csvg%3E"x")',
			'url("data:image/png;base64,AAAA")',
			'a'.repeat(41),
		]) {
			expect(cssPaint(value), String(value)).toBeUndefined();
		}
	});
});
