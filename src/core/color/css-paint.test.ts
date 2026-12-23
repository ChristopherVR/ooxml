import { afterEach, describe, expect, it, vi } from 'vitest';

import { cssPaint, svgPaint } from './css-paint';

afterEach(() => {
	vi.restoreAllMocks();
});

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
			'lightgoldenrodyellow',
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
			'url("data:image/svg+xml,a)b")',
			'url("data:image/svg+xml,a(b")',
		]) {
			expect(cssPaint(value), String(value)).toBeUndefined();
		}
	});

	it('keeps a long gradient, and stops at far more than a gradient has', () => {
		const stops = Array.from({ length: 5_000 }, (_, i) => `rgba(0, 0, 0, 0.5) ${i / 50}%`);
		const long = `linear-gradient(${stops.join(', ')})`;
		expect(cssPaint(long)).toBe(long);
		const drawn = `url("data:image/svg+xml,${'%3Cstop%2F%3E'.repeat(30_000)}")`;
		expect(cssPaint(drawn)).toBe(drawn);
		expect(cssPaint(`${long}${' '.repeat(500_000)}`)).toBeUndefined();
		const nested = (depth: number) => 'calc('.repeat(depth) + ')'.repeat(depth);
		expect(cssPaint(nested(32))).toBe(nested(32));
		expect(cssPaint(nested(33))).toBeUndefined();
	});

	it('reads the function names of no more brackets than it allows', () => {
		const slice = vi.spyOn(String.prototype, 'slice');
		const kept = cssPaint('('.repeat(500_000));
		const names = slice.mock.calls.length;
		slice.mockRestore();
		expect(kept).toBeUndefined();
		expect(names).toBeLessThan(40);
	});
});

describe('svgPaint', () => {
	it('takes colours, theme tokens and paints of the same document', () => {
		for (const value of [
			'#ff0000',
			'none',
			'currentColor',
			'rgba(18, 52, 86, 0.5)',
			'url(#el1-gradient-0)',
			'var(--office-foreground)',
			'var(--office-foreground, CanvasText)',
		]) {
			expect(svgPaint(value), value).toBe(value);
		}
	});

	it('refuses a paint of another document and what is no paint', () => {
		for (const value of [
			undefined,
			3,
			'',
			'url(https://example.test/a.svg#b)',
			'url(//example.test/a.svg#b)',
			'url(a.svg#b)',
			'URL(#b)',
			'url(#a) url(https://example.test/a.svg#b)',
			'url("data:image/svg+xml,%3Csvg%3E")',
			'var(--a, url(https://example.test/a.svg#b))',
			'red;color:blue',
		]) {
			expect(svgPaint(value), String(value)).toBeUndefined();
		}
	});
});
