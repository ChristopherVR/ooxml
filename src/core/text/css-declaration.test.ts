import { afterEach, describe, expect, it, vi } from 'vitest';

import {
	cssDeclarationValue,
	cssPropertyName,
	declarationsText,
	ownDeclarations,
} from './css-declaration';

afterEach(() => {
	vi.restoreAllMocks();
});

describe('cssDeclarationValue', () => {
	it('keeps every value that stays in its declaration', () => {
		for (const value of [
			'10px',
			'"A; B", sans-serif',
			`"it's", serif`,
			'"A (B); C"',
			'url("data:image/png;base64,AA;}")',
			"url( 'a;b' ), url(#c)",
			'url(#soft-edge-a.b:1~2) blur(1px)',
			'drop-shadow(1px 1px rgba(0,0,0,0.5))',
			'calc((1px + 2px) * var(--a, 3))',
			'[a] 1fr [b]',
			'none !important',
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
			'"a\\"',
			'red/*',
		]) {
			expect(cssDeclarationValue(value), value).toBeUndefined();
		}
	});

	it('refuses in a string what the readers of the frameworks look for there', () => {
		for (const value of ['"a/*b*/c"', '"a/*"', `'\\''`, '"a\\"', '"a\\\\"', '"\\41"']) {
			expect(cssDeclarationValue(value), value).toBeUndefined();
		}
	});

	it('refuses an address with a bracket or with anything beside it', () => {
		for (const value of [
			"url( 'a)b' )",
			'url("a(b")',
			'url("a)b;c")',
			'url("a" "b)c")',
			'url("a" x)',
			'url("a\\")',
			'url("a"',
			'linear-gradient(red, blue), url("a)")',
			'url[#a)',
		]) {
			expect(cssDeclarationValue(value), value).toBeUndefined();
		}
	});

	it('stops at far more nesting, strings or brackets than a style has', () => {
		const nested = (depth: number) => 'a('.repeat(depth) + ')'.repeat(depth);
		expect(cssDeclarationValue(nested(32))).toBe(nested(32));
		expect(cssDeclarationValue(nested(33))).toBeUndefined();
		const stops = `linear-gradient(${Array(9_000).fill('rgba(0,0,0,0.5) 1%').join(', ')})`;
		expect(cssDeclarationValue(stops)).toBe(stops);
		expect(cssDeclarationValue('a() '.repeat(10_001))).toBeUndefined();
		expect(cssDeclarationValue('"a" '.repeat(20_001))).toBeUndefined();
	});

	it('refuses a separator in brackets, and brackets that close as another kind', () => {
		for (const value of ['a(;color:red;)', 'a([;];)', '(]', '[)', '([)]', '([)', ')(']) {
			expect(cssDeclarationValue(value), value).toBeUndefined();
		}
	});

	it('refuses a string with any line end in it', () => {
		for (const line of ['\n', '\r', '\f', '\r\n', '\\\n']) {
			expect(cssDeclarationValue(`"a${line}b"`), JSON.stringify(line)).toBeUndefined();
			expect(cssDeclarationValue(`'a' "a${line}b"`), JSON.stringify(line)).toBeUndefined();
		}
	});

	it('refuses an address without quotes unless it is an id in the document', () => {
		for (const value of [
			'url(data:image/png;base64,AAAA)',
			'url(a.png)',
			'URL( a.png)',
			'url([);color:red;x:(])',
			'url(#a b)',
			'url(#a"b)',
			'url(#a(b)',
			'url(#a',
			'url()',
			'u\\72l(a.png)',
			'\\;x',
		]) {
			expect(cssDeclarationValue(value), value).toBeUndefined();
		}
	});

	it('reads a long string once', () => {
		const picture = `url("data:image/png;base64,${'A'.repeat(4_000_000)}")`;
		expect(cssDeclarationValue(picture)).toBe(picture);
	});

	it('reads many strings once', () => {
		const indexOf = String.prototype.indexOf;
		let read = 0;
		const work = (value: string): number => {
			read = 0;
			const kept = cssDeclarationValue(value) === value;
			return kept ? read / value.length : Number.NaN;
		};
		vi.spyOn(String.prototype, 'indexOf').mockImplementation(function (
			this: string,
			search: string,
			from = 0,
		) {
			const found = indexOf.call(this, search, from);
			read += (found < 0 ? this.length : found) - from + 1;
			return found;
		});
		// One read per mark searched for: two quotes, the escape, three line ends and a comment.
		expect(work('"a" '.repeat(5_000))).toBeLessThan(8);
		expect(work(`'a' "b" `.repeat(5_000))).toBeLessThan(8);
		expect(work('url("a") '.repeat(5_000))).toBeLessThan(10);
	});
});

describe('ownDeclarations', () => {
	it('names the properties and leaves out what is empty or not one value', () => {
		const style = {
			zIndex: 3,
			WebkitMaskImage: 'none',
			'--office-accent': '#fff',
			'line-height': 1.2,
			left: Number.NaN,
			top: Number.POSITIVE_INFINITY,
			filter: '',
			color: undefined,
			width: null,
			height: '1px;position:fixed',
		};
		expect(ownDeclarations(style)).toStrictEqual([
			['z-index', '3'],
			['-webkit-mask-image', 'none'],
			['--office-accent', '#fff'],
			['line-height', '1.2'],
		]);
		expect(declarationsText(style)).toBe(
			'z-index:3;-webkit-mask-image:none;--office-accent:#fff;line-height:1.2',
		);
	});

	it('names a property as css does', () => {
		expect(cssPropertyName('backgroundColor')).toBe('background-color');
		expect(cssPropertyName('background-color')).toBe('background-color');
		expect(cssPropertyName('--fooBar')).toBe('--fooBar');
	});
});
