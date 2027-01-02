import { describe, expect, it } from 'vitest';
import { parseDeclarations, readNestedStyleRules, readStyleRules } from './css-rules';

const selectors = (html: string, maxRules?: number) =>
	readStyleRules(html, maxRules).map((rule) => rule.selector);

describe('readStyleRules', () => {
	it('reads flat rules of every style block, comments removed', () => {
		const rules = readStyleRules(
			'<style><!-- p.MsoNormal, li.MsoNormal {margin:0cm; font-family:"Calibri",sans-serif} /* x{} */ --></style><p>a</p><STYLE type="text/css">@list l0:level1 {mso-level-text:"%1\\)"}</style >',
		);
		expect(rules.map((rule) => rule.selector)).toEqual([
			'p.MsoNormal, li.MsoNormal',
			'@list l0:level1',
		]);
		expect(rules[0]!.declarations.get('font-family')).toBe('"Calibri",sans-serif');
	});

	it('skips nested blocks, stray braces and block-less at-rules', () => {
		expect(
			selectors(
				'<style>@import url(x.css); @charset "a"; a{} @media (max-width:600px){p{color:red} .x{}} } q{} @font-face{font-family:A}</style>',
			),
		).toEqual(['a', 'q', '@font-face']);
	});

	it('ignores braces in quoted strings and escapes', () => {
		const rules = readStyleRules(
			`<style>p{font-family:"a{b"} q{c:d} r{content:'}'} s{e:"\\"{"} t{f:"open\n} u{g:h}</style>`,
		);
		expect(rules.map((rule) => rule.selector)).toEqual(['p', 'q', 'r', 's', 't', 'u']);
		expect(rules[0]!.declarations.get('font-family')).toBe('"a{b"');
		expect(rules[1]!.declarations.get('c')).toBe('d');
	});

	it('stops at an unclosed block and at the rule limit', () => {
		expect(selectors('<style>a{} b{color:red')).toEqual(['a']);
		expect(selectors(`<style>${'a{}'.repeat(100)}</style>`, 10)).toHaveLength(10);
	});

	it('reads blocks without braces, or with only stray ones, in linear time', () => {
		const started = performance.now();
		for (const filler of ['a', '}', '@x;', '@x{'])
			expect(selectors(`<style>${filler.repeat(200_000)}</style>`).length).toBeLessThanOrEqual(1);
		expect(performance.now() - started).toBeLessThan(2000);
	});
});

describe('readNestedStyleRules', () => {
	const nested = (css: string, maxRules = 100) =>
		readNestedStyleRules(`<style>${css}</style>`, maxRules).map(
			({ conditions, selector, declarations }) =>
				`${[...conditions, selector].join(' ')}: ${[...declarations.keys()].join()}`,
		);

	it('lists the rules within other blocks, with the conditions around them', () => {
		expect(
			nested(
				'a{b:c} @media  print{p{color:red;fill:"}"} @supports (x:y){.q{d:e}}} @import url(x); g{h:i}',
			),
		).toEqual(['@media print p: color,fill', '@media print @supports (x:y) .q: d']);
	});

	it('lists the declarations beside a nested rule, and a block that is not closed', () => {
		expect(nested('.a{fill:red; .b{c:d} e:f; @media print{g:h}}')).toEqual([
			'.a: fill',
			'.b: c',
			'.a: e',
			'@media print .a: g',
		]);
		expect(nested('@media print{.a{fill:red')).toEqual(['@media print .a: fill']);
	});

	it('stops at the rule limit and reads deep nesting in linear time', () => {
		expect(nested(`@media print{${'a{b:c}'.repeat(50)}}`, 10)).toHaveLength(10);
		const started = performance.now();
		for (const filler of ['a{', '{', '}', '@media x{', 'a{b:c;'])
			expect(nested(filler.repeat(200_000)).length).toBeLessThanOrEqual(100);
		expect(performance.now() - started).toBeLessThan(2000);
	});
});

describe('parseDeclarations', () => {
	it('splits outside quotes and lower-cases names', () => {
		expect([...parseDeclarations('COLOR: red; font-family: "a;b", serif ;x')]).toEqual([
			['color', 'red'],
			['font-family', '"a;b", serif'],
		]);
	});

	it('keeps a semicolon inside parentheses in the value', () => {
		expect([
			...parseDeclarations('background:url(data:image/png;base64,AAAA) no-repeat;color:red'),
		]).toEqual([
			['background', 'url(data:image/png;base64,AAAA) no-repeat'],
			['color', 'red'],
		]);
	});
});
