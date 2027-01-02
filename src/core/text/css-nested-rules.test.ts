import { describe, expect, it } from 'vitest';
import { readNestedStyleRules } from './css-nested-rules';
import { parseDeclarations, styleSheets } from './css-rules';

describe('readNestedStyleRules', () => {
	const nested = (css: string, maxRules = 100) =>
		readNestedStyleRules(styleSheets(`<style>${css}</style>`), maxRules, parseDeclarations).map(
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
