import { describe, expect, it } from 'vitest';

import { allowTextMath, textMathMarkup } from './text-math-markup';

const A14 = 'http://schemas.microsoft.com/office/drawing/2010/main';
const MC = 'http://schemas.openxmlformats.org/markup-compatibility/2006';
const part = (attributes: string, content: string) =>
	`<?xml version="1.0"?><p:sld xmlns:p="p"${attributes}>${content}</p:sld>`;
const EQUATION = '<a:p><a14:m><m:oMath/></a14:m></a:p>';

describe('textMathMarkup', () => {
	it('puts an equation into the extension that a paragraph can have', () => {
		const math = { 'm:r': { 'm:t': 'x' } };
		expect(textMathMarkup({ 'm:oMath': math })).toEqual({ 'a14:m': { 'm:oMath': math } });
		expect(textMathMarkup({ 'm:oMathPara': { 'm:oMath': math } })).toEqual({
			'a14:m': { 'm:oMathPara': { 'm:oMath': math } },
		});
		expect(textMathMarkup(math)).toEqual({ 'a14:m': { 'm:oMath': math } });
		const whole = { 'a14:m': { 'm:oMath': math } };
		expect(textMathMarkup(whole)).toBe(whole);
	});
});

describe('allowTextMath', () => {
	it('declares the namespace and lets a reader ignore it', () => {
		expect(allowTextMath(part('', EQUATION))).toMatch(
			/<p:sld(?=[^>]* xmlns:a14="http:\/\/schemas\.microsoft)(?=[^>]* xmlns:mc=")(?=[^>]* mc:Ignorable="a14")[^>]*>/u,
		);
	});

	it('keeps what can be ignored already', () => {
		const names = ` xmlns:a14="${A14}" xmlns:mc="${MC}"`;
		expect(allowTextMath(part(`${names} mc:Ignorable="p14 a16"`, EQUATION))).toContain(
			'mc:Ignorable="p14 a16 a14"',
		);
		const said = part(`${names} mc:Ignorable="a14"`, EQUATION);
		expect(allowTextMath(said)).toBe(said);
	});

	it.each([
		['a part without equations', part('', '<a:p/>')],
		[
			'an equation that has a fallback',
			part(
				'',
				`<mc:AlternateContent><mc:Choice Requires="a14">${EQUATION}</mc:Choice><mc:Fallback/></mc:AlternateContent>`,
			),
		],
		['a fragment of a part', `<p:sp>${EQUATION}</p:sp>`],
		['a prefix that means something else', part(' xmlns:a14="other"', EQUATION)],
	])('leaves %s as it is', (_name, xml) => {
		expect(allowTextMath(xml)).toBe(xml);
	});
});
