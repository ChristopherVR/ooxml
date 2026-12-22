import { describe, expect, it } from 'vitest';

import { isPlainEquation, plainEquation } from './plain-equation';

const M = 'http://schemas.openxmlformats.org/officeDocument/2006/math';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const run = (extra: object = {}) => ({ 'm:r': { ...extra, 'm:t': { '#text': 'x' } } });

describe('isPlainEquation', () => {
	it('takes an equation as PowerPoint writes it, with its fallback', () => {
		const look = {
			'@_lang': 'en-US',
			'a:solidFill': { 'a:schemeClr': { '@_val': 'accent1', 'a:lumMod': { '@_val': '75000' } } },
			'a:latin': { '@_typeface': 'Cambria Math' },
		};
		expect(
			isPlainEquation({
				'mc:AlternateContent': {
					'@_xmlns:mc': 'http://schemas.openxmlformats.org/markup-compatibility/2006',
					'mc:Choice': {
						'@_xmlns:a14': 'http://schemas.microsoft.com/office/drawing/2010/main',
						'@_Requires': 'a14',
						'a14:m': {
							'm:oMathPara': {
								'@_xmlns:m': M,
								'm:oMathParaPr': { 'm:jc': { '@_m:val': 'centerGroup' } },
								'm:oMath': [run({ 'a:rPr': look }), { 'm:f': { 'm:num': run(), 'm:den': run() } }],
							},
						},
					},
					'mc:Fallback': { '@_xmlns': '', 'a:r': { 'a:rPr': look, 'a:t': 'x' } },
				},
			}),
		).toBe(true);
		expect(isPlainEquation({ 'm:oMath': { 'm:r#pptx-order-2': { 'm:t': 'x' } } })).toBe(true);
	});

	it.each([
		['a Word run, whose prefix nothing declares', { 'm:oMath': run({ 'w:rPr': {} }) }],
		['markup in an element name', { 'm:x><a:hlinkClick r:id="rId2"/><m:y': '' }],
		['markup in an attribute name', { 'm:oMath': { '@_m:a="1"><p:sp/><m:b c': '' } }],
		['a relationship', { 'm:oMath': run({ 'a:rPr': { '@_r:id': 'rId1' } }) }],
		['a link', { 'm:oMath': run({ 'a:rPr': { 'a:hlinkClick': {} } }) }],
		['a picture', { 'm:oMath': run({ 'a:rPr': { 'a:blipFill': {} } }) }],
		['an extension', { 'm:oMath': run({ 'a:rPr': { 'a:extLst': {} } }) }],
		['a shape', { 'mc:AlternateContent': { 'mc:Fallback': { 'p:sp': {} } } }],
		['math that is something else', { 'm:oMath': { '@_xmlns:m': R, ...run() } }],
		['text only', 'x'],
	])('refuses %s', (_name, markup) => {
		expect(isPlainEquation(markup)).toBe(false);
	});

	it('takes out only what does not belong, unless the file is known to have it', () => {
		const markup = {
			'm:oMath': [run(), run({ 'a:rPr': { '@_b': '1', 'a:extLst': {}, 'a:hlinkClick': {} } })],
		};
		expect(plainEquation(markup)).toEqual({ 'm:oMath': [run(), run({ 'a:rPr': { '@_b': '1' } })] });
		expect(plainEquation(markup, (key) => key === 'a:extLst')).toEqual({
			'm:oMath': [run(), run({ 'a:rPr': { '@_b': '1', 'a:extLst': {} } })],
		});
		expect(plainEquation({ 'p:sp': {} })).toBeUndefined();
	});
});
