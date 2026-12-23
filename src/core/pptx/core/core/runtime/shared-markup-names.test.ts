import { describe, expect, it } from 'vitest';

import type { PptxSlide } from '../../types';
import { dropInvalidMarkupNames } from './shared-markup-names';

const slide = (fields: object): PptxSlide =>
	({ id: 's1', rId: 'rId2', slideNumber: 1, elements: [], ...fields }) as unknown as PptxSlide;

describe('dropInvalidMarkupNames', () => {
	it('leaves names, text, order marks and the model alone', () => {
		const value = slide({
			rawXml: {
				'?xml': { '@_version': '1.0' },
				'p:sp#pptx-order-2': [{ '#text': 'a', '@_x': '1' }],
			},
			addresses: { 'https://example.test/?a=1&b': 'kept' },
		});
		const before = structuredClone(value);
		expect(dropInvalidMarkupNames([value])).toEqual([]);
		expect(value).toEqual(before);
	});

	it.each([
		['an element', { rawTiming: { 'p:x><a:hlinkClick r:id="rId2"/><p:y': '' } }],
		['an attribute', { rawXml: { 'p:sp': { '@_a="1"><p:pic/><p:b c': '' } } }],
		['an attribute with a place', { rawXml: { '@_x#pptx-order-1': 'p:pic' } }],
		['attributes behind a name', { transition: { extLstXml: { 'a:ext r:id="rId2"': '' } } }],
		[
			'a run of the notes',
			{ notesSegments: [{ breakRunProperties: { 'a:hlinkClick r:id="rId2"': '' } }] },
		],
	])('removes markup in the name of %s', (_name, fields) => {
		const value = slide(fields);
		expect(dropInvalidMarkupNames([value])).toEqual(['s1']);
		expect(JSON.stringify(value)).not.toContain('rId2\\"');
		expect(JSON.stringify(value)).not.toContain('p:pic');
	});

	it('keeps the formats of the parts of a chart, which are stored under keys of their own', () => {
		const formats = {
			chartArea: { shape: { fillColor: '#ffffff' } },
			'axis:0': { shape: { strokeColor: '#111111' } },
			'majorGridlines:1': { shape: { strokeColor: '#222222' } },
			'series:2': { shape: { fillColor: '#333333' } },
		};
		const chart = (elementFormats: object) =>
			slide({ elements: [{ id: 'c', type: 'chart', chartData: { elementFormats } }] });
		const value = chart(formats);
		const before = structuredClone(value);
		expect(dropInvalidMarkupNames([value])).toEqual([]);
		expect(value).toEqual(before);

		for (const key of ['axis:0><p:pic', 'axis:01', 'p:pic', 'series:-1'])
			expect(dropInvalidMarkupNames([chart({ ...formats, [key]: {} })]), key).toEqual(['s1']);
		// What a format holds is checked as before.
		const raw = { 'axis:0': { rawXml: { 'axis:0><p:pic/><p:y': '' } } };
		expect(dropInvalidMarkupNames([chart(raw)])).toEqual(['s1']);
	});

	it('looks into groups, and takes an inherited shape off the slide unchanged', () => {
		const raw = (): object => ({ rawXml: { 'p:x><p:pic/><p:y': '' } });
		const child = { id: 'layout-1', type: 'shape', ...raw() };
		const inherited = { id: 'layout-2', type: 'shape', ...raw() };
		const value = slide({ elements: [{ id: 'g', type: 'group', children: [child] }, inherited] });
		expect(dropInvalidMarkupNames([value])).toEqual(['s1']);
		expect(child).toEqual({ id: 'layout-1', type: 'shape', rawXml: {} });
		expect(value.elements).toHaveLength(1);
		expect(inherited).toEqual({ id: 'layout-2', type: 'shape', ...raw() });
	});
});
