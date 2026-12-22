import { describe, expect, it } from 'vitest';

import { canWriteXmlPart, isCustomerDataType, isOwnPartPlace } from './own-part';
import { hasOnlyXmlNames } from './raw-markup-names';

const nothing = new Set<string>();

describe('the part a model value may write', () => {
	it.each([
		'ppt/presentation.xml',
		'[Content_Types].xml',
		'customXml/_rels/item1.xml.rels',
		'customXml/itemProps1.xml',
		'CustomXml/item1.xml',
		'customXml/../ppt/presentation.xml',
		'customXml\\item1.xml',
		'customXml/item%31.xml',
		'/customXml/item1.xml',
	])('refuses customer data at %s', (path) => {
		expect(canWriteXmlPart('customerData', path, nothing, { files: {} })).toBe(false);
	});

	it('takes a free name, and an existing part only as one of the slide itself', () => {
		const zip = { files: { 'customXml/ITEM1.xml': {}, 'data/own.xml': {} } };
		expect(canWriteXmlPart('customerData', 'customXml/item2.xml', nothing, zip)).toBe(true);
		expect(canWriteXmlPart('customerData', 'customXml/item1.xml', nothing, zip)).toBe(false);
		expect(canWriteXmlPart('customerData', 'data/own.xml', nothing, zip)).toBe(false);
		expect(canWriteXmlPart('customerData', 'data/own.xml', new Set(['data/own.xml']), zip)).toBe(
			true,
		);
	});

	it('never takes a relationships item, even one the slide relates to', () => {
		const path = 'ppt/_rels/presentation.xml.rels';
		expect(canWriteXmlPart('ink', path, new Set([path]), { files: {} })).toBe(false);
	});

	it('keeps the name customer data has, but no name of another kind', () => {
		const related = new Set(['customXml/item1', 'ppt/ink/data.bin']);
		expect(canWriteXmlPart('customerData', 'customXml/item1', related, { files: {} })).toBe(true);
		expect(canWriteXmlPart('customerData', 'ppt/ink/data.bin', related, { files: {} })).toBe(false);
	});

	it('takes XML content types that are not of an Office part', () => {
		expect(isCustomerDataType('application/xml')).toBe(true);
		expect(isCustomerDataType('application/vnd.example.slide-data+xml')).toBe(true);
		expect(isCustomerDataType('application/vnd.ms-office.vbaProject')).toBe(false);
		expect(
			isCustomerDataType(
				'application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml',
			),
		).toBe(false);
		expect(isOwnPartPlace('slideSync', 'ppt/slideUpdateInfo/slideUpdateInfo1.xml')).toBe(true);
	});
});

describe('hasOnlyXmlNames', () => {
	it('accepts what the parser makes of a part', () => {
		expect(
			hasOnlyXmlNames({
				'@_xmlns:p14': 'urn:x',
				'a:r': [{ 'a:t': 'x' }, { '#text': 'y' }],
				'm:r#pptx-order-3': { '@_val': '1' },
			}),
		).toBe(true);
	});

	it.each(['m:x><a:b/><m:y', '@_a" b', 'a b', 'a:b:c', '', '#comment'])(
		'refuses %s as a name, at any depth',
		(key) => {
			expect(hasOnlyXmlNames({ 'a:p': [{ [key]: '' }] })).toBe(false);
		},
	);
});
