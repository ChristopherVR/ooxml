import { describe, expect, it } from 'vitest';
import JSZip from 'jszip';

import { CUSTOM_XML_PART_LIMIT } from './custom-xml-limit';
import {
	addCustomXmlPart,
	parseCustomXml,
	readCustomXmlParts,
	removeCustomXmlPart,
	replaceCustomXmlPart,
	requireOneCustomXmlRef,
	singleCustomXmlPart,
} from './custom-xml-parts';

const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const STRICT = 'http://purl.oclc.org/ooxml/officeDocument/relationships';
const relationships = (body: string) =>
	`<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${body}</Relationships>`;

function packageOf(base = REL): JSZip {
	const zip = new JSZip();
	zip.file(
		'[Content_Types].xml',
		'<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/></Types>',
	);
	zip.file('ppt/slides/slide1.xml', '<a/>');
	zip.file('ppt/slides/slide2.xml', '<a/>');
	zip.file(
		'ppt/slides/_rels/slide1.xml.rels',
		relationships(
			`<Relationship Id="rId1" Type="${base}/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>`,
		),
	);
	return zip;
}

const SLIDE = 'ppt/slides/slide1.xml';
const data = (value: string, ns = 'urn:example') => `<d xmlns="${ns}">${value}</d>`;

describe('custom XML parts of a package part', () => {
	it('adds, reads and removes a part of a nested owner', async () => {
		const zip = packageOf();
		const added = await addCustomXmlPart(zip, SLIDE, data('one'));
		expect(await zip.file('ppt/slides/_rels/slide1.xml.rels')?.async('string')).toContain(
			'Target="../../customXml/item1.xml"',
		);
		const [read] = await readCustomXmlParts(zip, SLIDE);
		expect(read).toMatchObject({
			part: 'customXml/item1.xml',
			namespace: 'urn:example',
			root: 'd',
			storeId: added.storeId,
		});
		if (read) await removeCustomXmlPart(zip, SLIDE, read);
		expect(await readCustomXmlParts(zip, SLIDE)).toEqual([]);
		expect(zip.file(/^customXml\/.*\.(?:xml|rels)$/u)).toEqual([]);
		expect(await zip.file('[Content_Types].xml')?.async('string')).not.toContain('itemProps');
	});

	it('keeps a part another owner still uses', async () => {
		const zip = packageOf();
		await addCustomXmlPart(zip, SLIDE, data('one'));
		zip.file(
			'ppt/slides/_rels/slide2.xml.rels',
			relationships(
				`<Relationship Id="rId1" Type="${REL}/customXml" Target="../../customXml/item1.xml"/>`,
			),
		);
		const [item] = await readCustomXmlParts(zip, SLIDE);
		if (item) await removeCustomXmlPart(zip, SLIDE, item);
		expect(await readCustomXmlParts(zip, SLIDE)).toEqual([]);
		expect(await readCustomXmlParts(zip, 'ppt/slides/slide2.xml')).toHaveLength(1);
	});

	it('replaces a shared part for its owner only', async () => {
		const zip = packageOf();
		const added = await addCustomXmlPart(zip, SLIDE, data('one'));
		const other = 'ppt/slides/slide2.xml';
		zip.file(
			'ppt/slides/_rels/slide2.xml.rels',
			relationships(
				`<Relationship Id="rId7" Type="${REL}/customXml" Target="../../${added.part}"/>`,
			),
		);
		const [shared] = await readCustomXmlParts(zip, other);
		if (!shared) throw new Error('No part');
		const copy = await replaceCustomXmlPart(zip, other, shared, data('two'));
		expect(copy.relationshipIds).toEqual(['rId7']);
		expect(copy.storeId).not.toBe(added.storeId);
		expect(await zip.file(added.part)?.async('string')).toBe(data('one'));
		expect((await readCustomXmlParts(zip, other)).map(({ part }) => part)).toEqual([copy.part]);
		// Now its own, so the next change stays in place.
		await replaceCustomXmlPart(zip, other, copy, data('three'));
		expect(await zip.file(copy.part)?.async('string')).toBe(data('three'));
	});

	it('writes the relationship types of a strict package', async () => {
		const zip = packageOf(STRICT);
		await addCustomXmlPart(zip, SLIDE, data('one'));
		expect(await zip.file('ppt/slides/_rels/slide1.xml.rels')?.async('string')).toContain(
			`${STRICT}/customXml"`,
		);
		expect(await readCustomXmlParts(zip, SLIDE)).toHaveLength(1);
	});

	it('refuses XML that cannot be stored', () => {
		expect(() => parseCustomXml('<d>no namespace</d>')).toThrow();
		expect(() =>
			parseCustomXml('<!DOCTYPE d [<!ENTITY x "y">]><d xmlns="urn:x">&x;</d>'),
		).toThrow();
		expect(() => parseCustomXml('<d xmlns="urn:x">')).toThrow();
		expect(() => parseCustomXml(data('x'.repeat(CUSTOM_XML_PART_LIMIT)))).toThrow();
	});

	it('names one part only', async () => {
		const zip = packageOf();
		await addCustomXmlPart(zip, SLIDE, data('one'));
		const second = await addCustomXmlPart(zip, SLIDE, data('two'));
		const items = await readCustomXmlParts(zip, SLIDE);
		expect(() => singleCustomXmlPart(items, { namespace: 'urn:example' })).toThrow('storeId');
		expect(singleCustomXmlPart(items, { storeId: second.storeId })?.part).toBe(second.part);
		expect(() => requireOneCustomXmlRef({})).toThrow();
	});
});
