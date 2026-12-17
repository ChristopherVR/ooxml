import { expect, it } from 'vitest';
import { NS, elements, parseXml } from '../xml/index';
import { appendRelationship, declareType, partStems, reservePart } from './edit-part-metadata';

it('reserves decoded, case-insensitive part stems across extensions and declarations', () => {
	const types = parseXml(
		'<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Override PartName="/visio/media/image3.png" ContentType="image/png"/></Types>',
	).documentElement;
	const parts = new Map([
		['visio/media/IMAGE1.jpeg', null],
		['visio/media/imag%652.png.backup', null],
		['visio/other/image4.png', null],
	]);
	const stems = partStems(parts, types);
	expect(reservePart(stems, 'visio/media/', 'image', 'png', 1)).toBe('visio/media/image4.png');
	expect(reservePart(stems, 'visio/media/', 'image', 'jpeg', 1)).toBe('visio/media/image5.jpeg');
});

it('keeps the existing content type and relationship IDs when adding another media part', () => {
	const types = parseXml(
		'<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="png" ContentType="application/octet-stream"/></Types>',
	).documentElement;
	const rels = parseXml(
		`<Relationships xmlns="${NS.rels}"><Relationship Id="rId2" Type="image" Target="../media/image2.png"/></Relationships>`,
	).documentElement;
	declareType(types, 'png', 'image/png', 'visio/media/image1.png');
	expect(elements(types)[0]?.getAttribute('ContentType')).toBe('application/octet-stream');
	expect(elements(types)[1]?.getAttribute('PartName')).toBe('/visio/media/image1.png');
	expect(elements(types)[1]?.getAttribute('ContentType')).toBe('image/png');
	expect(appendRelationship(rels, 'image', '../media/image1.png')).toBe('rId1');
	expect(elements(rels)[0]?.getAttribute('Id')).toBe('rId2');
	expect(elements(rels)[1]?.getAttribute('Target')).toBe('../media/image1.png');
});
