import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import {
	ensureContentTypeOverride,
	ensureRelationship,
	findOfficeDocumentPart,
	removeContentTypeOverride,
} from './package';
import { RELATIONSHIP_TYPES } from './relationship-types';

// Valid XML may write an empty element as an open and close pair instead of self-closing it. Some
// tools write [Content_Types].xml and the .rels parts that way; the helpers that edit those parts
// must see such an element as present.

const DECL = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>';
const RELS = (items: string) =>
	`${DECL}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${items}</Relationships>`;
const TYPES = (items: string) =>
	`${DECL}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"></Default>${items}</Types>`;
const STYLES = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles';
const COMMENTS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments';

async function read(zip: JSZip, path: string): Promise<string> {
	return (await zip.file(path)?.async('string')) ?? '';
}

describe('package helpers on open and close tags', () => {
	it('ensureRelationship gives a new relationship an id no open and close relationship uses', async () => {
		const zip = new JSZip();
		const rels = 'word/_rels/document.xml.rels';
		zip.file(
			rels,
			RELS(
				`<Relationship Id="rId1" Type="${STYLES}" Target="styles.xml"></Relationship>` +
					`<Relationship Id="rId2" Type="${STYLES}" Target="settings.xml"></Relationship>`,
			),
		);
		const id = await ensureRelationship(zip, rels, COMMENTS, 'comments.xml');
		expect(id).toBe('rId3');
		expect([...(await read(zip, rels)).matchAll(/Id="(rId\d+)"/g)].map((m) => m[1])).toEqual([
			'rId1',
			'rId2',
			'rId3',
		]);
	});

	it('ensureRelationship finds a relationship already written with open and close tags', async () => {
		const zip = new JSZip();
		const rels = 'word/_rels/document.xml.rels';
		const xml = RELS(
			`<Relationship Id="rId7" Type="${COMMENTS}" Target="comments.xml"></Relationship>`,
		);
		zip.file(rels, xml);
		expect(await ensureRelationship(zip, rels, COMMENTS, 'comments.xml')).toBe('rId7');
		expect(await read(zip, rels)).toBe(xml);
	});

	it('ensureContentTypeOverride adds no second Override for a part listed with open and close tags', async () => {
		const zip = new JSZip();
		const xml = TYPES('<Override PartName="/word/comments.xml" ContentType="c"></Override>');
		zip.file('[Content_Types].xml', xml);
		await ensureContentTypeOverride(zip, 'word/comments.xml', 'c');
		expect(await read(zip, '[Content_Types].xml')).toBe(xml);
	});

	it('removeContentTypeOverride removes an Override written with open and close tags, and only it', async () => {
		const zip = new JSZip();
		const keep = '<Override PartName="/word/document.xml" ContentType="a"></Override>';
		const drop = '<Override PartName="/word/comments.xml" ContentType="c"></Override>';
		zip.file('[Content_Types].xml', TYPES(keep + drop));
		await removeContentTypeOverride(zip, 'word/comments.xml');
		expect(await read(zip, '[Content_Types].xml')).toBe(TYPES(keep));
	});

	it('findOfficeDocumentPart reads a package relationship written with open and close tags', async () => {
		const zip = new JSZip();
		zip.file(
			'_rels/.rels',
			RELS(
				`<Relationship Id="rId1" Type="${RELATIONSHIP_TYPES.officeDocument}" Target="word/document.xml"></Relationship>`,
			),
		);
		expect(await findOfficeDocumentPart(zip)).toBe('word/document.xml');
	});

	it('still reads self-closing tags and mixed forms', async () => {
		const zip = new JSZip();
		const rels = 'word/_rels/document.xml.rels';
		zip.file(
			rels,
			RELS(
				`<Relationship Id="rId1" Type="${STYLES}" Target="styles.xml"/>` +
					`<Relationship Id="rId4" Type="${STYLES}" Target="settings.xml"></Relationship>`,
			),
		);
		expect(await ensureRelationship(zip, rels, COMMENTS, 'comments.xml')).toBe('rId5');
		zip.file('[Content_Types].xml', TYPES('<Override PartName="/word/a.xml" ContentType="a"/>'));
		await ensureContentTypeOverride(zip, 'word/a.xml', 'a');
		await ensureContentTypeOverride(zip, 'word/b.xml', 'b');
		expect((await read(zip, '[Content_Types].xml')).match(/<Override\b/g)).toHaveLength(2);
	});
});
