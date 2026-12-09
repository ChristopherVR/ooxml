import { describe, expect, it } from 'vitest';
import JSZip from 'jszip';
import { createDocument } from '../docx/model';
import { loadDocx } from '../docx/parse';
import { saveDocx } from '../docx/save';
import { WORD_NS } from '../docx/xml';
import {
	listDocxCustomXmlParts,
	removeDocxCustomXmlPart,
	setDocxCustomXmlPart,
} from './docx-custom-xml';
import { findAutomationTool } from './tools/index';

const NS = 'urn:example:metadata';
const metadata = (status: string, ns = NS) =>
	`<?xml version="1.0" encoding="UTF-8"?><m:metadata xmlns:m="${ns}"><m:Status>${status}</m:Status></m:metadata>`;

const files = async (bytes: Uint8Array) => {
	const zip = await JSZip.loadAsync(bytes);
	const read = async (name: string) => (await zip.file(name)?.async('string')) ?? '';
	return { names: Object.keys(zip.files), read };
};

/** A document whose body holds a plain text control bound to `/m:metadata/m:Status` of `storeId`. */
async function boundTo(bytes: Uint8Array, storeId: string): Promise<Uint8Array> {
	const zip = await JSZip.loadAsync(bytes);
	zip.file(
		'word/document.xml',
		`<w:document xmlns:w="${WORD_NS}"><w:body><w:p><w:sdt><w:sdtPr><w:id w:val="5"/><w:dataBinding w:prefixMappings="xmlns:m='${NS}'" w:xpath="/m:metadata/m:Status" w:storeItemID="${storeId.toLowerCase()}"/><w:text/></w:sdtPr><w:sdtContent><w:r><w:t>New</w:t></w:r></w:sdtContent></w:sdt></w:p><w:sectPr/></w:body></w:document>`,
	);
	return zip.generateAsync({ type: 'uint8array' });
}

describe('custom XML parts', () => {
	it('adds a part with its properties, relationships and content type', async () => {
		const empty = await saveDocx(createDocument());
		expect(await listDocxCustomXmlParts(empty)).toEqual([]);
		const added = await setDocxCustomXmlPart(empty, metadata('New'));
		expect(added).toMatchObject({
			part: 'customXml/item1.xml',
			namespace: NS,
			root: 'metadata',
			schemas: [NS],
			boundControls: 0,
		});
		expect(added.storeId).toMatch(/^\{[0-9A-F]{8}(?:-[0-9A-F]{4}){3}-[0-9A-F]{12}\}$/u);
		const { read } = await files(added.bytes);
		expect(await read('customXml/item1.xml')).toBe(metadata('New'));
		expect(await read('customXml/itemProps1.xml')).toContain(`ds:itemID="${added.storeId}"`);
		expect(await read('customXml/_rels/item1.xml.rels')).toContain('Target="itemProps1.xml"');
		expect(await read('word/_rels/document.xml.rels')).toMatch(
			/Type="http:\/\/schemas\.openxmlformats\.org\/officeDocument\/2006\/relationships\/customXml" Target="\.\.\/customXml\/item1\.xml"/u,
		);
		expect(await read('[Content_Types].xml')).toContain(
			'<Override PartName="/customXml/itemProps1.xml" ContentType="application/vnd.openxmlformats-officedocument.customXmlProperties+xml"/>',
		);
		const { storeId: _storeId, bytes: _bytes, ...listed } = added;
		expect(await listDocxCustomXmlParts(added.bytes)).toEqual([
			{ ...listed, storeId: added.storeId },
		]);
		await expect(loadDocx(added.bytes)).resolves.toBeDefined();
	});

	it('replaces the part with the same root namespace and keeps its store id and bindings', async () => {
		const first = await setDocxCustomXmlPart(await saveDocx(createDocument()), metadata('New'));
		const bound = await boundTo(first.bytes, first.storeId!);
		const replaced = await setDocxCustomXmlPart(bound, metadata('Closed'));
		expect(replaced).toMatchObject({
			part: 'customXml/item1.xml',
			storeId: first.storeId,
			boundControls: 1,
		});
		expect(await (await files(replaced.bytes)).read('customXml/item1.xml')).toContain('Closed');
		const other = await setDocxCustomXmlPart(replaced.bytes, metadata('x', 'urn:example:other'));
		expect(other.part).toBe('customXml/item2.xml');
		expect(
			(await listDocxCustomXmlParts(other.bytes)).map((part) => [
				part.namespace,
				part.boundControls,
			]),
		).toEqual([
			[NS, 1],
			['urn:example:other', 0],
		]);
		await expect(removeDocxCustomXmlPart(other.bytes, { namespace: NS })).rejects.toThrow(
			'1 content control(s) are bound to this part',
		);
	});

	it('refuses XML that is not a well-formed, namespaced, plain document', async () => {
		const empty = await saveDocx(createDocument());
		for (const [xml, message] of [
			[
				`<!DOCTYPE m [<!ENTITY x SYSTEM "file:///etc/hosts">]><m:metadata xmlns:m="${NS}">&x;</m:metadata>`,
				'DTD or entity declarations',
			],
			['<metadata><Status>New</Status></metadata>', 'needs a namespace'],
			[`<m:metadata xmlns:m="${NS}"><m:Status></m:metadata>`, 'Invalid'],
			[
				'<b:Sources xmlns:b="http://schemas.openxmlformats.org/officeDocument/2006/bibliography"/>',
				'bibliography',
			],
			[`<?xml version="1.0" encoding="UTF-16"?><m:metadata xmlns:m="${NS}"/>`, 'UTF-8'],
		] as const)
			await expect(setDocxCustomXmlPart(empty, xml)).rejects.toThrow(message);
	});

	it('removes a part by namespace or store id, with everything that points to it', async () => {
		const empty = await saveDocx(createDocument());
		const one = await setDocxCustomXmlPart(empty, metadata('New'));
		const two = await setDocxCustomXmlPart(one.bytes, metadata('x', 'urn:example:other'));
		const removed = await removeDocxCustomXmlPart(two.bytes, {
			storeId: one.storeId!.toLowerCase(),
		});
		expect(removed.part).toBe('customXml/item1.xml');
		const { names, read } = await files(removed.bytes);
		expect(names.filter((name) => /^customXml\/.*[^/]$/u.test(name)).sort()).toEqual([
			'customXml/_rels/item2.xml.rels',
			'customXml/item2.xml',
			'customXml/itemProps2.xml',
		]);
		expect(await read('word/_rels/document.xml.rels')).not.toContain('item1.xml');
		expect(await read('[Content_Types].xml')).not.toContain('itemProps1.xml');
		const none = await removeDocxCustomXmlPart(removed.bytes, { namespace: 'urn:example:other' });
		expect(await listDocxCustomXmlParts(none.bytes)).toEqual([]);
		await expect(loadDocx(none.bytes)).resolves.toBeDefined();
		await expect(removeDocxCustomXmlPart(none.bytes, { namespace: NS })).rejects.toThrow(
			'No custom XML part matches',
		);
		await expect(removeDocxCustomXmlPart(none.bytes, {})).rejects.toThrow('not both');
	});

	it('runs through the shared tool definitions', async () => {
		const list = findAutomationTool('docx_list_custom_xml_parts');
		const set = findAutomationTool('docx_set_custom_xml_part');
		const remove = findAutomationTool('docx_remove_custom_xml_part');
		if (list?.kind !== 'read' || set?.kind !== 'edit' || remove?.kind !== 'edit')
			throw new Error('expected the custom XML tools');
		const empty = await saveDocx(createDocument());
		const added = await set.run(empty, { xml: metadata('New') });
		expect(await list.run(added.bytes!, {})).toMatchObject([{ namespace: NS, root: 'metadata' }]);
		const removed = await remove.run(added.bytes!, { namespace: NS });
		expect(await list.run(removed.bytes!, {})).toEqual([]);
		await expect(set.run(empty, { xml: 'x'.repeat(1_000_001) })).rejects.toThrow(
			'Invalid docx_set_custom_xml_part parameters',
		);
	});
});
