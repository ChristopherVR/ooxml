import { describe, expect, it } from 'vitest';

import { openZip } from '../../../opc/zip-limits';
import { PptxHandler } from '../../index';
import { pptxTools } from '../catalogue/index';
import {
	listPptxCustomXmlParts,
	removePptxCustomXmlPart,
	setPptxCustomXmlPart,
} from '../package/owner-custom-xml';
import { readOwnerTags, writeOwnerTags } from '../package/owner-tags';
import { PRESENTATION_PART, readSlideParts } from '../package/part-owner';
import { createTestPptxBytes } from './helpers/create-test-pptx';

const xml = (value: string) => `<d xmlns="urn:example">${value}</d>`;
const loads = async (bytes: Uint8Array) =>
	(await new PptxHandler().load(new Uint8Array(bytes).buffer)).slides.length;

describe('custom XML tools', () => {
	it('sets, reads and removes a part of the presentation and of a slide', async () => {
		const start = await createTestPptxBytes(2);
		const deck = await setPptxCustomXmlPart(start, xml('deck'));
		const both = await setPptxCustomXmlPart(deck.bytes, xml('slide'), 1);
		expect(await listPptxCustomXmlParts(both.bytes)).toHaveLength(1);
		expect(await listPptxCustomXmlParts(both.bytes, { slideIndex: 0 })).toEqual([]);
		const [part] = await listPptxCustomXmlParts(both.bytes, {
			slideIndex: 1,
			namespace: 'urn:example',
		});
		expect(part?.xml).toBe(xml('slide'));

		const zip = await openZip(both.bytes);
		const slide = (await readSlideParts(zip))[1];
		expect(await zip.file(slide?.part ?? '')?.async('string')).toMatch(
			/<p:custDataLst><p:custData r:id="[^"]+"\/><\/p:custDataLst>/u,
		);
		expect(await loads(both.bytes)).toBe(2);

		const replaced = await setPptxCustomXmlPart(both.bytes, xml('again'), 1);
		expect(replaced.storeId).toBe(both.storeId);
		const removed = await removePptxCustomXmlPart(replaced.bytes, { storeId: replaced.storeId }, 1);
		expect(await listPptxCustomXmlParts(removed.bytes, { slideIndex: 1 })).toEqual([]);
		const after = await openZip(removed.bytes);
		expect(await after.file(slide?.part ?? '')?.async('string')).not.toContain('custDataLst');
		expect(await listPptxCustomXmlParts(removed.bytes)).toHaveLength(1);
	});

	it('removes the entries of shapes with the part', async () => {
		const added = await setPptxCustomXmlPart(await createTestPptxBytes(1), xml('x'), 0);
		const zip = await openZip(added.bytes);
		const part = (await readSlideParts(zip))[0]?.part ?? '';
		const slide = (await zip.file(part)?.async('string')) ?? '';
		const entry = /<p:custDataLst>.*?<\/p:custDataLst>/u.exec(slide)?.[0] ?? '';
		const nested = slide.replace(
			/(<p:sp>.*?)(?:<p:nvPr\/>|<p:nvPr>(.*?)<\/p:nvPr>)/su,
			(_all, start: string, inner = '') => `${start}<p:nvPr>${inner}${entry}</p:nvPr>`,
		);
		expect(nested.split('<p:custData ')).toHaveLength(3);
		zip.file(part, nested);
		const bytes = await zip.generateAsync({ type: 'uint8array' });
		const removed = await removePptxCustomXmlPart(bytes, { storeId: added.storeId }, 0);
		const after = await (await openZip(removed.bytes)).file(part)?.async('string');
		expect(after).not.toContain('custData');
	});

	it('removes the entries of a strict slide with the part', async () => {
		const added = await setPptxCustomXmlPart(await createTestPptxBytes(1), xml('x'), 0);
		const zip = await openZip(added.bytes);
		const part = (await readSlideParts(zip))[0]?.part ?? '';
		const slide = (await zip.file(part)?.async('string')) ?? '';
		const base = 'http://schemas.openxmlformats.org/';
		const strict = 'http://purl.oclc.org/ooxml/';
		zip.file(
			part,
			slide
				.replace(`${base}presentationml/2006/main`, `${strict}presentationml/main`)
				.replace(
					`${base}officeDocument/2006/relationships`,
					`${strict}officeDocument/relationships`,
				),
		);
		expect(await zip.file(part)?.async('string')).toContain('purl.oclc.org');
		const removed = await removePptxCustomXmlPart(
			await zip.generateAsync({ type: 'uint8array' }),
			{ storeId: added.storeId },
			0,
		);
		const after = await (await openZip(removed.bytes)).file(part)?.async('string');
		expect(after).not.toContain('custData');
	});

	it('is registered with the other tools', async () => {
		const tool = pptxTools.find(({ name }) => name === 'set_custom_xml_part');
		if (tool?.kind !== 'edit') throw new Error('Not an edit tool');
		const result = await tool.run(await createTestPptxBytes(1), { xml: xml('x') });
		expect(result).toMatchObject({ namespace: 'urn:example', outputExtension: '.pptx' });
		await expect(tool.run(await createTestPptxBytes(1), { xml: '<d/>' })).rejects.toThrow();
	});
});

describe('tags', () => {
	it('writes, replaces and removes the tags of a slide and of a shape', async () => {
		const zip = await openZip(await createTestPptxBytes(1));
		const part = (await readSlideParts(zip))[0]?.part ?? '';
		const shapeId = /<p:cNvPr id="(\d+)" name="[^"]*(?:Text|Box)/u.exec(
			(await zip.file(part)?.async('string')) ?? '',
		)?.[1];
		const owners = [{ part: PRESENTATION_PART }, { part }, { part, shapeId }];
		for (const [index, owner] of owners.entries())
			await writeOwnerTags(zip, owner, [{ name: 'N', value: `<${index}>` }]);
		for (const [index, owner] of owners.entries())
			expect(await readOwnerTags(zip, owner)).toEqual([{ name: 'N', value: `<${index}>` }]);
		await writeOwnerTags(zip, owners[1] ?? { part }, []);
		expect(await readOwnerTags(zip, { part })).toEqual([]);
		expect(await readOwnerTags(zip, { part, shapeId })).toHaveLength(1);
		expect(await loads(await zip.generateAsync({ type: 'uint8array' }))).toBe(1);
	});

	it('does not change the tags of a copy that shares the part', async () => {
		const zip = await openZip(await createTestPptxBytes(1));
		const part = (await readSlideParts(zip))[0]?.part ?? '';
		await writeOwnerTags(zip, { part: PRESENTATION_PART }, [{ name: 'A', value: '1' }]);
		await writeOwnerTags(zip, { part }, [{ name: 'B', value: '1' }]);
		const rels = part.replace('slides/', 'slides/_rels/') + '.rels';
		const shared = (await zip.file(rels)?.async('string'))?.replace('tag2.xml', 'tag1.xml');
		zip.file(rels, shared ?? '');
		await writeOwnerTags(zip, { part }, [{ name: 'C', value: '2' }]);
		expect(await readOwnerTags(zip, { part: PRESENTATION_PART })).toEqual([
			{ name: 'A', value: '1' },
		]);
		expect(await readOwnerTags(zip, { part })).toEqual([{ name: 'C', value: '2' }]);
	});

	it('finds no tags on a shape the part does not have', async () => {
		const zip = await openZip(await createTestPptxBytes(1));
		const part = (await readSlideParts(zip))[0]?.part ?? '';
		expect(await readOwnerTags(zip, { part, shapeId: '9999' })).toEqual([]);
	});
});
