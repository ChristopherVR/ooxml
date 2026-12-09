import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';

import { PptxHandler, PresentationBuilder } from '../../index';
import { at, must } from '../../test-support/access';

const RELS_PATH = 'ppt/_rels/presentation.xml.rels';
const TYPES_PATH = '[Content_Types].xml';
const REVISION_PATH = 'ppt/revisionInfo.xml';
const REVISION_TYPE = 'application/vnd.ms-powerpoint.revisioninfo+xml';
const REVISION_REL = 'http://schemas.microsoft.com/office/2015/10/relationships/revisionInfo';
// MS-PPTX 2.1.2 and 5.5: one implicit internal relationship and a p1510:revInfo root.
const REVISION_XML = `<?xml version="1.0" encoding="UTF-8"?>
<p1510:revInfo xmlns:p1510="http://schemas.microsoft.com/office/powerpoint/2015/10/main">
  <p1510:revLst>
    <p1510:client id="Fixture One" v="7" vWet="2" dt="2025-02-03T04:05:06Z"/>
    <p1510:client id="Fixture Two" dt="2025-02-04T04:05:06Z"/>
  </p1510:revLst>
</p1510:revInfo>`;

async function makeDeck(withRevision: boolean): Promise<Uint8Array> {
	const { handler, data, createSlide } = await PresentationBuilder.create();
	data.slides.push(createSlide('Blank').setName('First').build());
	data.slides.push(createSlide('Blank').setName('Second').build());
	const seed = await handler.save(data.slides);
	if (!withRevision) {
		return seed;
	}
	const zip = await JSZip.loadAsync(seed);
	const rels = await must(zip.file(RELS_PATH), RELS_PATH).async('string');
	const types = await must(zip.file(TYPES_PATH), TYPES_PATH).async('string');
	zip.file(
		RELS_PATH,
		rels.replace(
			'</Relationships>',
			`<Relationship Id="rIdRevisionInfo" Type="${REVISION_REL}" Target="revisionInfo.xml"/></Relationships>`,
		),
	);
	zip.file(
		TYPES_PATH,
		types.replace(
			'</Types>',
			`<Override PartName="/${REVISION_PATH}" ContentType="${REVISION_TYPE}"/></Types>`,
		),
	);
	zip.file(REVISION_PATH, REVISION_XML);
	return zip.generateAsync({ type: 'uint8array' });
}

async function verifyRevisionPart(bytes: Uint8Array, expected: boolean): Promise<void> {
	const zip = await JSZip.loadAsync(bytes, { checkCRC32: true });
	const rels = await must(zip.file(RELS_PATH), RELS_PATH).async('string');
	const types = await must(zip.file(TYPES_PATH), TYPES_PATH).async('string');
	const part = zip.file(REVISION_PATH);
	const relationship = [...rels.matchAll(/<Relationship\b[^>]*>/gu)]
		.map(([element]) => element)
		.filter((element) => element.includes(`Type="${REVISION_REL}"`));
	const override = [...types.matchAll(/<Override\b[^>]*>/gu)]
		.map(([element]) => element)
		.filter((element) => element.includes(`PartName="/${REVISION_PATH}"`));
	if (!expected) {
		expect(part).toBeNull();
		expect(relationship).toHaveLength(0);
		expect(override).toHaveLength(0);
		return;
	}
	expect(relationship).toHaveLength(1);
	expect(at(relationship, 0)).toContain('Target="revisionInfo.xml"');
	expect(at(relationship, 0)).not.toContain('TargetMode="External"');
	expect(override).toHaveLength(1);
	expect(at(override, 0)).toContain(`ContentType="${REVISION_TYPE}"`);
	expect(await must(part, REVISION_PATH).async('uint8array')).toEqual(
		new TextEncoder().encode(REVISION_XML),
	);
}

describe('PresentationML revision information part', () => {
	it.each([true, false])(
		'preserves the original revision-part state on edits (%s)',
		async (present) => {
			const source = await makeDeck(present);
			await verifyRevisionPart(source, present);
			const handler = new PptxHandler();
			const data = await handler.load(source.buffer as ArrayBuffer);
			expect(data.slides.map(({ name }) => name)).toEqual(['First', 'Second']);

			// Rename a slide and reorder the list, so the save cannot copy the whole deck unchanged.
			const first = at(data.slides, 0);
			first.name = 'Renamed first';
			first.isDirty = true;
			const saved = await handler.save([at(data.slides, 1), first]);
			await verifyRevisionPart(saved, present);

			const reopen = new PptxHandler();
			const reloaded = await reopen.load(saved.buffer as ArrayBuffer);
			expect(reloaded.slides.map(({ name }) => name)).toEqual(['Second', 'Renamed first']);
			await verifyRevisionPart(await reopen.save(reloaded.slides), present);
		},
	);
});
