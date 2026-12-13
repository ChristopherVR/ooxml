/**
 * The Push transition's direction (`p:push/@dir`, ST_TransitionSideDirectionType) follows an edit:
 * changing a loaded Push's direction, or giving a slide a new Push, writes that direction on save
 * and it reloads as set.
 */
import { readFileSync } from 'node:fs';
import { fileURLToPath } from 'node:url';

import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';

import { PptxHandler } from '../../index';

const fixture = fileURLToPath(new URL('../fixtures/table-paragraph-layout.pptx', import.meta.url));
const NS =
	'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"';
const slide = (transition: string) =>
	`<?xml version="1.0" encoding="UTF-8" standalone="yes"?><p:sld ${NS}><p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/></p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>${transition}</p:sld>`;

const buffer = (bytes: Uint8Array) =>
	bytes.buffer.slice(bytes.byteOffset, bytes.byteOffset + bytes.byteLength) as ArrayBuffer;

async function deck(transition: string): Promise<ArrayBuffer> {
	const zip = await JSZip.loadAsync(readFileSync(fixture));
	zip.file('ppt/slides/slide1.xml', slide(transition));
	return buffer(await zip.generateAsync({ type: 'uint8array' }));
}

async function editAndSave(transition: string, direction: string) {
	const handler = new PptxHandler();
	const data = await handler.load(await deck(transition));
	const first = data.slides[0];
	if (!first) throw new Error('no slide');
	first.transition = { ...first.transition, type: 'push', direction };
	first.isDirty = true;
	const saved = await handler.save(data.slides);
	const xml = await (await JSZip.loadAsync(saved)).file('ppt/slides/slide1.xml')!.async('string');
	const reloaded = (await new PptxHandler().load(buffer(saved))).slides[0];
	return { xml, reloaded };
}

describe('Push transition direction', () => {
	it('writes a changed direction on a loaded Push transition', async () => {
		const { xml, reloaded } = await editAndSave(
			'<p:transition><p:push dir="u"/></p:transition>',
			'l',
		);
		expect(xml).toMatch(/<p:push dir="l"(?:\s*\/>|><\/p:push>)/);
		expect(xml).not.toContain('dir="u"');
		expect(reloaded?.transition).toMatchObject({ type: 'push', direction: 'l' });
	});

	it('writes the direction of a newly added Push transition', async () => {
		const { xml, reloaded } = await editAndSave('', 'd');
		expect(xml).toMatch(/<p:transition[^>]*><p:push dir="d"(?:\s*\/>|><\/p:push>)/);
		expect(reloaded?.transition).toMatchObject({ type: 'push', direction: 'd' });
	});
});
