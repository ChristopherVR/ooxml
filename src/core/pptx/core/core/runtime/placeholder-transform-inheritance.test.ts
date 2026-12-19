/**
 * Issue #1144: a placeholder took the master's rotation and flip although its
 * layout (or the slide itself) states a complete `a:xfrm` of its own. An absent
 * `rot` or `flipH` in a stated transform is 0, not "inherit".
 */
import { readFileSync } from 'node:fs';
import { fileURLToPath } from 'node:url';

import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';

import { PptxHandler } from '../../PptxHandler';
import type { PptxElement } from '../../types';

const NS =
	'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"';
const GROUP_PROPS =
	'<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>';
const fixture = fileURLToPath(
	new URL('../../../__tests__/fixtures/e2e/linked-textbox.pptx', import.meta.url),
);

const TURNED =
	'<a:xfrm rot="16200000" flipH="1"><a:off x="0" y="0"/><a:ext cx="300" cy="200"/></a:xfrm>';
const PLAIN = '<a:xfrm><a:off x="914400" y="914400"/><a:ext cx="914400" cy="457200"/></a:xfrm>';

const footer = (xfrm: string, text: string): string =>
	`<p:sp><p:nvSpPr><p:cNvPr id="9" name="Footer"/><p:cNvSpPr/><p:nvPr><p:ph type="ftr" sz="quarter" idx="11"/></p:nvPr></p:nvSpPr><p:spPr>${xfrm}</p:spPr><p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US"/><a:t>${text}</a:t></a:r></a:p></p:txBody></p:sp>`;

async function loadDeck(layoutXfrm: string, slideXfrm: string) {
	const zip = await JSZip.loadAsync(readFileSync(fixture));
	const masterPath = 'ppt/slideMasters/slideMaster1.xml';
	const master = await zip.file(masterPath)!.async('string');
	zip.file(masterPath, master.replace('</p:spTree>', `${footer(TURNED, 'master')}</p:spTree>`));
	zip.file(
		'ppt/slideLayouts/slideLayout1.xml',
		`<p:sldLayout ${NS}><p:cSld><p:spTree>${GROUP_PROPS}${footer(layoutXfrm, 'layout')}</p:spTree></p:cSld></p:sldLayout>`,
	);
	zip.file(
		'ppt/slides/slide1.xml',
		`<p:sld ${NS}><p:cSld><p:spTree>${GROUP_PROPS}${footer(slideXfrm, 'Slide footer')}</p:spTree></p:cSld></p:sld>`,
	);
	zip.file(
		'ppt/slides/_rels/slide1.xml.rels',
		'<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/></Relationships>',
	);
	const handler = new PptxHandler();
	const data = await handler.load(await zip.generateAsync({ type: 'arraybuffer' }));
	return { handler, data };
}

const slideFooter = (elements: PptxElement[]): PptxElement | undefined =>
	elements.find((element) => 'text' in element && element.text === 'Slide footer');

describe('a placeholder transform stated below a turned master placeholder', () => {
	it('is upright when the layout states it without a rotation', async () => {
		const { handler, data } = await loadDeck(PLAIN, '');
		const element = slideFooter(data.slides[0]!.elements);
		expect(element).toMatchObject({ x: 96, y: 96, width: 96, height: 48 });
		expect(element?.rotation ?? 0).toBe(0);
		expect(element?.flipHorizontal ?? false).toBeFalsy();

		const saved = await new PptxHandler().load(
			(await handler.save(data.slides)).slice().buffer as ArrayBuffer,
		);
		expect(slideFooter(saved.slides[0]!.elements)?.rotation ?? 0).toBe(0);
	});

	it('is upright when the slide states it', async () => {
		const { data } = await loadDeck('', PLAIN);
		const element = slideFooter(data.slides[0]!.elements);
		expect(element?.rotation ?? 0).toBe(0);
		expect(element?.flipHorizontal ?? false).toBeFalsy();
	});

	it('is turned like the master when neither states one', async () => {
		const { data } = await loadDeck('', '');
		const element = slideFooter(data.slides[0]!.elements);
		expect(element?.rotation).toBe(270);
		expect(element?.flipHorizontal).toBeTruthy();
	});
});
