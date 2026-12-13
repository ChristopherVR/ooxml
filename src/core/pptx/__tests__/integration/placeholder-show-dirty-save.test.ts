/**
 * Placeholder identity and show settings a dirty save rebuilds from the model: a shape's `p:ph`
 * (its `type` from ST_PlaceholderType, `idx`, `orient`, `sz` and `hasCustomPrompt`), the
 * presenter's pen colour as a scheme colour (`p:showPr/p:penClr`) and a browsed show's hidden
 * scrollbar (`p:browse/@showScrollbar`). Each must come back as authored when the slides and the
 * presentation properties are written again without any edit, and again from that result.
 */
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';

import { PresentationBuilder } from '../../core/builders/sdk/PresentationBuilder';
import { PptxHandler } from '../../core/PptxHandler';

const NS =
	'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"';
const placeholder = (id: number, ph: string, text: string, y: number) =>
	`<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="${text}"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr>${ph}</p:nvPr></p:nvSpPr><p:spPr><a:xfrm><a:off x="457200" y="${y}"/><a:ext cx="4572000" cy="914400"/></a:xfrm></p:spPr><p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US"/><a:t>${text}</a:t></a:r></a:p></p:txBody></p:sp>`;
const SLIDE = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><p:sld ${NS}><p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>${placeholder(2, '<p:ph type="title"/>', 'Title', 457200)}${placeholder(3, '<p:ph type="body" orient="vert" sz="half" idx="13" hasCustomPrompt="1"/>', 'Body', 1600200)}${placeholder(4, '<p:ph type="sldNum" sz="quarter" idx="12"/>', 'Number', 2743200)}</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sld>`;
const SHOW =
	'<p:showPr loop="1" showNarration="1"><p:browse showScrollbar="0"/><p:penClr><a:schemeClr val="accent2"/></p:penClr></p:showPr>';

async function deck(): Promise<ArrayBuffer> {
	const { handler, data, createSlide } = await PresentationBuilder.create();
	data.slides.push(createSlide('Blank').build());
	const zip = await JSZip.loadAsync(await handler.save(data.slides));
	const slidePath = Object.keys(zip.files).find((path) =>
		/^ppt\/slides\/slide\d+\.xml$/.test(path),
	)!;
	zip.file(slidePath, SLIDE);
	const props = await zip.file('ppt/presProps.xml')!.async('string');
	zip.file(
		'ppt/presProps.xml',
		props
			.replace(/<p:showPr\b[\s\S]*?(?:<\/p:showPr>|\/>)/, '')
			.replace(/(<p:presentationPr\b[^>]*>)/, `$1${SHOW}`),
	);
	return (await zip.generateAsync({ type: 'uint8array' })).buffer as ArrayBuffer;
}

async function save(bytes: ArrayBuffer): Promise<ArrayBuffer> {
	const handler = new PptxHandler();
	const data = await handler.load(bytes);
	for (const slide of data.slides) slide.isDirty = true;
	const saved = await handler.save(data.slides, {
		presentationProperties: data.presentationProperties,
	});
	return saved.buffer.slice(saved.byteOffset, saved.byteOffset + saved.byteLength) as ArrayBuffer;
}

async function parts(bytes: ArrayBuffer): Promise<{ slide: string; props: string }> {
	const zip = await JSZip.loadAsync(bytes);
	const slidePath = Object.keys(zip.files).find((path) =>
		/^ppt\/slides\/slide\d+\.xml$/.test(path),
	)!;
	return {
		slide: await zip.file(slidePath)!.async('string'),
		props: await zip.file('ppt/presProps.xml')!.async('string'),
	};
}

function expectSaved({ slide, props }: { slide: string; props: string }): void {
	expect(slide).toMatch(/<p:ph\b[^>]*type="title"/);
	expect(slide).toMatch(
		/<p:ph\b(?=[^>]*type="body")(?=[^>]*orient="vert")(?=[^>]*sz="half")(?=[^>]*idx="13")(?=[^>]*hasCustomPrompt="1")/,
	);
	expect(slide).toMatch(/<p:ph\b(?=[^>]*type="sldNum")(?=[^>]*sz="quarter")(?=[^>]*idx="12")/);
	expect(props).toMatch(/<p:browse\b[^>]*showScrollbar="0"/);
	expect(props).toMatch(/<p:penClr>\s*<a:schemeClr val="accent2"\s*\/?>/);
}

describe('placeholders and show settings through a dirty save', () => {
	it('keeps placeholder type and index, the pen colour and the hidden scrollbar', async () => {
		expectSaved(await parts(await save(await deck())));
	});

	it('keeps them through a second dirty save of the saved deck', async () => {
		expectSaved(await parts(await save(await save(await deck()))));
	});
});
