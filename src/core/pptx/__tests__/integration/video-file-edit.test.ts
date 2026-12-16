/**
 * Construct-level edit evidence for a video picture's file reference
 * (`p:nvPr/a:videoFile`, CT_VideoFile).
 *
 * - Inserting a video (a media element with embedded bytes) writes a new
 *   `a:videoFile` whose `r:link` points at the embedded media part.
 * - Editing an existing linked video's frame keeps its `a:videoFile` and the
 *   external relationship to the clip as authored.
 *
 * The editor has no command to retarget an existing reference or to author a
 * new linked (`TargetMode="External"`) clip.
 */
import { readFileSync } from 'node:fs';
import { fileURLToPath } from 'node:url';

import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';

import { createMediaElement } from '../../core/builders/sdk';
import type { MediaPptxElement } from '../../core/types';
import { PptxHandler } from '../../index';

const fixture = fileURLToPath(
	new URL('../fixtures/e2e/accessibility-images.pptx', import.meta.url),
);
const CLIP = 'https://example.com/clip.mp4';
const NS =
	'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"';
const VIDEO = `<p:pic><p:nvPicPr><p:cNvPr id="3" name="Clip"><a:hlinkClick r:id="" action="ppaction://media"/></p:cNvPr><p:cNvPicPr><a:picLocks noChangeAspect="1"/></p:cNvPicPr><p:nvPr><a:videoFile r:link="rId4"/></p:nvPr></p:nvPicPr><p:blipFill><a:blip r:embed="rId2"/><a:stretch><a:fillRect/></a:stretch></p:blipFill><p:spPr><a:xfrm><a:off x="4572000" y="914400"/><a:ext cx="2286000" cy="1714500"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:pic>`;
const SLIDE = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><p:sld ${NS}><p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>${VIDEO}</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sld>`;
const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const RELS = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${REL}/slideLayout" Target="../slideLayouts/slideLayout1.xml"/><Relationship Id="rId2" Type="${REL}/image" Target="../media/image1.png"/><Relationship Id="rId4" Type="${REL}/video" Target="${CLIP}" TargetMode="External"/></Relationships>`;
/** A few bytes are enough: the writer embeds the payload as given. */
const MP4 = `data:video/mp4;base64,${btoa('\u0000\u0000\u0000\u0018ftypmp42')}`;

const buffer = (bytes: Uint8Array) =>
	bytes.buffer.slice(bytes.byteOffset, bytes.byteOffset + bytes.byteLength) as ArrayBuffer;

async function deck(): Promise<ArrayBuffer> {
	const zip = await JSZip.loadAsync(readFileSync(fixture));
	zip.file('ppt/slides/slide1.xml', SLIDE);
	zip.file('ppt/slides/_rels/slide1.xml.rels', RELS);
	return buffer(await zip.generateAsync({ type: 'uint8array' }));
}

interface Relationship {
	target: string;
	type: string;
	external: boolean;
}

async function savedSlide(bytes: Uint8Array) {
	const zip = await JSZip.loadAsync(bytes);
	const xml = await zip.file('ppt/slides/slide1.xml')!.async('string');
	const rels = await zip.file('ppt/slides/_rels/slide1.xml.rels')!.async('string');
	const relationship = (id: string | undefined): Relationship | undefined => {
		const tag = [...rels.matchAll(/<Relationship\b[^>]*>/g)]
			.map(([entry]) => entry)
			.find((entry) => entry.includes(`Id="${id}"`));
		if (!tag) return undefined;
		return {
			target: tag.match(/Target="([^"]+)"/)?.[1] ?? '',
			type: tag.match(/Type="([^"]+)"/)?.[1] ?? '',
			external: tag.includes('TargetMode="External"'),
		};
	};
	const videoLinks = [...xml.matchAll(/<a:videoFile\b[^>]*r:link="([^"]+)"/g)].map(([, id]) => id);
	return { zip, xml, relationship, videoLinks };
}

function videos(slide: { elements: readonly { type: string }[] }): MediaPptxElement[] {
	return slide.elements.filter(
		(element): element is MediaPptxElement =>
			element.type === 'media' && (element as MediaPptxElement).mediaType === 'video',
	);
}

describe('a:videoFile edits', () => {
	it('keeps a linked video reference and its external clip through a frame edit', async () => {
		const handler = new PptxHandler();
		const data = await handler.load(await deck());
		const [clip] = videos(data.slides[0]!);
		expect(clip?.isLinked).toBe(true);
		clip!.x += 40;
		data.slides[0]!.isDirty = true;
		const saved = await handler.save(data.slides);

		const { xml, relationship, videoLinks } = await savedSlide(saved);
		expect(videoLinks).toHaveLength(1);
		expect(relationship(videoLinks[0])).toEqual({
			target: CLIP,
			type: `${REL}/video`,
			external: true,
		});
		expect(xml).toMatch(/<a:off x="4953000" y="914400"/);

		const [reloaded] = videos((await new PptxHandler().load(buffer(saved))).slides[0]!);
		expect(reloaded).toMatchObject({ isLinked: true, x: clip!.x });
	});

	it('writes a new a:videoFile pointing at the embedded part when a video is inserted', async () => {
		const handler = new PptxHandler();
		const data = await handler.load(await deck());
		const inserted = createMediaElement('video', MP4, { x: 40, y: 40, width: 320, height: 180 });
		data.slides[0]!.elements.push(inserted);
		data.slides[0]!.isDirty = true;
		const saved = await handler.save(data.slides);

		const { zip, relationship, videoLinks } = await savedSlide(saved);
		expect(videoLinks).toHaveLength(2);
		const targets = videoLinks.map((id) => relationship(id));
		// The authored linked clip is untouched...
		expect(targets).toContainEqual({ target: CLIP, type: `${REL}/video`, external: true });
		// ...and the inserted video references its own embedded part.
		const embedded = targets.find((entry) => entry && !entry.external);
		expect(embedded?.type).toBe(`${REL}/video`);
		expect(embedded?.target).toMatch(/^\.\.\/media\/[^/]+\.mp4$/);
		expect(zip.file(embedded!.target.replace(/^\.\.\//, 'ppt/'))).not.toBeNull();

		const reloaded = videos((await new PptxHandler().load(buffer(saved))).slides[0]!);
		expect(reloaded).toHaveLength(2);
		expect(reloaded.filter((video) => video.isLinked)).toHaveLength(1);
		expect(reloaded.find((video) => !video.isLinked)?.mediaPath).toBe(
			embedded!.target.replace(/^\.\.\//, 'ppt/'),
		);
	});
});
