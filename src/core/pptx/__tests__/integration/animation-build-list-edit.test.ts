/**
 * Construct-level edit evidence for two `p:bldLst` entries.
 *
 * - `p:bldP/p:tmplLst/p:tmpl[@lvl]` (CT_TLTemplateList, CT_TLTemplate): the
 *   per-level templates of an editor-owned paragraph build are the model's
 *   `PptxElementAnimation.buildTemplates`. Editing that list on a slide that
 *   already has a `p:timing` tree takes the surgical writer
 *   (`reconcileBuildList`), which rewrites the build's `p:tmplLst` from it.
 * - `p:bldDgm` (a whole-diagram build): nothing in the editor models or writes
 *   it. Editing the diagram's own effect leaves the entry as authored.
 */
import { readFileSync } from 'node:fs';
import { fileURLToPath } from 'node:url';

import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';

import { PresentationBuilder } from '../../core/builders/sdk/PresentationBuilder';
import type { XmlObject } from '../../core/types';
import { editNativeEffectTiming, PptxHandler } from '../../index';
import type { PptxData, PptxElementAnimation } from '../../index';

const buffer = (bytes: Uint8Array) =>
	bytes.buffer.slice(bytes.byteOffset, bytes.byteOffset + bytes.byteLength) as ArrayBuffer;

const slideXml = async (bytes: Uint8Array, slide = 1) =>
	(await JSZip.loadAsync(bytes)).file(`ppt/slides/slide${slide}.xml`)!.async('string');

const tnLst = (id: string, presetId: string): XmlObject => ({
	'p:par': { 'p:cTn': { '@_id': id, '@_presetID': presetId, '@_presetClass': 'entr' } },
});

/** A saved deck whose one text box has an editor-owned by-paragraph fade with a level-1 template. */
async function savedBuildDeck(): Promise<{ bytes: Uint8Array; text: string }> {
	const { handler, data, createSlide } = await PresentationBuilder.create();
	const builder = createSlide('Blank').addText('First\nSecond', {
		x: 10,
		y: 10,
		width: 200,
		height: 80,
	});
	const text = builder.getLastElement()!;
	builder.addAnimation(text.id, { preset: 'fadeIn' });
	data.slides.push(builder.build());
	const animation = data.slides[0]!.animations!.find((anim) => anim.elementId === text.id)!;
	animation.sequence = 'byParagraph';
	animation.buildTemplates = [
		{ level: 1, timeNodeList: tnLst('9', '1'), rawXml: { '@_lvl': '1' } },
	];
	return { bytes: await handler.save(data.slides), text: 'First' };
}

function textAnimation(data: PptxData, startsWith: string): PptxElementAnimation {
	const element = data.slides[0]!.elements.find(
		(el) => 'text' in el && String(el.text ?? '').startsWith(startsWith),
	)!;
	const animation = data.slides[0]!.animations?.find((anim) => anim.elementId === element.id);
	if (!animation) throw new Error('animation not found');
	return animation;
}

describe('p:tmplLst edits on a slide that already has timing', () => {
	it('rewrites the build templates from the edited list and reloads them', async () => {
		const seed = await savedBuildDeck();
		const handler = new PptxHandler();
		const data = await handler.load(buffer(seed.bytes));
		expect(await slideXml(seed.bytes)).toContain('<p:timing>');
		const animation = textAnimation(data, seed.text);
		expect(animation.buildTemplates?.map((entry) => entry.level)).toEqual([1]);

		// Retarget the template to level 2 and add a level-3 template beside it.
		animation.buildTemplates = [
			{ ...animation.buildTemplates![0]!, level: 2 },
			{ level: 3, timeNodeList: tnLst('12', '10') },
		];
		data.slides[0]!.isDirty = true;
		const saved = await handler.save(data.slides);
		const xml = await slideXml(saved);
		const tmplLst = xml.match(/<p:tmplLst>[\s\S]*?<\/p:tmplLst>/)?.[0] ?? '';
		expect(tmplLst).toMatch(/<p:tmpl lvl="2">/);
		expect(tmplLst).toMatch(/<p:tmpl lvl="3">/);
		expect(tmplLst).not.toMatch(/lvl="1"/);
		// The build entry keeps its paragraph build.
		expect(xml).toMatch(/<p:bldP\b[^>]*build="p"/);

		const reloaded = textAnimation(await new PptxHandler().load(buffer(saved)), seed.text);
		expect(reloaded.entrance).toBe('fadeIn');
		expect(reloaded.sequence).toBe('byParagraph');
		expect(reloaded.buildTemplates?.map((entry) => entry.level)).toEqual([2, 3]);
		expect(reloaded.buildTemplates?.[0]?.timeNodeList).toStrictEqual(tnLst('9', '1'));
		expect(reloaded.buildTemplates?.[1]?.timeNodeList).toStrictEqual(tnLst('12', '10'));
	});

	it('removes p:tmplLst when the edited build has no templates left', async () => {
		const seed = await savedBuildDeck();
		const handler = new PptxHandler();
		const data = await handler.load(buffer(seed.bytes));
		textAnimation(data, seed.text).buildTemplates = [];
		data.slides[0]!.isDirty = true;
		const saved = await handler.save(data.slides);
		const xml = await slideXml(saved);
		expect(xml).not.toContain('p:tmplLst');
		expect(xml).toMatch(/<p:bldP\b[^>]*build="p"/);
		const reloaded = textAnimation(await new PptxHandler().load(buffer(saved)), seed.text);
		expect(reloaded.buildTemplates ?? []).toEqual([]);
		expect(reloaded.sequence).toBe('byParagraph');
	});
});

const smartArtFixture = fileURLToPath(
	new URL('../fixtures/e2e/smartart-build-reveal.pptx', import.meta.url),
);

describe('p:bldDgm when the diagram effect is edited', () => {
	it('keeps the whole-diagram build entry through a duration edit of the diagram effect', async () => {
		const zip = await JSZip.loadAsync(readFileSync(smartArtFixture));
		const source = await zip.file('ppt/slides/slide1.xml')!.async('string');
		zip.file(
			'ppt/slides/slide1.xml',
			source.replace(
				'<p:bldLst>',
				'<p:bldLst><p:bldDgm spid="87" grpId="1" uiExpand="1" bld="lvlOne"/>',
			),
		);
		const handler = new PptxHandler();
		const data = await handler.load(buffer(await zip.generateAsync({ type: 'uint8array' })));
		const slide = data.slides[0]!;
		const patch = editNativeEffectTiming(slide.rawTiming!, slide.nativeAnimations!, 5, {
			field: 'duration',
			value: 900,
		});
		expect(patch).toBeDefined();
		slide.rawTiming = patch!.rawTiming;
		slide.nativeAnimations = patch!.nativeAnimations;
		slide.isDirty = true;
		const saved = await handler.save(data.slides);
		const xml = await slideXml(saved);

		// The edit landed on the diagram effect's fade.
		expect(xml).toMatch(/<p:cTn id="7" dur="900"/);
		// The whole-diagram build entry and its sibling graphic build are as authored.
		const list = xml.match(/<p:bldLst>[\s\S]*?<\/p:bldLst>/)?.[0] ?? '';
		expect(list).toMatch(
			/<p:bldDgm\b(?=[^>]*spid="87")(?=[^>]*grpId="1")(?=[^>]*uiExpand="1")(?=[^>]*bld="lvlOne")/,
		);
		expect(list).toMatch(/<p:bldGraphic\b[^>]*spid="87"/);

		const reloaded = (await new PptxHandler().load(buffer(saved))).slides[0]!;
		const diagramEffects = (reloaded.nativeAnimations ?? []).filter((anim) => anim.nodeId === 5);
		expect(diagramEffects).toContainEqual(
			expect.objectContaining({ durationMs: 900, smartArtBuild: 'lvlOne' }),
		);
	});
});
