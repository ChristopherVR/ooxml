/**
 * Construct-level edit evidence for the common behaviour attributes
 * (`p:cBhvr/@additive`, `@accumulate`, `@xfrmType`, `@override`) and
 * `p:anim/@calcmode`.
 *
 * None of them is a control of the editor. `editNativeBehaviorAttributes` sets them on an
 * imported effect from code. What the editor itself does:
 *
 * - Authoring an entrance or exit preset (or changing an effect's preset)
 *   writes PowerPoint's own behaviour tree for that preset
 *   (`animation-behavior-captured.ts`), which carries the attribute values
 *   PowerPoint writes: Fly In's `additive="base"`, Color Typewriter's
 *   `override="childStyle"` and `calcmode="discrete"`. No preset writes
 *   `accumulate` or `xfrmType`.
 * - Editing an imported effect's timing (its duration, through
 *   `editNativeEffectTiming`, what the Animations ribbon calls) rescales the
 *   behaviours in place, so every attribute the deck authored stays.
 */
import { readFileSync } from 'node:fs';
import { fileURLToPath } from 'node:url';

import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';

import { editNativeBehaviorAttributes, editNativeEffectTiming, PptxHandler } from '../../index';
import type { PptxAnimationPreset, PptxData, PptxElement, PptxNativeAnimation } from '../../index';

const fixture = fileURLToPath(
	new URL('../fixtures/e2e/accessibility-images.pptx', import.meta.url),
);
const NS =
	'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"';
const shape = (id: number, name: string, x: number) =>
	`<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="${name}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="${x}" y="457200"/><a:ext cx="1828800" cy="914400"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr><p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US"/><a:t>${name}</a:t></a:r></a:p></p:txBody></p:sp>`;
const cond = (delay = '0') => `<p:stCondLst><p:cond delay="${delay}"/></p:stCondLst>`;
const visible = (id: number, spid: number) =>
	`<p:set><p:cBhvr><p:cTn id="${id}" dur="1" fill="hold">${cond()}</p:cTn><p:tgtEl><p:spTgt spid="${spid}"/></p:tgtEl><p:attrNameLst><p:attrName>style.visibility</p:attrName></p:attrNameLst></p:cBhvr><p:to><p:strVal val="visible"/></p:to></p:set>`;
/** A Fade entrance (preset 10) whose opacity behaviour carries all five attributes. */
const FADE = `<p:par><p:cTn id="5" presetID="10" presetClass="entr" presetSubtype="0" fill="hold" nodeType="clickEffect">${cond()}<p:childTnLst>${visible(6, 2)}<p:anim calcmode="discrete" valueType="num"><p:cBhvr additive="sum" accumulate="always" xfrmType="img" override="childStyle"><p:cTn id="7" dur="500"/><p:tgtEl><p:spTgt spid="2"/></p:tgtEl><p:attrNameLst><p:attrName>style.opacity</p:attrName></p:attrNameLst></p:cBhvr><p:tavLst><p:tav tm="0"><p:val><p:fltVal val="0"/></p:val></p:tav><p:tav tm="100000"><p:val><p:fltVal val="1"/></p:val></p:tav></p:tavLst></p:anim></p:childTnLst></p:cTn></p:par>`;
const CLICK = `<p:par><p:cTn id="3" fill="hold">${cond('indefinite')}<p:childTnLst><p:par><p:cTn id="4" fill="hold">${cond()}<p:childTnLst>${FADE}</p:childTnLst></p:cTn></p:par></p:childTnLst></p:cTn></p:par>`;
const TIMING = `<p:timing><p:tnLst><p:par><p:cTn id="1" dur="indefinite" restart="never" nodeType="tmRoot"><p:childTnLst><p:seq concurrent="1" nextAc="seek"><p:cTn id="2" dur="indefinite" nodeType="mainSeq"><p:childTnLst>${CLICK}</p:childTnLst></p:cTn><p:prevCondLst><p:cond evt="onPrev" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:prevCondLst><p:nextCondLst><p:cond evt="onNext" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:nextCondLst></p:seq></p:childTnLst></p:cTn></p:par></p:tnLst></p:timing>`;
const slide = (timing: string) =>
	`<?xml version="1.0" encoding="UTF-8" standalone="yes"?><p:sld ${NS}><p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>${shape(2, 'Faded', 457200)}${shape(3, 'Flyer', 3200400)}${shape(4, 'Typed', 5943600)}</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>${timing}</p:sld>`;

const buffer = (bytes: Uint8Array) =>
	bytes.buffer.slice(bytes.byteOffset, bytes.byteOffset + bytes.byteLength) as ArrayBuffer;

async function load(timing: string): Promise<{ handler: PptxHandler; data: PptxData }> {
	const zip = await JSZip.loadAsync(readFileSync(fixture));
	zip.file('ppt/slides/slide1.xml', slide(timing));
	const handler = new PptxHandler();
	const data = await handler.load(buffer(await zip.generateAsync({ type: 'uint8array' })));
	return { handler, data };
}

const slideXml = async (bytes: Uint8Array) =>
	(await JSZip.loadAsync(bytes)).file('ppt/slides/slide1.xml')!.async('string');

function byName(elements: readonly PptxElement[], name: string): PptxElement {
	const found = elements.find((element) => element.name === name);
	if (!found) throw new Error(`missing element ${name}`);
	return found;
}

/** The reloaded native records targeting the shape called `name`. */
function nativeFor(data: PptxData, name: string): PptxNativeAnimation[] {
	const slideData = data.slides[0]!;
	const id = byName(slideData.elements, name).id;
	return (slideData.nativeAnimations ?? []).filter((anim) => anim.targetId === id);
}

describe('behaviour attributes when an existing effect is edited', () => {
	it('keeps additive, accumulate, xfrmType, override and calcmode through a duration edit', async () => {
		const { handler, data } = await load(TIMING);
		const slideData = data.slides[0]!;
		const target = byName(slideData.elements, 'Faded');
		const effect = slideData.nativeAnimations?.find(
			(anim) => anim.targetId === target.id && anim.presetClass === 'entr',
		);
		expect(effect?.nodeId).toBe(5);
		const patch = editNativeEffectTiming(
			slideData.rawTiming!,
			slideData.nativeAnimations!,
			effect!.nodeId!,
			{ field: 'duration', value: 1000 },
		);
		expect(patch).toBeDefined();
		slideData.rawTiming = patch!.rawTiming;
		slideData.nativeAnimations = patch!.nativeAnimations;
		slideData.isDirty = true;
		const saved = await handler.save(data.slides);
		const xml = await slideXml(saved);

		// The edit landed: the opacity behaviour is rescaled from 500 ms to 1000 ms.
		expect(xml).toMatch(/<p:cBhvr\b[^>]*>\s*<p:cTn id="7" dur="1000"/);
		// ...and every authored attribute on that behaviour is still there.
		expect(xml).toMatch(/<p:anim\b[^>]*calcmode="discrete"/);
		expect(xml).toMatch(
			/<p:cBhvr\b(?=[^>]*additive="sum")(?=[^>]*accumulate="always")(?=[^>]*xfrmType="img")(?=[^>]*override="childStyle")/,
		);
		// The sibling visibility toggle keeps its own 1 ms clock.
		expect(xml).toMatch(/<p:cTn id="6" dur="1" fill="hold">/);

		const reloaded = await new PptxHandler().load(buffer(saved));
		expect(nativeFor(reloaded, 'Faded')).toContainEqual(
			expect.objectContaining({
				calcMode: 'discrete',
				cBhvrAdditive: 'sum',
				cBhvrAccumulate: 'always',
				cBhvrXfrmType: 'img',
				cBhvrOverride: 'childStyle',
			}),
		);
	});
});

describe('behaviour attributes set from code', () => {
	it('sets, removes and saves them on the value behaviours of one effect', async () => {
		const { handler, data } = await load(TIMING);
		const slideData = data.slides[0]!;
		const before = slideData.rawTiming!;
		const patch = editNativeBehaviorAttributes(before, slideData.nativeAnimations!, 5, {
			accumulate: 'none',
			xfrmType: 'point',
			override: null,
			calcMode: 'lin',
		});
		expect(patch).toBeDefined();
		expect(JSON.stringify(before)).toContain('childStyle');
		slideData.rawTiming = patch!.rawTiming;
		slideData.nativeAnimations = patch!.nativeAnimations;
		slideData.isDirty = true;
		const saved = await handler.save(data.slides);
		const xml = await slideXml(saved);
		expect(xml).toMatch(
			/<p:cBhvr\b(?=[^>]*additive="sum")(?=[^>]*accumulate="none")(?=[^>]*xfrmType="point")/,
		);
		expect(xml).not.toContain('override=');
		// The visibility switch before it carries none of them.
		expect(xml).toMatch(/<p:set>\s*<p:cBhvr>/);

		const [effect] = nativeFor(await new PptxHandler().load(buffer(saved)), 'Faded');
		expect(effect).toMatchObject({
			calcMode: 'lin',
			cBhvrAdditive: 'sum',
			cBhvrAccumulate: 'none',
			cBhvrXfrmType: 'point',
		});
		expect(effect?.cBhvrOverride).toBeUndefined();
	});

	it('refuses an unknown effect, a value outside the schema and an edit that changes nothing', async () => {
		const { data } = await load(TIMING);
		const { rawTiming, nativeAnimations } = data.slides[0]!;
		const edit = (nodeId: number, value: Parameters<typeof editNativeBehaviorAttributes>[3]) =>
			editNativeBehaviorAttributes(rawTiming!, nativeAnimations!, nodeId, value);
		expect(edit(99, { accumulate: 'none' })).toBeUndefined();
		expect(edit(5, { accumulate: 'sometimes' as 'none' })).toBeUndefined();
		expect(edit(5, { accumulate: 'always' })).toBeUndefined();
		expect(edit(5, {})).toBeUndefined();
	});
});

describe('behaviour attributes written by authored presets', () => {
	it("writes Fly In's additive and Color Typewriter's override and discrete calcmode", async () => {
		const { handler, data } = await load('');
		const slideData = data.slides[0]!;
		const flyer = byName(slideData.elements, 'Flyer');
		const typed = byName(slideData.elements, 'Typed');
		slideData.animations = [
			{ elementId: flyer.id, entrance: 'flyIn', durationMs: 500 },
			// The Add Animation picker stores a catalogue id for presets outside the typed names.
			{ elementId: typed.id, entrance: 'entr.27' as PptxAnimationPreset, durationMs: 500 },
		];
		slideData.isDirty = true;
		const saved = await handler.save(data.slides);
		const xml = await slideXml(saved);
		expect(xml).toMatch(/<p:cBhvr\b[^>]*additive="base"/);
		expect(xml).toMatch(/<p:cBhvr\b[^>]*override="childStyle"/);
		expect(xml).toMatch(/<p:anim\b[^>]*calcmode="discrete"/);
		// No preset authors these two.
		expect(xml).not.toMatch(/\baccumulate="/);
		expect(xml).not.toMatch(/\bxfrmType="/);

		const reloaded = await new PptxHandler().load(buffer(saved));
		expect(nativeFor(reloaded, 'Flyer')).toContainEqual(
			expect.objectContaining({ presetId: 2, cBhvrAdditive: 'base' }),
		);
		expect(nativeFor(reloaded, 'Typed')).toContainEqual(
			expect.objectContaining({ presetId: 27, cBhvrOverride: 'childStyle', calcMode: 'discrete' }),
		);
		// The shapes the effects animate are untouched.
		expect(byName(reloaded.slides[0]!.elements, 'Flyer').x).toBeCloseTo(flyer.x);
		expect(byName(reloaded.slides[0]!.elements, 'Typed').x).toBeCloseTo(typed.x);
	});
});
