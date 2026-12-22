/**
 * A deck animated in PowerPoint keeps its own `p:timing`. When an animated shape is deleted, or
 * replaced by a graphic that keeps its id, no target may name the missing shape or a paragraph of
 * something without paragraphs: PowerPoint offers to repair such a file.
 */
import { readFileSync } from 'node:fs';
import { fileURLToPath } from 'node:url';

import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';

import { shapeTreeIds } from '../../core/services/animation-raw-timing-prune';
import { captureNativeAnimationTemplate } from '../../core/services/animation-paint-template';
import { animationsOnSlide } from '../../editor/render/animations-on-slide';
import { PptxHandler } from '../../index';
import type { PptxElement, PptxSlide, TablePptxElement } from '../../index';

const fixture = fileURLToPath(
	new URL('../fixtures/e2e/accessibility-images.pptx', import.meta.url),
);
const PATH = 'ppt/slides/slide1.xml';
const NS =
	'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"';
const box = (id: number, name: string) =>
	`<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="${name}"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="457200" y="457200"/><a:ext cx="5486400" cy="914400"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr><p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US"/><a:t>One</a:t></a:r></a:p><a:p><a:r><a:rPr lang="en-US"/><a:t>Two</a:t></a:r></a:p></p:txBody></p:sp>`;
/** One click step: Appear on `target`, in PowerPoint's three nested containers. */
const step = (id: number, target: string) =>
	`<p:par><p:cTn id="${id}" fill="hold"><p:stCondLst><p:cond delay="indefinite"/></p:stCondLst><p:childTnLst><p:par><p:cTn id="${id + 1}" fill="hold"><p:stCondLst><p:cond delay="0"/></p:stCondLst><p:childTnLst><p:par><p:cTn id="${id + 2}" presetID="1" presetClass="entr" presetSubtype="0" fill="hold" grpId="0" nodeType="clickEffect"><p:stCondLst><p:cond delay="0"/></p:stCondLst><p:childTnLst><p:set><p:cBhvr><p:cTn id="${id + 3}" dur="1" fill="hold"><p:stCondLst><p:cond delay="0"/></p:stCondLst></p:cTn><p:tgtEl>${target}</p:tgtEl><p:attrNameLst><p:attrName>style.visibility</p:attrName></p:attrNameLst></p:cBhvr><p:to><p:strVal val="visible"/></p:to></p:set></p:childTnLst></p:cTn></p:par></p:childTnLst></p:cTn></p:par></p:childTnLst></p:cTn></p:par>`;
/** The innermost container of {@link step} as With Previous. */
const withEffect = (id: number, target: string) =>
	step(id, target)
		.replace(/^(?:<p:par><p:cTn[^>]*><p:stCondLst>.*?<\/p:stCondLst><p:childTnLst>){2}/u, '')
		.replace(/(?:<\/p:childTnLst><\/p:cTn><\/p:par>){2}$/u, '')
		.replace('clickEffect', 'withEffect');
const paragraph = (id: number, index: number) =>
	`<p:spTgt spid="${id}"><p:txEl><p:pRg st="${index}" end="${index}"/></p:txEl></p:spTgt>`;
const main = `<p:seq concurrent="1" nextAc="seek"><p:cTn id="2" dur="indefinite" nodeType="mainSeq"><p:childTnLst>${step(3, paragraph(4, 0))}${step(7, paragraph(4, 1))}${step(11, '<p:spTgt spid="5"/>')}</p:childTnLst></p:cTn><p:prevCondLst><p:cond evt="onPrev" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:prevCondLst><p:nextCondLst><p:cond evt="onNext" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:nextCondLst></p:seq>`;
/** "Other" appears when "Text" is clicked. */
const trigger = `<p:seq concurrent="1" nextAc="seek"><p:cTn id="15" restart="whenNotActive" fill="hold" evtFilter="cancelBubble" nodeType="interactiveSeq"><p:stCondLst><p:cond evt="onClick" delay="0"><p:tgtEl><p:spTgt spid="4"/></p:tgtEl></p:cond></p:stCondLst><p:endSync evt="end" delay="0"><p:rtn val="all"/></p:endSync><p:childTnLst>${step(16, '<p:spTgt spid="5"/>').replace('indefinite', '0')}</p:childTnLst></p:cTn><p:nextCondLst><p:cond evt="onClick" delay="0"><p:tgtEl><p:spTgt spid="4"/></p:tgtEl></p:cond></p:nextCondLst></p:seq>`;
const SLIDE = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><p:sld ${NS}><p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>${box(4, 'Text')}${box(5, 'Other')}</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr><p:timing><p:tnLst><p:par><p:cTn id="1" dur="indefinite" restart="never" nodeType="tmRoot"><p:childTnLst>${main}${trigger}</p:childTnLst></p:cTn></p:par></p:tnLst><p:bldLst><p:bldP spid="4" grpId="0" build="p"/><p:bldP spid="5" grpId="0"/></p:bldLst></p:timing></p:sld>`;

/** The interactive sequence of `source`, started by a bookmark of "Text" instead of a click. */
const atBookmark = (source: string) =>
	source
		.replaceAll('evt="onClick"', 'evt="onMediaBookmark"')
		.replaceAll(
			'<p:tgtEl><p:spTgt spid="4"/></p:tgtEl></p:cond>',
			'<p:tgtEl><p14:bmkTgt xmlns:p14="http://schemas.microsoft.com/office/powerpoint/2010/main" spid="4" bmkName="Bookmark 1"/></p:tgtEl></p:cond>',
		);

const buffer = (bytes: Uint8Array) =>
	bytes.buffer.slice(bytes.byteOffset, bytes.byteOffset + bytes.byteLength) as ArrayBuffer;

async function open(source = SLIDE) {
	const zip = await JSZip.loadAsync(readFileSync(fixture));
	zip.file(PATH, source);
	const handler = new PptxHandler();
	const { slides } = await handler.load(buffer(await zip.generateAsync({ type: 'uint8array' })));
	const slide = slides[0]!;
	const save = async (elements: PptxElement[]) => {
		slide.elements = elements;
		slide.isDirty = true;
		const bytes = await handler.save(slides);
		const xml = await (await JSZip.loadAsync(bytes)).file(PATH)!.async('string');
		const timing = /<p:timing[\s\S]*<\/p:timing>/u.exec(xml)?.[0] ?? '';
		return { xml, timing, reopened: (await new PptxHandler().load(buffer(bytes))).slides[0]! };
	};
	const named = (name: string) => slide.elements.find((element) => element.name === name)!;
	const warnings = (options?: { peek: boolean }) =>
		handler.getCompatibilityWarnings(options).map(({ code }) => code);
	return { slide, named, save, warnings };
}

const table = ({ id, shapeId, name, x, y, width, height }: PptxElement): TablePptxElement =>
	({
		id,
		shapeId,
		name,
		x,
		y,
		width,
		height,
		type: 'table',
		tableData: { columnWidths: [1], rows: [{ height: 40, cells: [{ text: 'One' }] }] },
	}) as TablePptxElement;

describe('timing of a deck animated in PowerPoint', () => {
	it('is written back unchanged when every target is still there', async () => {
		const { slide, save } = await open();
		const { timing } = await save(slide.elements);
		expect(timing.match(/spid="4"/gu)).toHaveLength(5);
		expect(timing).toContain('<p:pRg st="1" end="1"');
	});

	it('drops the effects and builds of a deleted shape, also on a later save', async () => {
		const { slide, named, save, warnings } = await open();
		const loaded = slide.rawTiming;
		const others = slide.elements.filter((element) => element !== named('Text'));
		for (const round of [1, 2]) {
			const { timing, reopened } = await save(others);
			expect(timing, `save ${round}`).not.toContain('spid="4"');
			// "Other" keeps both effects; the one that a click on "Text" started is a click step now.
			expect(timing.match(/presetClass="entr"/gu)).toHaveLength(2);
			expect(timing).not.toContain('interactiveSeq');
			expect(timing.match(/<p:cond delay="indefinite"/gu)).toHaveLength(2);
			// Told once, not again by a save after it was read.
			expect(warnings().filter((code) => code === 'SAVE_ANIMATION_TRIGGER_REMOVED')).toHaveLength(
				round === 1 ? 1 : 0,
			);
			expect(timing).toMatch(/<p:bldP\b[^>]*spid="5"/u);
			expect(reopened.nativeAnimations?.map(({ trigger }) => trigger)).toEqual([
				'onClick',
				'onClick',
			]);
			// The slide keeps its tree: a room shares it, and an undo needs it.
			expect(slide.rawTiming).toBe(loaded);
		}
		expect(JSON.stringify(loaded)).toContain('"@_spid":"4"');
	});

	it('repeats the warning of a save that nobody read, such as an autosave', async () => {
		const { slide, named, save, warnings } = await open();
		const others = slide.elements.filter((element) => element !== named('Text'));
		await save(others);
		expect(warnings({ peek: true })).toContain('SAVE_ANIMATION_TRIGGER_REMOVED');
		await save(others);
		expect(warnings()).toContain('SAVE_ANIMATION_TRIGGER_REMOVED');
		await save(others);
		expect(warnings()).not.toContain('SAVE_ANIMATION_TRIGGER_REMOVED');
	});

	it('writes every effect again once the deletion is undone after a save', async () => {
		const { slide, named, save } = await open();
		const all = slide.elements;
		await save(all.filter((element) => element !== named('Text')));
		const { timing } = await save(all);
		expect(timing.match(/presetClass="entr"/gu)).toHaveLength(4);
		expect(timing).toContain('interactiveSeq');
	});

	it('does not animate a new shape with the effects of a deleted one', async () => {
		const { slide, named, save } = await open();
		const { shapeId: _shapeId, ...added } = { ...table(named('Other')), id: 'new', name: 'New' };
		const kept = slide.elements.filter((element) => element !== named('Other'));
		for (const round of [1, 2]) {
			const { xml, timing } = await save([...kept, added as TablePptxElement]);
			const id = /<p:cNvPr\b[^>]*name="New"[^>]*>/u.exec(xml)?.[0].match(/ id="(\d+)"/u)?.[1];
			expect(Number(id), `save ${round}`).toBeGreaterThan(5);
			expect(timing).not.toContain('spid="5"');
			expect(timing).not.toContain(`spid="${id}"`);
		}
	});

	it('keeps an effect started by a bookmark of deleted media, on a click', async () => {
		const { slide, named, save, warnings } = await open(atBookmark(SLIDE));
		const { xml, timing } = await save(slide.elements.filter((e) => e !== named('Text')));
		expect(xml).not.toMatch(/bmkTgt|interactiveSeq/u);
		expect(timing.match(/presetClass="entr"/gu)).toHaveLength(2);
		expect(warnings()).toContain('SAVE_ANIMATION_TRIGGER_REMOVED');
	});

	it('starts what played with a deleted shape on the same click', async () => {
		// "Other" plays with the first effect of "Text", in the same click step.
		const together = main.replace(
			/(nodeType="clickEffect"[^]*?<\/p:set><\/p:childTnLst><\/p:cTn><\/p:par>)/u,
			(first) => first + withEffect(30, '<p:spTgt spid="5"/>'),
		);
		const { slide, named, save } = await open(SLIDE.replace(main, together).replace(trigger, ''));
		const { timing, reopened } = await save(slide.elements.filter((e) => e !== named('Text')));
		expect(timing).not.toContain('withEffect');
		expect(timing.match(/nodeType="clickEffect"/gu)).toHaveLength(2);
		const live = animationsOnSlide(slide.elements, slide.nativeAnimations ?? []);
		expect(live.map(({ trigger }) => trigger)).toEqual(
			reopened.nativeAnimations?.map(({ trigger }) => trigger),
		);
	});

	it('gives each step of a lost bookmark sequence its own click, in the show and in the file', async () => {
		const steps = trigger.replace(
			'</p:childTnLst></p:cTn><p:nextCondLst>',
			`${step(40, '<p:spTgt spid="5"/>')}</p:childTnLst></p:cTn><p:nextCondLst>`,
		);
		const { slide, named, save } = await open(
			atBookmark(SLIDE.replace(main, '').replace(trigger, steps)),
		);
		const { reopened } = await save(slide.elements.filter((e) => e !== named('Text')));
		const live = animationsOnSlide(slide.elements, slide.nativeAnimations ?? []);
		expect(live.map(({ trigger }) => trigger)).toEqual(['onClick', 'onClick']);
		expect(reopened.nativeAnimations?.map(({ trigger }) => trigger)).toEqual([
			'onClick',
			'onClick',
		]);
	});

	it('gives the slide painted effects with the tree as it was before pruning', async () => {
		const { slide, named, save } = await open();
		const template = captureNativeAnimationTemplate(
			slide.rawTiming!,
			slide.nativeAnimations![0]!.nodeId!,
		)!;
		slide.animations = [
			{ elementId: named('Other').id, entrance: 'appear', nativePaintTemplate: template },
		] as PptxSlide['animations'];
		await save(slide.elements.filter((element) => element !== named('Text')));
		expect(slide.animations![0]!.nativePaintTemplate).toBeUndefined();
		// What a click on "Text" starts is still there for an undo of the deletion.
		expect(JSON.stringify(slide.rawTiming)).toContain('"@_spid":"4"');
	});

	it('makes a main sequence for an effect that only a deleted shape started', async () => {
		const { slide, named, save } = await open(SLIDE.replace(main, ''));
		const { timing, reopened } = await save(slide.elements.filter((e) => e !== named('Text')));
		expect(timing).toMatch(/nodeType="mainSeq"[^]*presetClass="entr"/u);
		const ids = [...timing.matchAll(/<p:cTn\b[^>]*? id="(\d+)"/gu)].map(([, id]) => id);
		expect(new Set(ids).size).toBe(ids.length);
		expect(reopened.nativeAnimations).toHaveLength(1);
	});

	it('does not warn when only animated shapes are deleted', async () => {
		const { slide, named, save, warnings } = await open();
		await save(slide.elements.filter((element) => element !== named('Other')));
		expect(warnings()).not.toContain('SAVE_ANIMATION_TRIGGER_REMOVED');
	});

	it('treats an id that a text box shares with a picture as text', () => {
		const props = (id: string) => ({ 'p:cNvPr': { '@_id': id } });
		const { all, textless } = shapeTreeIds({
			'p:sp': { 'p:nvSpPr': props('4') },
			'p:pic': [{ 'p:nvPicPr': props('4') }, { 'p:nvPicPr': props('5') }],
		});
		expect([...all]).toEqual(['4', '5']);
		expect([...textless]).toEqual(['5']);
	});

	it('writes no timing at all when nothing animated is left', async () => {
		const { save } = await open();
		const { xml } = await save([]);
		expect(xml).not.toMatch(/spid=|<p:bldLst|<p:childTnLst>\s*<\/p:childTnLst>/u);
	});

	it('turns a build by paragraph into one effect on the graphic that replaced the text', async () => {
		const { slide, named, save } = await open();
		const text = named('Text');
		const { timing } = await save(
			slide.elements.map((element) => (element === text ? table(text) : element)),
		);
		expect(timing).not.toMatch(/<p:txEl|<p:pRg|build="p"/u);
		expect(timing).not.toMatch(/<p:bldP\b[^>]*spid="4"/u);
		expect(timing).toMatch(/<p:bldGraphic\b[^>]*spid="4"[^>]*><p:bldAsOne/u);
		// One for the graphic, one for "Other", one more for "Other" on a click on the graphic.
		expect(timing.match(/presetClass="entr"/gu)).toHaveLength(3);
		expect(timing).toContain('interactiveSeq');
	});
});
