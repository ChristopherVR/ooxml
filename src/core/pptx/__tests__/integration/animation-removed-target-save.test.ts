/**
 * A deck animated in PowerPoint keeps its own `p:timing`. When an animated shape is deleted, or
 * replaced by a graphic that keeps its id, no target may name the missing shape or a paragraph of
 * something without paragraphs: PowerPoint offers to repair such a file.
 */
import { readFileSync } from 'node:fs';
import { fileURLToPath } from 'node:url';

import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';

import { PptxHandler } from '../../index';
import type { PptxElement, TablePptxElement } from '../../index';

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
const paragraph = (id: number, index: number) =>
	`<p:spTgt spid="${id}"><p:txEl><p:pRg st="${index}" end="${index}"/></p:txEl></p:spTgt>`;
const main = `<p:seq concurrent="1" nextAc="seek"><p:cTn id="2" dur="indefinite" nodeType="mainSeq"><p:childTnLst>${step(3, paragraph(4, 0))}${step(7, paragraph(4, 1))}${step(11, '<p:spTgt spid="5"/>')}</p:childTnLst></p:cTn><p:prevCondLst><p:cond evt="onPrev" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:prevCondLst><p:nextCondLst><p:cond evt="onNext" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:nextCondLst></p:seq>`;
/** "Other" appears when "Text" is clicked. */
const trigger = `<p:seq concurrent="1" nextAc="seek"><p:cTn id="15" restart="whenNotActive" fill="hold" evtFilter="cancelBubble" nodeType="interactiveSeq"><p:stCondLst><p:cond evt="onClick" delay="0"><p:tgtEl><p:spTgt spid="4"/></p:tgtEl></p:cond></p:stCondLst><p:endSync evt="end" delay="0"><p:rtn val="all"/></p:endSync><p:childTnLst>${step(16, '<p:spTgt spid="5"/>')}</p:childTnLst></p:cTn><p:nextCondLst><p:cond evt="onClick" delay="0"><p:tgtEl><p:spTgt spid="4"/></p:tgtEl></p:cond></p:nextCondLst></p:seq>`;
const SLIDE = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><p:sld ${NS}><p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>${box(4, 'Text')}${box(5, 'Other')}</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr><p:timing><p:tnLst><p:par><p:cTn id="1" dur="indefinite" restart="never" nodeType="tmRoot"><p:childTnLst>${main}${trigger}</p:childTnLst></p:cTn></p:par></p:tnLst><p:bldLst><p:bldP spid="4" grpId="0" build="p"/><p:bldP spid="5" grpId="0"/></p:bldLst></p:timing></p:sld>`;

const buffer = (bytes: Uint8Array) =>
	bytes.buffer.slice(bytes.byteOffset, bytes.byteOffset + bytes.byteLength) as ArrayBuffer;

async function open() {
	const zip = await JSZip.loadAsync(readFileSync(fixture));
	zip.file(PATH, SLIDE);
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
	return { slide, named, save };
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

	it('drops the effects, builds and triggers of a deleted shape, also on a later save', async () => {
		const { slide, named, save } = await open();
		const loaded = slide.rawTiming;
		const others = slide.elements.filter((element) => element !== named('Text'));
		for (const round of [1, 2]) {
			const { timing, reopened } = await save(others);
			expect(timing, `save ${round}`).not.toContain('spid="4"');
			expect(timing.match(/presetClass="entr"/gu)).toHaveLength(1);
			expect(timing).not.toContain('interactiveSeq');
			expect(timing).toMatch(/<p:bldP\b[^>]*spid="5"/u);
			expect(reopened.nativeAnimations).toHaveLength(1);
			// Undo gives the slide the tree it was loaded with.
			slide.rawTiming = loaded;
		}
		expect(JSON.stringify(loaded)).toContain('"@_spid":"4"');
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
