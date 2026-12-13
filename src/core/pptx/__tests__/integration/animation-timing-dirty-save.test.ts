/**
 * Animation timing a dirty save writes back: sub-shape, chart and OLE chart targets (`p:subSp`,
 * `p:graphicEl`, `p:oleChartEl`), the common behaviour attributes (`additive`, `accumulate`,
 * `xfrmType`, `override`), `p:anim/@calcmode`, trigger events (`p:cond/@evt`), and motion paths
 * with their edit mode and point types (`p:animMotion`, `pathEditMode`, `ptsTypes`).
 */
import { readFileSync } from 'node:fs';
import { fileURLToPath } from 'node:url';

import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';

import { PptxHandler } from '../../index';

const fixture = fileURLToPath(
	new URL('../fixtures/e2e/accessibility-images.pptx', import.meta.url),
);
const NS =
	'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"';
const shape = (id: number, name: string, x: number) =>
	`<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="${name}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="${x}" y="457200"/><a:ext cx="1828800" cy="914400"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr><p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US"/><a:t>${name}</a:t></a:r></a:p></p:txBody></p:sp>`;
const GROUP = `<p:grpSp><p:nvGrpSpPr><p:cNvPr id="2" name="Group"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="4572000" cy="1371600"/><a:chOff x="0" y="0"/><a:chExt cx="4572000" cy="1371600"/></a:xfrm></p:grpSpPr>${shape(3, 'Inner', 457200)}</p:grpSp>`;

const cond = (delay = '0') => `<p:stCondLst><p:cond delay="${delay}"/></p:stCondLst>`;
const visible = (id: number, target: string) =>
	`<p:set><p:cBhvr><p:cTn id="${id}" dur="1" fill="hold">${cond()}</p:cTn><p:tgtEl>${target}</p:tgtEl><p:attrNameLst><p:attrName>style.visibility</p:attrName></p:attrNameLst></p:cBhvr><p:to><p:strVal val="visible"/></p:to></p:set>`;
const effect = (id: number, preset: string, children: string, nodeType = 'clickEffect') =>
	`<p:par><p:cTn id="${id}" presetID="${preset}" presetClass="entr" presetSubtype="0" fill="hold" nodeType="${nodeType}">${cond()}<p:childTnLst>${children}</p:childTnLst></p:cTn></p:par>`;
const click = (id: number, inner: string) =>
	`<p:par><p:cTn id="${id}" fill="hold">${cond('indefinite')}<p:childTnLst><p:par><p:cTn id="${id + 1}" fill="hold">${cond()}<p:childTnLst>${inner}</p:childTnLst></p:cTn></p:par></p:childTnLst></p:cTn></p:par>`;

const SUB_SHAPE = effect(5, '1', visible(6, '<p:spTgt spid="2"><p:subSp spid="3"/></p:spTgt>'));
const CHART = effect(
	9,
	'1',
	visible(
		10,
		'<p:spTgt spid="4"><p:graphicEl><a:chart seriesIdx="1" categoryIdx="-3" bldStep="series"/></p:graphicEl></p:spTgt>',
	),
);
const OLE_CHART = effect(
	13,
	'1',
	visible(14, '<p:spTgt spid="5"><p:oleChartEl type="series" lvl="2"/></p:spTgt>'),
);
const FADE = effect(
	17,
	'10',
	`${visible(18, '<p:spTgt spid="4"/>')}<p:anim calcmode="discrete" valueType="num"><p:cBhvr additive="sum" accumulate="always" xfrmType="img" override="childStyle"><p:cTn id="19" dur="500"/><p:tgtEl><p:spTgt spid="4"/></p:tgtEl><p:attrNameLst><p:attrName>style.opacity</p:attrName></p:attrNameLst></p:cBhvr><p:tavLst><p:tav tm="0"><p:val><p:fltVal val="0"/></p:val></p:tav><p:tav tm="100000"><p:val><p:fltVal val="1"/></p:val></p:tav></p:tavLst></p:anim>`,
);
const MOTION = `<p:par><p:cTn id="22" presetID="42" presetClass="path" presetSubtype="0" accel="50000" decel="50000" fill="hold" nodeType="clickEffect">${cond()}<p:childTnLst><p:animMotion origin="layout" path="M 0 0 L 0.25 0.125 E" pathEditMode="fixed" rAng="0" ptsTypes="AA"><p:cBhvr><p:cTn id="23" dur="2000" fill="hold"/><p:tgtEl><p:spTgt spid="5"/></p:tgtEl><p:attrNameLst><p:attrName>ppt_x</p:attrName><p:attrName>ppt_y</p:attrName></p:attrNameLst></p:cBhvr><p:rCtr x="12500" y="6250"/></p:animMotion></p:childTnLst></p:cTn></p:par>`;
const TRIGGERED = `<p:seq concurrent="1" nextAc="seek"><p:cTn id="30" restart="whenNotActive" fill="hold" evtFilter="cancelBubble" nodeType="interactiveSeq"><p:stCondLst><p:cond evt="onClick" delay="0"><p:tgtEl><p:spTgt spid="4"/></p:tgtEl></p:cond></p:stCondLst><p:endSync evt="end" delay="0"><p:rtn val="all"/></p:endSync><p:childTnLst><p:par><p:cTn id="31" fill="hold">${cond('0')}<p:childTnLst><p:par><p:cTn id="32" fill="hold">${cond()}<p:childTnLst>${effect(33, '1', visible(34, '<p:spTgt spid="5"/>'), 'clickEffect')}</p:childTnLst></p:cTn></p:par></p:childTnLst></p:cTn></p:par></p:childTnLst></p:cTn><p:nextCondLst><p:cond evt="onClick" delay="0"><p:tgtEl><p:spTgt spid="4"/></p:tgtEl></p:cond></p:nextCondLst></p:seq>`;
const TIMING = `<p:timing><p:tnLst><p:par><p:cTn id="1" dur="indefinite" restart="never" nodeType="tmRoot"><p:childTnLst><p:seq concurrent="1" nextAc="seek"><p:cTn id="2" dur="indefinite" nodeType="mainSeq"><p:childTnLst>${click(3, SUB_SHAPE)}${click(7, CHART)}${click(11, OLE_CHART)}${click(15, FADE)}${click(20, MOTION)}</p:childTnLst></p:cTn><p:prevCondLst><p:cond evt="onPrev" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:prevCondLst><p:nextCondLst><p:cond evt="onNext" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:nextCondLst></p:seq>${TRIGGERED}</p:childTnLst></p:cTn></p:par></p:tnLst></p:timing>`;
const SLIDE = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><p:sld ${NS}><p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>${GROUP}${shape(4, 'Chart stand-in', 4572000)}${shape(5, 'Mover', 6858000)}</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>${TIMING}</p:sld>`;

const buffer = (bytes: Uint8Array) =>
	bytes.buffer.slice(bytes.byteOffset, bytes.byteOffset + bytes.byteLength) as ArrayBuffer;

async function deck(): Promise<Uint8Array> {
	const zip = await JSZip.loadAsync(readFileSync(fixture));
	zip.file('ppt/slides/slide1.xml', SLIDE);
	return zip.generateAsync({ type: 'uint8array' });
}

async function save(bytes: Uint8Array): Promise<Uint8Array> {
	const handler = new PptxHandler();
	const data = await handler.load(buffer(bytes));
	for (const slide of data.slides) slide.isDirty = true;
	return handler.save(data.slides);
}

const slideXml = async (bytes: Uint8Array) =>
	(await JSZip.loadAsync(bytes)).file('ppt/slides/slide1.xml')!.async('string');

function expectTiming(xml: string): void {
	expect(xml).toMatch(/<p:spTgt spid="2">\s*<p:subSp spid="3"\s*\/?>/);
	expect(xml).toMatch(
		/<p:graphicEl>\s*<a:chart\b(?=[^>]*seriesIdx="1")(?=[^>]*categoryIdx="-3")(?=[^>]*bldStep="series")/,
	);
	expect(xml).toMatch(/<p:oleChartEl\b(?=[^>]*type="series")(?=[^>]*lvl="2")/);
	expect(xml).toMatch(/<p:anim\b[^>]*calcmode="discrete"/);
	expect(xml).toMatch(
		/<p:cBhvr\b(?=[^>]*additive="sum")(?=[^>]*accumulate="always")(?=[^>]*xfrmType="img")(?=[^>]*override="childStyle")/,
	);
	expect(xml).toMatch(
		/<p:animMotion\b(?=[^>]*pathEditMode="fixed")(?=[^>]*ptsTypes="AA")(?=[^>]*path="M 0 0 L 0.25 0.125 E")/,
	);
	expect(xml).toMatch(/<p:rCtr\b(?=[^>]*x="12500")(?=[^>]*y="6250")/);
	for (const evt of ['onPrev', 'onNext', 'onClick'])
		expect(xml).toContain(`<p:cond evt="${evt}" delay="0">`);
	expect(xml).toMatch(/<p:endSync\b[^>]*evt="end"/);
}

describe('animation timing through a dirty save', () => {
	it('keeps sub-shape, chart and OLE chart targets, behaviour attributes, triggers and motion paths', async () => {
		expectTiming(await slideXml(await save(await deck())));
	});

	it('keeps them through a second dirty save of the saved deck', async () => {
		expectTiming(await slideXml(await save(await save(await deck()))));
	});
});
