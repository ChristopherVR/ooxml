/**
 * SmartArt settings a dirty save of the slide must keep in the diagram parts: a colour list's
 * interpolation method and hue direction (`dgm:fillClrLst/@meth`, `@hueDir`), the layout's
 * reversed direction variable (`dgm:presLayoutVars/dgm:dir`) and a point's coherent 3D switch
 * (`dgm:prSet/@coherent3DOff`). Each must come back as authored after every slide is saved dirty,
 * and again from that result.
 */
import { readFileSync } from 'node:fs';
import { fileURLToPath } from 'node:url';

import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';

import { PptxHandler } from '../../core/PptxHandler';

const fixture = fileURLToPath(
	new URL('../fixtures/e2e/smartart-build-reveal.pptx', import.meta.url),
);

async function deck(): Promise<ArrayBuffer> {
	const zip = await JSZip.loadAsync(readFileSync(fixture));
	const colors = await zip.file('ppt/diagrams/colors1.xml')!.async('string');
	zip.file(
		'ppt/diagrams/colors1.xml',
		colors
			.replace('<dgm:fillClrLst meth="cycle">', '<dgm:fillClrLst meth="span" hueDir="ccw">')
			.replace('<dgm:linClrLst meth="repeat">', '<dgm:linClrLst meth="cycle" hueDir="cw">'),
	);
	const layout = await zip.file('ppt/diagrams/layout1.xml')!.async('string');
	zip.file('ppt/diagrams/layout1.xml', layout.replace('<dgm:dir/>', '<dgm:dir val="rev"/>'));
	const data = await zip.file('ppt/diagrams/data1.xml')!.async('string');
	zip.file(
		'ppt/diagrams/data1.xml',
		data.replace(/(<dgm:prSet presAssocID="[^"]+" presName="node")/, '$1 coherent3DOff="1"'),
	);
	const bytes = await zip.generateAsync({ type: 'uint8array' });
	return bytes.buffer.slice(bytes.byteOffset, bytes.byteOffset + bytes.byteLength) as ArrayBuffer;
}

async function save(bytes: ArrayBuffer): Promise<ArrayBuffer> {
	const handler = new PptxHandler();
	const data = await handler.load(bytes);
	for (const slide of data.slides) slide.isDirty = true;
	const saved = await handler.save(data.slides);
	return saved.buffer.slice(saved.byteOffset, saved.byteOffset + saved.byteLength) as ArrayBuffer;
}

async function expectSaved(bytes: ArrayBuffer): Promise<void> {
	const zip = await JSZip.loadAsync(bytes);
	const part = (name: string) => zip.file(`ppt/diagrams/${name}`)!.async('string');
	const colors = await part('colors1.xml');
	expect(colors).toMatch(/<dgm:fillClrLst\b(?=[^>]*meth="span")(?=[^>]*hueDir="ccw")/);
	expect(colors).toMatch(/<dgm:linClrLst\b(?=[^>]*meth="cycle")(?=[^>]*hueDir="cw")/);
	expect(await part('layout1.xml')).toMatch(/<dgm:dir val="rev"\s*\/?>/);
	expect(await part('data1.xml')).toMatch(
		/<dgm:prSet\b(?=[^>]*presName="node")(?=[^>]*coherent3DOff="1")/,
	);
}

/** The deck with a whole-diagram build entry (`p:bldDgm`) beside the slide's diagram build. */
async function buildListDeck(): Promise<ArrayBuffer> {
	const zip = await JSZip.loadAsync(readFileSync(fixture));
	const slide = await zip.file('ppt/slides/slide1.xml')!.async('string');
	expect(slide).toContain('<p:bldLst><p:bldGraphic spid="87"');
	zip.file(
		'ppt/slides/slide1.xml',
		slide.replace(
			'<p:bldLst>',
			'<p:bldLst><p:bldDgm spid="87" grpId="1" uiExpand="1" bld="lvlOne"/>',
		),
	);
	const bytes = await zip.generateAsync({ type: 'uint8array' });
	return bytes.buffer.slice(bytes.byteOffset, bytes.byteOffset + bytes.byteLength) as ArrayBuffer;
}

async function expectBuildList(bytes: ArrayBuffer): Promise<void> {
	const slide = await (await JSZip.loadAsync(bytes)).file('ppt/slides/slide1.xml')!.async('string');
	const list = slide.match(/<p:bldLst>[\s\S]*?<\/p:bldLst>/)?.[0] ?? '';
	expect(list).toMatch(
		/<p:bldDgm\b(?=[^>]*spid="87")(?=[^>]*grpId="1")(?=[^>]*uiExpand="1")(?=[^>]*bld="lvlOne")/,
	);
	expect(list).toMatch(/<p:bldGraphic\b[^>]*spid="87"/);
}

describe('smartArt part settings through a dirty save', () => {
	it('keeps colour-list methods and hue directions, the layout direction and coherent 3D', async () => {
		await expectSaved(await save(await deck()));
	});

	it('keeps them through a second dirty save of the saved deck', async () => {
		await expectSaved(await save(await save(await deck())));
	});

	it('keeps a whole-diagram build entry in the build list, save after save', async () => {
		const once = await save(await buildListDeck());
		await expectBuildList(once);
		await expectBuildList(await save(once));
	});
});
