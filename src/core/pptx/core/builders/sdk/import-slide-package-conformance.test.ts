import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import type { PptxData } from '../../../index';
import { PptxHandler } from '../../PptxHandler';
import { createSlideClipboardPackage, importSlidePackage } from './import-slide-package';
import { decimalPercentages } from './match-conformance';
import { PresentationBuilder } from './PresentationBuilder';

const PNG =
	'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==';

async function deck(text: string, conformance: 'strict' | 'transitional', rich = false) {
	const { handler, data, createSlide } = await PresentationBuilder.create();
	const slide = createSlide('Blank').addText(text);
	if (rich)
		slide.addImage(PNG).addChart('bar', {
			categories: ['A', 'B'],
			series: [{ name: 'Series', values: [1, 2] }],
		});
	data.slides = [slide.build()];
	if (rich) data.slides[0]!.notes = 'Speaker notes';
	try {
		return await handler.save(data.slides, { conformance });
	} finally {
		handler.dispose();
	}
}
async function load(bytes: Uint8Array): Promise<PptxData> {
	const handler = new PptxHandler();
	try {
		return await handler.load(new Uint8Array(bytes).buffer);
	} finally {
		handler.dispose();
	}
}
async function markup(bytes: Uint8Array): Promise<Array<[string, string]>> {
	const zip = await JSZip.loadAsync(bytes);
	return Promise.all(
		Object.values(zip.files)
			.filter(({ dir, name }) => !dir && /\.(?:xml|rels)$/u.test(name))
			.map(async (file): Promise<[string, string]> => [file.name, await file.async('string')]),
	);
}
const TRANSITIONAL =
	/http:\/\/schemas\.openxmlformats\.org\/(?:presentationml|drawingml|officeDocument)\//u;
const STRICT = /http:\/\/purl\.oclc\.org\/ooxml\//u;

describe('slides between Strict and Transitional decks', () => {
	it.each([
		['strict', 'transitional', STRICT],
		['transitional', 'strict', TRANSITIONAL],
	] as const)('imports %s slides into a %s deck', async (from, into, foreign) => {
		const source = await deck('Imported', from, true);
		const before = source.slice();
		const destination = await deck('Destination', into);
		const result = await importSlidePackage(destination, source, { insertAt: 0 });

		expect(source).toEqual(before);
		const left = (await markup(result.bytes)).filter(([, xml]) => foreign.test(xml));
		expect(left.map(([name]) => name)).toEqual([]);

		const loaded = await load(result.bytes);
		expect(loaded.slides).toHaveLength(2);
		const [slide] = loaded.slides;
		expect(slide!.elements.map(({ type }) => type).sort()).toEqual(['chart', 'picture', 'text']);
		expect(slide!.elements.find(({ type }) => type === 'text')).toMatchObject({ text: 'Imported' });
		// The loader does not read the charts of any Strict deck yet (see the parity checklist).
		if (into === 'transitional')
			expect(slide!.elements.find(({ type }) => type === 'chart')).toMatchObject({
				chartData: { series: [{ values: [1, 2] }] },
			});
		expect((await markup(result.bytes)).some(([name]) => name.startsWith('ppt/charts/'))).toBe(
			true,
		);
		expect(slide!.notes).toContain('Speaker notes');
		expect(loaded.slideMasters).toHaveLength(2);

		// The deck keeps its class when it is saved again.
		const handler = new PptxHandler();
		const data = await handler.load(new Uint8Array(result.bytes).buffer);
		const saved = await handler.save(data.slides);
		handler.dispose();
		expect((await markup(saved)).filter(([, xml]) => foreign.test(xml))).toEqual([]);
		expect((await load(saved)).slides).toHaveLength(2);
	});

	it('pastes slides copied from a Strict deck into a Transitional one', async () => {
		const copied = await createSlideClipboardPackage(await deck('Copied', 'strict'), [0]);
		const pasted = await importSlidePackage(await deck('Destination', 'transitional'), copied);
		expect((await load(pasted.bytes)).slides[1]!.elements[0]).toMatchObject({ text: 'Copied' });
	});

	it('writes Strict percentages as numbers in a Transitional deck', async () => {
		const zip = await JSZip.loadAsync(await deck('50%', 'strict'));
		const path = 'ppt/slides/slide1.xml';
		const xml = await zip.file(path)!.async('string');
		const changed = xml.replace(
			/<a:bodyPr\b[^>]*?(?:\/>|>[\s\S]*?<\/a:bodyPr>)/u,
			'<a:bodyPr><a:normAutofit fontScale="62.5%" lnSpcReduction="20%"/></a:bodyPr>',
		);
		expect(changed).not.toBe(xml);
		zip.file(path, changed);
		const result = await importSlidePackage(
			await deck('Destination', 'transitional'),
			await zip.generateAsync({ type: 'uint8array' }),
		);
		const imported = (await markup(result.bytes)).find(([name]) => name === result.slidePaths[0])!;
		expect(imported[1]).toContain('fontScale="62500" lnSpcReduction="20000"');
		expect(imported[1]).toContain('50%');
	});
});

describe('decimalPercentages', () => {
	it('changes percentage attributes only', () => {
		expect(
			decimalPercentages(
				`<a:lumMod val='110%'/><a:srcRect l="-1.5%" r="0%"/><c:gapWidth val="150%"/><c:overlap val="-20%"/>`,
			),
		).toBe(
			`<a:lumMod val="110000"/><a:srcRect l="-1500" r="0"/><c:gapWidth val="150"/><c:overlap val="-20"/>`,
		);
		const kept =
			'<p:cNvPr id="2" name="50%" descr="10%"/><p:strVal val="50%"/><a:t>50%</a:t><!-- <a:tint val="5%"/> --><a:tint val="x%"/>';
		expect(decimalPercentages(kept)).toBe(kept);
	});
});
