import { readFileSync } from 'node:fs';
import path from 'node:path';

import JSZip from 'jszip';
import { beforeAll, describe, expect, it } from 'vitest';

import { createCopySource } from './copy-source';
import { LAYOUT_ROOT, layoutTexts, type LayoutTexts, readLayoutText } from './layout-chain';
import { placeSharedLayout } from './place-layout';
import { SourceFile } from './source-file';

const LAYOUT = 'ppt/slideLayouts/slideLayout2.xml';
const MASTER = 'ppt/slideMasters/slideMaster1.xml';

const deck = (name: string): Promise<JSZip> =>
	JSZip.loadAsync(readFileSync(path.resolve(__dirname, '../../__tests__/fixtures/corpus', name)));
const textsOf = (zip: JSZip, part = LAYOUT) =>
	layoutTexts(
		new SourceFile(
			createCopySource({ zip, removed: new Map(), pictures: new Map(), charts: new Map() }),
		),
		part,
	);
/** `zip` with `part` changed by `change`. */
async function edited(zip: JSZip, part: string, change: (xml: string) => string): Promise<JSZip> {
	zip.file(part, change(await zip.file(part)!.async('string')));
	return zip;
}
const source = (): Promise<JSZip> => deck('master-layout-inheritance-fills.pptx');
const target = (): Promise<JSZip> => deck('smartart-chart-table-mix.pptx');

let sent: LayoutTexts;
beforeAll(async () => {
	sent = (await textsOf(await source()))!;
});

describe('what tells a layout from another', () => {
	it('is the same when only the writing of the markup changed', async () => {
		const zip = await source();
		await edited(zip, LAYOUT, (xml) => xml.replaceAll('/>', ' />').replace('?>', '?>\n'));
		// A master is one master with any number of its layouts.
		await edited(zip, MASTER, (xml) => xml.replace(/<p:sldLayoutId /u, '<p:sldLayoutId  '));
		expect(await textsOf(zip)).toMatchObject({ layout: sent.layout, master: sent.master });
	});

	it('is another one when the layout, or only its master, says something else', async () => {
		const zip = await edited(await source(), LAYOUT, (xml) =>
			xml.replace('<p:cSld name="', '<p:cSld name="New '),
		);
		const changed = await textsOf(zip);
		expect(changed?.master).toBe(sent.master);
		expect(changed?.layout).not.toBe(sent.layout);
		const other = await textsOf(
			await edited(await source(), MASTER, (xml) => xml.replace('bg1="lt1"', 'bg1="dk1"')),
		);
		expect(other?.master).not.toBe(sent.master);
		expect(other?.layout).not.toBe(sent.layout);
	});
});

describe('a layout that was sent', () => {
	it('comes into the file once, with its master', async () => {
		const zip = await target();
		const masters = (): string[] =>
			Object.keys(zip.files).filter((name) => /^ppt\/slideMasters\/[^/]+\.xml$/u.test(name));
		const before = masters().length;
		const placed = await placeSharedLayout(zip, sent);
		expect(placed).toMatchObject({ master: `ppt/slideMasters/slideMaster${before + 1}.xml` });
		const { layout } = placed as { layout: string };
		expect(await placeSharedLayout(zip, sent)).toBe(layout);
		expect(masters()).toHaveLength(before + 1);
		expect(await textsOf(zip, layout)).toMatchObject({ layout: sent.layout, master: sent.master });

		// The next one of that master needs no master any more.
		const next = (await textsOf(await source(), 'ppt/slideLayouts/slideLayout3.xml'))!;
		const second = await placeSharedLayout(zip, { ...next, masterText: '' });
		expect(second).toMatchObject({ master: `ppt/slideMasters/slideMaster${before + 1}.xml` });
		expect(second).not.toHaveProperty('masterEntry');
		expect(masters()).toHaveLength(before + 1);
	});

	it('changes nothing when it is not what was asked for', async () => {
		const zip = await target();
		const before = Object.keys(zip.files);
		const other = (await textsOf(await source(), 'ppt/slideLayouts/slideLayout3.xml'))!;
		for (const wrong of [
			{ ...sent, layoutText: other.layoutText },
			{ ...sent, layoutText: 'x' },
			{ ...sent, masterText: '' },
			{ ...sent, masterText: sent.layoutText },
			{ ...sent, layout: other.layout },
		])
			expect(await placeSharedLayout(zip, wrong)).toBeUndefined();
		expect(Object.keys(zip.files)).toStrictEqual(before);
	});

	it('brings no macro, no slide, and no list of other layouts', async () => {
		const zip = await source();
		const rels = 'ppt/slideLayouts/_rels/slideLayout2.xml.rels';
		await edited(zip, rels, (xml) =>
			xml.replace(
				'</Relationships>',
				'<Relationship Id="rId90" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="../slides/slide1.xml"/><Relationship Id="rId91" Type="http://schemas.microsoft.com/office/2006/relationships/vbaProject" Target="../vbaProject.bin"/></Relationships>',
			),
		);
		zip.file('ppt/vbaProject.bin', 'x');
		await edited(zip, LAYOUT, (xml) =>
			xml.replace(
				/<p:cNvPr id="(\d+)" name="([^"]*)"\s*(?:\/>|>)/u,
				'<p:cNvPr id="$1" name="$2"><a:hlinkClick xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="" action="ppaction://macro?name=Run"/></p:cNvPr>',
			),
		);
		const texts = await textsOf(zip);
		for (const text of [texts?.layoutText ?? '', texts?.masterText ?? '']) {
			expect(text).not.toContain('vbaProject');
			expect(text).not.toContain('slides/');
			const parts = [...text.matchAll(/"data":"([^"]+)"/gu)].map(([, data]) => atob(data!));
			expect(parts.join('')).not.toMatch(/macro|sldLayoutIdLst/u);
		}
	});

	it('is not read when its markup is endless or nested without end', async () => {
		const withMarkup = (markup: string): string =>
			sent.layoutText.replace(
				/"data":"([^"]+)"/u,
				(_all, data: string) =>
					`"data":"${btoa(atob(data).replace('</p:spTree>', `${markup}</p:spTree>`))}"`,
			);
		for (const markup of [
			'<p:sp/>'.repeat(400_000),
			'<p:grpSp>'.repeat(50_000) + '</p:grpSp>'.repeat(50_000),
		])
			expect(await readLayoutText(withMarkup(markup), sent)).toBeUndefined();
	});

	it.each([
		['an element nobody knows', LAYOUT, '</p:spTree>', '<p:bogus/></p:spTree>'],
		['a theme with a colour too few', 'ppt/theme/theme1.xml', /<a:accent6>.*?<\/a:accent6>/su, ''],
		['a master without its colours', MASTER, /<p:clrMap [^>]*>/u, ''],
	])('changes nothing when it has %s', async (_name, part, from, to) => {
		const wrong = await textsOf(await edited(await source(), part, (xml) => xml.replace(from, to)));
		const zip = await target();
		const before = Object.keys(zip.files);
		expect(wrong?.layout).not.toBe(sent.layout);
		expect(await placeSharedLayout(zip, wrong!)).toBeUndefined();
		expect(Object.keys(zip.files)).toStrictEqual(before);
	});

	it('is not read when its markup has a document type', async () => {
		const text = sent.layoutText.replace(/"data":"([^"]+)"/u, (_all, data: string) => {
			const xml = atob(data).replace(/<\?xml[^>]*\?>/u, '');
			return `"data":"${btoa(`<!DOCTYPE p [<!ENTITY a "b">]>${xml}`)}"`;
		});
		expect(text).toContain(LAYOUT_ROOT);
		expect(await readLayoutText(text, sent)).toBeUndefined();
	});
});
