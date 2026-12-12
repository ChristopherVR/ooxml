/**
 * Every part type of a deck may carry content this codebase does not model: Office's own
 * forward-compatibility hook is an `extLst/ext` whose `uri` a reader does not know, which it must
 * write back untouched (ECMA-376 Part 1, 18.2.10 and L.2.2.6). This injects a vendor extension
 * into each part of a native deck that has an `extLst` in its schema and checks that it survives a
 * dirty save (every slide rewritten) and a clean save of the result.
 */
import { readFileSync } from 'node:fs';
import { fileURLToPath } from 'node:url';

import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';

import { PptxHandler } from '../../index';

const fixture = (name: string) => fileURLToPath(new URL(`../fixtures/${name}`, import.meta.url));
const URI = '{0F1E2D3C-4B5A-6978-8796-A5B4C3D2E1F0}';
const VENDOR = 'xmlns:vnd="urn:example:vendor"';
const extension = (prefix: string, part: string) =>
	`<${prefix}:ext uri="${URI}"><vnd:future ${VENDOR} part="${part}"/></${prefix}:ext>`;

/** Each part, its root's closing tag and the prefix of its extLst, by native deck. */
const DECKS = {
	'table-paragraph-layout.pptx': [
		['ppt/presentation.xml', 'p:presentation', 'p'],
		['ppt/presProps.xml', 'p:presentationPr', 'p'],
		['ppt/viewProps.xml', 'p:viewPr', 'p'],
		['ppt/slideMasters/slideMaster1.xml', 'p:sldMaster', 'p'],
		['ppt/slideLayouts/slideLayout1.xml', 'p:sldLayout', 'p'],
		['ppt/slides/slide1.xml', 'p:sld', 'p'],
		['ppt/notesMasters/notesMaster1.xml', 'p:notesMaster', 'p'],
		['ppt/notesSlides/notesSlide1.xml', 'p:notes', 'p'],
		['ppt/theme/theme1.xml', 'a:theme', 'a'],
		['ppt/theme/theme2.xml', 'a:theme', 'a'],
	],
	'corpus/smartart-chart-table-mix.pptx': [
		['ppt/charts/chart1.xml', 'c:chartSpace', 'c'],
		['ppt/charts/style1.xml', 'cs:chartStyle', 'cs'],
		['ppt/charts/colors1.xml', 'cs:colorStyle', 'cs'],
		['ppt/diagrams/data1.xml', 'dgm:dataModel', 'dgm'],
		['ppt/diagrams/layout1.xml', 'dgm:layoutDef', 'dgm'],
		['ppt/diagrams/quickStyle1.xml', 'dgm:styleDef', 'dgm'],
		['ppt/diagrams/colors1.xml', 'dgm:colorsDef', 'dgm'],
	],
} as const satisfies Record<string, ReadonlyArray<readonly [string, string, string]>>;
type Deck = keyof typeof DECKS;

function inject(xml: string, root: string, prefix: string, part: string): string {
	const entry = extension(prefix, part);
	const close = `</${prefix}:extLst></${root}>`;
	if (xml.includes(close)) return xml.replace(close, `${entry}${close}`);
	if (!xml.includes(`</${root}>`)) throw new Error(`${part} has no ${root}`);
	return xml.replace(`</${root}>`, `<${prefix}:extLst>${entry}</${prefix}:extLst></${root}>`);
}

async function deck(name: Deck): Promise<Uint8Array> {
	const zip = await JSZip.loadAsync(readFileSync(fixture(name)));
	for (const [part, root, prefix] of DECKS[name]) {
		const xml = await zip.file(part)!.async('string');
		zip.file(part, inject(xml, root, prefix, part));
	}
	return zip.generateAsync({ type: 'uint8array' });
}

const buffer = (bytes: Uint8Array) =>
	bytes.buffer.slice(bytes.byteOffset, bytes.byteOffset + bytes.byteLength) as ArrayBuffer;

async function survivors(name: Deck, bytes: Uint8Array): Promise<string[]> {
	const zip = await JSZip.loadAsync(bytes);
	const kept: string[] = [];
	for (const [part] of DECKS[name]) {
		const xml = (await zip.file(part)?.async('string')) ?? '';
		if (xml.includes(`uri="${URI}"`) && new RegExp(`<vnd:future[^>]*part="${part}"`).test(xml))
			kept.push(part);
	}
	return kept;
}

describe.each(Object.keys(DECKS) as Deck[])('an unknown extension on every part of %s', (name) => {
	const parts = DECKS[name].map(([part]) => part);

	it('is in the injected deck', async () => {
		expect(await survivors(name, await deck(name))).toEqual(parts);
	});

	it('survives a dirty save of every slide and a clean save of the result', async () => {
		const handler = new PptxHandler();
		const data = await handler.load(buffer(await deck(name)));
		for (const slide of data.slides) slide.isDirty = true;
		const dirty = await handler.save(data.slides);
		expect(await survivors(name, dirty)).toEqual(parts);

		const again = new PptxHandler();
		const reloaded = await again.load(buffer(dirty));
		expect(await survivors(name, await again.save(reloaded.slides))).toEqual(parts);
	});
});
