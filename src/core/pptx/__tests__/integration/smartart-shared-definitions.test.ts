import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';

import { PptxHandler } from '../../core/PptxHandler';
import type { PptxSmartArtColorTransform } from '../../core/types';
import type { SmartArtPptxElement } from '../../core/types/elements';
import { readCorpusFixture } from './real-world-corpus-helpers';

/**
 * PowerPoint writes a colours, quick-style and layout part per diagram, mostly identical. The
 * runtime parses each distinct part once per load and theme state (`parsed-part-cache`)
 * and gives every diagram its own copy of the result.
 */
const DECK = 'smartart-chart-table-mix.pptx';

interface Runtime {
	parser: { parse: (xml: string, validation?: unknown) => unknown };
	themeColorMap: Record<string, string>;
	parseSmartArtColorTransform(
		slidePath: string,
		relId: string,
	): Promise<PptxSmartArtColorTransform | undefined>;
}

async function distinctTexts(pattern: RegExp): Promise<number> {
	const zip = await JSZip.loadAsync(readCorpusFixture(DECK));
	const texts = new Set<string>();
	for (const [name, file] of Object.entries(zip.files))
		if (pattern.test(name)) texts.add(await file.async('string'));
	return texts.size;
}

async function load() {
	const handler = new PptxHandler();
	const runtime = (handler as unknown as { runtime: Runtime }).runtime;
	const parse = runtime.parser.parse.bind(runtime.parser);
	const parsed = { colorsDef: 0, styleDef: 0, layoutDef: 0 };
	runtime.parser.parse = (xml, validation) => {
		for (const root of Object.keys(parsed) as (keyof typeof parsed)[])
			if (typeof xml === 'string' && xml.includes(`:${root} `)) parsed[root]++;
		return validation === undefined ? parse(xml) : parse(xml, validation);
	};
	const data = await handler.load(readCorpusFixture(DECK));
	const diagrams = data.slides.flatMap((slide) =>
		slide.elements
			.filter((element): element is SmartArtPptxElement => element.type === 'smartArt')
			.map((element) => ({ slide, data: element.smartArtData! })),
	);
	return { runtime, parsed, diagrams };
}

describe('shared SmartArt definitions', () => {
	it('parses each distinct definition part once per load', async () => {
		const { parsed, diagrams } = await load();
		expect(diagrams).toHaveLength(4);
		expect(parsed.colorsDef).toBe(await distinctTexts(/^ppt\/diagrams\/colors\d+\.xml$/u));
		expect(parsed.styleDef).toBe(await distinctTexts(/^ppt\/diagrams\/quickStyle\d+\.xml$/u));
		expect(parsed.layoutDef).toBe(await distinctTexts(/^ppt\/diagrams\/layout\d+\.xml$/u));
		expect(parsed.colorsDef).toBeLessThan(diagrams.length);
	});

	it('gives each diagram its own editable copy', async () => {
		const { diagrams } = await load();
		const [first, second] = diagrams.map((diagram) => diagram.data);
		expect(second!.colorTransform).toEqual(first!.colorTransform);
		expect(second!.colorTransform).not.toBe(first!.colorTransform);
		expect(second!.quickStyle).toEqual(first!.quickStyle);
		expect(second!.quickStyle).not.toBe(first!.quickStyle);
		const fills = [...second!.colorTransform!.fillColors];
		first!.colorTransform!.fillColors.push('#123456');
		first!.quickStyle!.labels![0]!.name = 'edited';
		first!.layoutDefinition!.uniqueId = 'urn:test/edited';
		expect(second!.colorTransform!.fillColors).toEqual(fills);
		expect(second!.quickStyle!.labels![0]!.name).not.toBe('edited');
		const again = await load();
		expect(again.diagrams[0]!.data.layoutDefinition!.uniqueId).not.toBe('urn:test/edited');
	});

	it('resolves a shared colours part again under another theme', async () => {
		const { runtime, diagrams } = await load();
		const { slide, data } = diagrams[0]!;
		const slidePath = slide.id;
		const before = await runtime.parseSmartArtColorTransform(slidePath, data.colorsRelId!);
		expect(before?.fillColors).toEqual(data.colorTransform?.fillColors);
		const theme = runtime.themeColorMap;
		runtime.themeColorMap = { ...theme, accent1: '#123456', accent2: '#123456' };
		const after = await runtime.parseSmartArtColorTransform(slidePath, data.colorsRelId!);
		runtime.themeColorMap = theme;
		expect(after?.fillColors).not.toEqual(before?.fillColors);
		expect(after?.fillColors.map((color: string) => color.toUpperCase())).toContain('#123456');
		expect(await runtime.parseSmartArtColorTransform(slidePath, data.colorsRelId!)).toEqual(before);
	});
});
