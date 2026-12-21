import JSZip from 'jszip';
import { readFile } from 'node:fs/promises';
import { XMLParser } from 'fast-xml-parser';
import { describe, expect, it } from 'vitest';
import {
	hasTextProperties,
	type PptxElement,
	type TextPptxElement,
	type TextStyle,
} from '../../core/types';
import { PptxHandler } from '../../core/PptxHandler';
import { mergeTextStyleUpdate } from '../../editor/render/font-family-update';
import {
	applyToSelectedParagraphs,
	overrideSelectedParagraphIndents,
	paragraphOverridePatch,
	withExclusiveLineSpacing,
} from '../../editor/render/text-style-scope';

it('saves percent spacing over exact spacing while retaining paragraph levels and independent indents', async () => {
	const { handler, data } = await PptxHandler.createBlank({ initialSlideCount: 1 });
	const reopened = new PptxHandler();
	try {
		const element: TextPptxElement = {
			type: 'text',
			id: 'scope',
			x: 40,
			y: 40,
			width: 400,
			height: 200,
			text: 'First\nSecond',
			textStyle: { fontSize: 24, lineSpacingExactPt: 18 },
			paragraphIndents: [
				{ marginLeft: 12, indent: 5 },
				{ marginLeft: 24, indent: 7 },
			],
			textSegments: [
				{
					text: 'First',
					style: { fontSize: 24 },
					paragraphProperties: {
						lineSpacingExactPt: 24,
						paragraphMarginLeft: 12,
						paragraphIndent: 5,
					},
				},
				{ text: '\n', style: { fontSize: 24 }, isParagraphBreak: true },
				{
					text: 'Second',
					style: { fontSize: 24 },
					paragraphLevel: 2,
					paragraphProperties: { lineSpacing: 1.5, paragraphMarginLeft: 24, paragraphIndent: 7 },
				},
			],
		};
		const before = structuredClone(element);
		const update = withExclusiveLineSpacing({ lineSpacing: 2, paragraphMarginLeft: 36 });
		const patch = paragraphOverridePatch(element, update);
		expect(element).toEqual(before);
		Object.assign(element, patch, { textStyle: mergeTextStyleUpdate(element.textStyle, update) });
		data.slides[0]!.elements.push(element as PptxElement);
		const bytes = await handler.save(data.slides);
		const zip = await JSZip.loadAsync(bytes);
		const slide = new XMLParser({ ignoreAttributes: false }).parse(
			await zip.file('ppt/slides/slide1.xml')!.async('string'),
		);
		const shape = slide['p:sld']['p:cSld']['p:spTree']['p:sp'];
		const paragraphs = shape['p:txBody']['a:p'];
		expect(paragraphs).toHaveLength(2);
		for (const paragraph of paragraphs) {
			expect(paragraph['a:pPr']['a:lnSpc']).toEqual({ 'a:spcPct': { '@_val': '200000' } });
		}
		const saved = await reopened.load(bytes);
		const target = saved.slides[0]!.elements.find(
			(entry) => entry.type === 'text' && entry.text === element.text,
		);
		if (!target || target.type !== 'text') throw new Error('Missing saved paragraphs');
		const first = target.textSegments?.find((segment) => segment.text === 'First');
		const second = target.textSegments?.find((segment) => segment.text === 'Second');
		expect(first?.paragraphProperties).toMatchObject({
			lineSpacing: 2,
			paragraphMarginLeft: 36,
			paragraphIndent: 5,
		});
		expect(second?.paragraphProperties).toMatchObject({
			lineSpacing: 2,
			paragraphMarginLeft: 36,
			paragraphIndent: 7,
		});
		expect(first?.paragraphProperties?.lineSpacingExactPt).toBeUndefined();
		expect(second?.paragraphLevel).toBe(2);
	} finally {
		handler.dispose();
		reopened.dispose();
	}
});

it.each(['<a:buChar char="•"/>', '<a:buAutoNum type="arabicPeriod"/>'])(
	'retains list and soft-break XML while authoring inherited spacing: %s',
	async (bullet) => {
		const source = await readFile(new URL('../fixtures/e2e/linked-textbox.pptx', import.meta.url));
		const zip = await JSZip.loadAsync(source);
		const xml = await zip.file('ppt/slides/slide1.xml')!.async('string');
		const body = `<p:txBody><a:bodyPr/><a:lstStyle><a:lvl1pPr><a:lnSpc><a:spcPct val="150000"/></a:lnSpc></a:lvl1pPr></a:lstStyle><a:p><a:pPr><a:lnSpc><a:spcPct val="120000"/></a:lnSpc></a:pPr><a:r><a:t>First</a:t></a:r></a:p><a:p><a:pPr>${bullet}</a:pPr><a:r><a:t>Second</a:t></a:r><a:br/><a:r><a:t>continued</a:t></a:r></a:p><a:p><a:endParaRPr lang="fr-FR"/></a:p></p:txBody>`;
		zip.file('ppt/slides/slide1.xml', xml.replace(/<p:txBody>[\s\S]*?<\/p:txBody>/u, body));
		const handler = new PptxHandler();
		const reopened = new PptxHandler();
		try {
			const data = await handler.load(await zip.generateAsync({ type: 'arraybuffer' }));
			const target = data.slides[0]!.elements.find(
				(e) => hasTextProperties(e) && e.text?.startsWith('First'),
			)!;
			if (!hasTextProperties(target)) throw new Error('Missing source shape');
			const update = withExclusiveLineSpacing({ lineSpacing: 1.2 });
			Object.assign(target, paragraphOverridePatch(target, update), {
				textStyle: mergeTextStyleUpdate(target.textStyle, update),
			});
			const bytes = await handler.save(data.slides);
			const savedZip = await JSZip.loadAsync(bytes);
			const savedXml = await savedZip.file('ppt/slides/slide1.xml')!.async('string');
			const savedBody = savedXml.match(/<p:txBody>[\s\S]*?<\/p:txBody>/u)![0];
			const paragraphs = savedBody.match(/<a:p>[\s\S]*?<\/a:p>/gu)!;
			expect(paragraphs).toHaveLength(3);
			for (const paragraph of paragraphs) expect(paragraph).toContain('<a:spcPct val="120000"');
			expect(savedBody).toContain('val="150000"');
			expect(paragraphs[1]).toContain(
				bullet.startsWith('<a:buChar') ? '<a:buChar' : '<a:buAutoNum',
			);
			expect(paragraphs[1]).toContain('<a:br');
			expect(paragraphs[2]).toContain('lang="fr-FR"');
			const result = await reopened.load(bytes);
			const restored = result.slides[0]!.elements.find(
				(e) => hasTextProperties(e) && e.text?.startsWith('First'),
			)!;
			if (!hasTextProperties(restored)) throw new Error('Missing restored shape');
			expect(restored.textStyle?.inheritedParagraphSpacing?.[0]?.lineSpacing).toBe(1.5);
		} finally {
			handler.dispose();
			reopened.dispose();
		}
	},
);

/** Load a deck whose shape has three paragraphs that each declare different `a:pPr` members. */
async function loadDeclaringParagraphs(handler: PptxHandler) {
	const source = await readFile(new URL('../fixtures/e2e/linked-textbox.pptx', import.meta.url));
	const zip = await JSZip.loadAsync(source);
	const xml = await zip.file('ppt/slides/slide1.xml')!.async('string');
	const body = `<p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:pPr algn="l" rtl="0"/><a:r><a:t>First</a:t></a:r></a:p><a:p><a:pPr marL="342900" indent="-342900"/><a:r><a:t>Second</a:t></a:r></a:p><a:p><a:pPr lvl="1"/><a:r><a:t>Third</a:t></a:r></a:p></p:txBody>`;
	zip.file('ppt/slides/slide1.xml', xml.replace(/<p:txBody>[\s\S]*?<\/p:txBody>/u, body));
	const data = await handler.load(await zip.generateAsync({ type: 'arraybuffer' }));
	const target = data.slides[0]!.elements.find(
		(element) => hasTextProperties(element) && element.text?.startsWith('First'),
	);
	if (!target || !hasTextProperties(target)) throw new Error('Missing source shape');
	return { data, target };
}

it.each([
	[{ align: 'center' }, /algn="ctr"/u],
	[{ rtl: true }, /rtl="1"/u],
	[{ lineSpacing: 2 }, /<a:spcPct val="200000"/u],
	[{ paragraphSpacingBefore: 12 }, /<a:spcBef>/u],
	[{ paragraphSpacingAfter: 12 }, /<a:spcAft>/u],
	[{ paragraphMarginLeft: 48 }, /marL="457200"/u],
	[{ paragraphIndent: 24 }, /indent="228600"/u],
] as [Partial<TextStyle>, RegExp][])(
	'saves %o on every paragraph, whatever each one declared',
	async (change, expected) => {
		const handler = new PptxHandler();
		const reopened = new PptxHandler();
		try {
			const { data, target } = await loadDeclaringParagraphs(handler);
			const update = withExclusiveLineSpacing(change);
			Object.assign(target, paragraphOverridePatch(target, update), {
				textStyle: mergeTextStyleUpdate(target.textStyle, update),
			});
			const bytes = await handler.save(data.slides);
			const zip = await JSZip.loadAsync(bytes);
			const xml = await zip.file('ppt/slides/slide1.xml')!.async('string');
			const body = xml.match(/<p:txBody>[\s\S]*?<\/p:txBody>/u)![0];
			const paragraphs = body.match(/<a:p>[\s\S]*?<\/a:p>/gu)!;
			expect(paragraphs).toHaveLength(3);
			for (const paragraph of paragraphs) {
				expect(paragraph).toMatch(expected);
			}
			const saved = await reopened.load(bytes);
			const restored = saved.slides[0]!.elements.find(
				(element) => hasTextProperties(element) && element.text?.startsWith('First'),
			);
			if (!restored || !hasTextProperties(restored)) throw new Error('Missing saved shape');
			const first = restored.textSegments?.find((segment) => segment.text === 'First');
			expect(first?.paragraphProperties).toMatchObject(change);
		} finally {
			handler.dispose();
			reopened.dispose();
		}
	},
);

type ParagraphXml = Record<string, unknown>;

const LIST_STYLES = [
	'<a:lstStyle/>',
	'<a:lstStyle><a:lvl1pPr marL="114300" algn="r"><a:spcBef><a:spcPts val="300"/></a:spcBef><a:defRPr sz="2000"/></a:lvl1pPr></a:lstStyle>',
];

/** Three paragraphs: only the second declares properties, and loading must not lend them out. */
async function editParagraphs(
	listStyle: string,
	edit: (element: TextPptxElement) => void,
): Promise<{ before: ParagraphXml[]; after: ParagraphXml[]; listLevel: ParagraphXml }> {
	const source = await readFile(new URL('../fixtures/e2e/linked-textbox.pptx', import.meta.url));
	const zip = await JSZip.loadAsync(source);
	const xml = await zip.file('ppt/slides/slide1.xml')!.async('string');
	const body = `<p:txBody><a:bodyPr/>${listStyle}<a:p><a:r><a:t>First</a:t></a:r></a:p><a:p><a:pPr marL="342900" indent="-342900"><a:spcBef><a:spcPts val="600"/></a:spcBef><a:buChar char="\u2022"/><a:tabLst><a:tab pos="914400" algn="l"/></a:tabLst></a:pPr><a:r><a:t>Second</a:t></a:r></a:p><a:p><a:r><a:t>Third</a:t></a:r></a:p></p:txBody>`;
	zip.file('ppt/slides/slide1.xml', xml.replace(/<p:txBody>[\s\S]*?<\/p:txBody>/u, body));
	const read = (text: string) => {
		const match = text.match(/<p:txBody>[\s\S]*?<\/p:txBody>/u)![0];
		const parsed = new XMLParser({ ignoreAttributes: false }).parse(match)['p:txBody'];
		return {
			paragraphs: (parsed['a:p'] as ParagraphXml[]).map(
				(paragraph) => (paragraph['a:pPr'] as ParagraphXml | undefined) ?? {},
			),
			listLevel: (parsed['a:lstStyle']['a:lvl1pPr'] ?? {}) as ParagraphXml,
		};
	};
	const handler = new PptxHandler();
	try {
		const data = await handler.load(await zip.generateAsync({ type: 'arraybuffer' }));
		const target = data.slides[0]!.elements.find(
			(element) => hasTextProperties(element) && element.text?.startsWith('First'),
		);
		if (!target || !hasTextProperties(target)) throw new Error('Missing source shape');
		edit(target as TextPptxElement);
		const saved = await JSZip.loadAsync(await handler.save(data.slides));
		const result = read(await saved.file('ppt/slides/slide1.xml')!.async('string'));
		return {
			before: read(body).paragraphs,
			after: result.paragraphs,
			listLevel: result.listLevel,
		};
	} finally {
		handler.dispose();
	}
}

describe.each(LIST_STYLES)('what an edit saves with %s', (listStyle) => {
	it.each([
		['First', { align: 'center' }, { '@_algn': 'ctr' }],
		['Second', { align: 'center' }, { '@_algn': 'ctr' }],
		['Third', { align: 'center' }, { '@_algn': 'ctr' }],
		['First', { rtl: true }, { '@_rtl': '1' }],
		['Second', { rtl: true }, { '@_rtl': '1' }],
		['First', { paragraphSpacingBefore: 16 }, { 'a:spcBef': { 'a:spcPts': { '@_val': '1200' } } }],
		['First', { paragraphMarginLeft: 48 }, { '@_marL': '457200' }],
		['First', { paragraphIndent: 24 }, { '@_indent': '228600' }],
		['First', { lineSpacing: 2 }, { 'a:lnSpc': { 'a:spcPct': { '@_val': '200000' } } }],
	] as [string, Partial<TextStyle>, ParagraphXml][])(
		'adds to the selected paragraph %s only %o',
		async (name, change, expected) => {
			const { before, after } = await editParagraphs(listStyle, (element) => {
				const segments = element.textSegments!;
				const index = segments.findIndex((segment) => segment.text === name);
				element.textSegments = applyToSelectedParagraphs(
					segments,
					index,
					index,
					withExclusiveLineSpacing(change),
					element.textStyle,
				);
			});
			const at = ['First', 'Second', 'Third'].indexOf(name);
			expect(after).toEqual(
				before.map((paragraph, index) =>
					index === at ? { ...paragraph, ...expected } : paragraph,
				),
			);
		},
	);

	it.each([
		[{ align: 'center' }, { '@_algn': 'ctr' }],
		[{ rtl: true }, { '@_rtl': '1' }],
		[{ paragraphSpacingBefore: 16 }, { 'a:spcBef': { 'a:spcPts': { '@_val': '1200' } } }],
		[{ paragraphSpacingAfter: 16 }, { 'a:spcAft': { 'a:spcPts': { '@_val': '1200' } } }],
		[{ lineSpacing: 2 }, { 'a:lnSpc': { 'a:spcPct': { '@_val': '200000' } } }],
		[{ paragraphMarginLeft: 48 }, { '@_marL': '457200' }],
		[{ paragraphIndent: 24 }, { '@_indent': '228600' }],
	] as [Partial<TextStyle>, ParagraphXml][])(
		'gives every paragraph %o and nothing of another one',
		async (change, expected) => {
			const { before, after, listLevel } = await editParagraphs(listStyle, (element) => {
				const update = withExclusiveLineSpacing(change);
				Object.assign(element, paragraphOverridePatch(element, update), {
					textStyle: mergeTextStyleUpdate(element.textStyle, update),
				});
			});
			// A paragraph that declares nothing takes the edit from the list style, or declares just it.
			for (const index of [0, 2]) {
				expect({ ...expected, ...after[index] }).toEqual(expected);
				expect({ ...listLevel, ...after[index] }).toMatchObject(expected);
			}
			expect(after[1]).toEqual({ ...before[1], ...expected });
		},
	);
});

it('saves and reloads an indent and spacing of one paragraph of an authored box', async () => {
	const { handler, data } = await PptxHandler.createBlank({ initialSlideCount: 1 });
	const reopened = new PptxHandler();
	try {
		const element: TextPptxElement = {
			type: 'text',
			id: 'one',
			x: 40,
			y: 40,
			width: 400,
			height: 200,
			text: 'First\nSecond\nThird',
			textStyle: { fontSize: 24, paragraphMarginLeft: 12 },
			textSegments: [
				{ text: 'First', style: {} },
				{ text: '\n', style: {}, isParagraphBreak: true },
				{ text: 'Second', style: {} },
				{ text: '\n', style: {}, isParagraphBreak: true },
				{ text: 'Third', style: {} },
			],
		};
		const change = { paragraphMarginLeft: 48, paragraphSpacingBefore: 16 };
		const segments = element.textSegments!;
		Object.assign(element, overrideSelectedParagraphIndents(element, segments, 2, 2, change), {
			textSegments: applyToSelectedParagraphs(segments, 2, 2, change, element.textStyle),
		});
		data.slides[0]!.elements.push(element as PptxElement);
		const saved = await reopened.load(await handler.save(data.slides));
		const target = saved.slides[0]!.elements.find(
			(entry) => entry.type === 'text' && entry.text === element.text,
		) as TextPptxElement;
		expect(target.paragraphIndents?.map((entry) => entry.marginLeft)).toEqual([12, 48, 12]);
		const spacing = target
			.textSegments!.filter((segment) => segment.text !== '\n')
			.map((segment) => segment.paragraphProperties?.paragraphSpacingBefore);
		expect(spacing).toEqual([undefined, 16, undefined]);
	} finally {
		handler.dispose();
		reopened.dispose();
	}
});
