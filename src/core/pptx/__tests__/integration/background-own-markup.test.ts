import JSZip from 'jszip';
import {
	applyThemeToData,
	duplicateSlide,
	PptxHandler,
	PresentationBuilder,
	type PptxSlide,
} from 'ooxml-core/pptx';
import { afterEach, describe, expect, it } from 'vitest';
import * as Y from 'yjs';
import { mergeSlidePatch, solidBackgroundPatch } from '../../editor/render/slide-background-patch';
import { joinRoom, otherPixel, pixel } from '../helpers/package-collaboration';

const SLIDE = 'ppt/slides/slide1.xml';
const RELS = 'ppt/slides/_rels/slide1.xml.rels';
const IMAGE = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/image';
const LAYOUT_6 = 'ppt/slideLayouts/slideLayout6.xml';
const LAYOUT_7 = 'ppt/slideLayouts/slideLayout7.xml';

const props = (fill: string) => `<p:bgPr>${fill}<a:effectLst/></p:bgPr>`;
const stop = (at: number, color: string) =>
	`<a:gs pos="${at}"><a:schemeClr val="${color}"/></a:gs>`;
const solid = (color: string) => props(`<a:solidFill><a:srgbClr val="${color}"/></a:solidFill>`);

const LINK = 'https://example.invalid/a.png';
const LINKED = props(
	'<a:blipFill><a:blip r:link="rIdLink"/><a:stretch><a:fillRect/></a:stretch></a:blipFill>',
);
const CROPPED = props(
	'<a:blipFill><a:blip r:embed="rIdOwn"/><a:srcRect r="50000"/><a:stretch><a:fillRect/></a:stretch></a:blipFill>',
);
const GRADIENT = props(
	`<a:gradFill rotWithShape="1"><a:gsLst>${stop(0, 'accent1')}${stop(100000, 'accent2')}</a:gsLst><a:path path="circle"><a:fillToRect l="50000" t="50000" r="50000" b="50000"/></a:path></a:gradFill>`,
);
const PATTERN = props(
	'<a:pattFill prst="pct20"><a:fgClr><a:schemeClr val="accent1"/></a:fgClr><a:bgClr><a:schemeClr val="bg1"/></a:bgClr></a:pattFill>',
);
const THEMED = props(
	'<a:solidFill><a:schemeClr val="accent1"><a:lumMod val="75000"/></a:schemeClr></a:solidFill>',
);

const handlers: PptxHandler[] = [];
const docs: Y.Doc[] = [];
afterEach(() => {
	for (const handler of handlers.splice(0)) handler.dispose();
	for (const doc of docs.splice(0)) doc.destroy();
});

async function withBackground(zip: JSZip, part: string, background: string): Promise<void> {
	const xml = await zip.file(part)!.async('string');
	zip.file(part, xml.replace(/<p:cSld([^>]*)>/u, `<p:cSld$1><p:bg>${background}</p:bg>`));
}

/** One slide on layout 7. Layouts 6 and 7 have a colour each. */
async function deck(background?: string): Promise<ArrayBuffer> {
	const { handler, createSlide } = await PresentationBuilder.create();
	const zip = await JSZip.loadAsync(await handler.save([createSlide('Blank').build()]));
	handler.dispose();
	await withBackground(zip, LAYOUT_6, solid('445566'));
	await withBackground(zip, LAYOUT_7, solid('112233'));
	if (background) await withBackground(zip, SLIDE, background);
	const rels = await zip.file(RELS)!.async('string');
	expect(rels).toContain('slideLayout7.xml');
	zip.file('ppt/media/own.png', pixel.split(',')[1]!, { base64: true });
	zip.file(
		RELS,
		rels.replace(
			'</Relationships>',
			`<Relationship Id="rIdOwn" Type="${IMAGE}" Target="../media/own.png"/>` +
				`<Relationship Id="rIdLink" Type="${IMAGE}" Target="${LINK}" TargetMode="External"/></Relationships>`,
		),
	);
	return zip.generateAsync({ type: 'arraybuffer' });
}

async function open(file: ArrayBuffer) {
	const handler = new PptxHandler();
	handlers.push(handler);
	const data = await handler.load(file.slice(0), { preferDataUrls: true });
	return { handler, slides: data.slides, data };
}

/** The slides as another person in the room has them. */
function shared(slides: PptxSlide[]): PptxSlide[] {
	const doc = new Y.Doc();
	const join = new Y.Doc();
	docs.push(doc, join);
	return joinRoom(slides, doc, join).slides;
}

/** What the file has for the slide with this number. */
async function saved(handler: PptxHandler, slides: PptxSlide[], slide = 1) {
	const zip = await JSZip.loadAsync(await handler.save(slides));
	const xml = await zip.file(`ppt/slides/slide${slide}.xml`)!.async('string');
	const rels = await zip.file(`ppt/slides/_rels/slide${slide}.xml.rels`)!.async('string');
	const background = /<p:bg>(.*)<\/p:bg>/su.exec(xml)?.[1];
	const id = /r:embed="([^"]+)"/u.exec(background ?? '')?.[1];
	const rel = [...rels.matchAll(/<Relationship [^>]*>/gu)].find(([el]) => el.includes(`"${id}"`));
	const target = rel && /Target="\.\.\/([^"]+)"/u.exec(rel[0])?.[1];
	return {
		// The writer closes empty elements with a tag of their own.
		background: background?.replace(/<([\w:]+)([^<>]*[^/<>])?><\/\1>/gu, '<$1$2/>'),
		layout: /slideLayout\d+/u.exec(rels)?.[0],
		linked: [...rels.matchAll(/Target="([^"]*)"/gu)].some(([, to]) => to === LINK),
		picture: target && (await zip.file(`ppt/${target}`)?.async('base64')),
	};
}

const RED = '<a:srgbClr val="FF0000"/>';

describe('a background of a slide that shows nothing here', () => {
	const cases: [string, string][] = [
		['a linked picture', LINKED],
		['no fill', props('<a:noFill/>')],
		['no theme style', '<p:bgRef idx="0"><a:schemeClr val="bg2"/></p:bgRef>'],
	];

	it.each(cases)('%s stays when the slide gets another layout', async (_, background) => {
		const { handler, slides } = await open(await deck(background));
		const changed = [...slides];
		await handler.applyLayoutToSlide(0, LAYOUT_6, changed);
		const steps: [PptxSlide[], string][] = [
			[changed, 'slideLayout6'],
			[[{ ...slides[0]!, isDirty: true }], 'slideLayout7'],
			[changed, 'slideLayout6'],
		];
		for (const [step, layout] of steps)
			expect(await saved(handler, step)).toMatchObject({ background, layout, linked: true });
	});

	it.each(cases)('%s stays when somebody else changed the layout', async (_, background) => {
		const file = await deck(background);
		const [person, peer] = [await open(file), await open(file)];
		const before = shared(person.slides);
		expect(await saved(peer.handler, before)).toMatchObject({ background });
		const after = shared(person.slides);
		await person.handler.applyLayoutToSlide(0, LAYOUT_6, after);
		await peer.handler.followSlideLayout(SLIDE, LAYOUT_6);
		expect(await saved(peer.handler, shared(after))).toMatchObject({
			background,
			layout: 'slideLayout6',
			linked: true,
		});
	});
});

describe('a linked picture under a chosen background', () => {
	it.each([
		['alone', (slides: PptxSlide[]) => slides],
		['in a room', shared],
	])('is replaced in the file and comes back with undo (%s)', async (_, share) => {
		const { handler, slides } = await open(await deck(LINKED));
		const red = [mergeSlidePatch(slides[0]!, solidBackgroundPatch('#FF0000'))];
		// Saved twice: the second save finds what the first one wrote in the slide.
		for (let save = 0; save < 2; save++) {
			const { background } = await saved(handler, share(red));
			expect(background).toContain(RED);
			expect(background).not.toContain('a:blip');
		}
		expect(await saved(handler, share(slides))).toMatchObject({ background: LINKED, linked: true });
	});

	it('is still there when a new theme changed the colour shown in its place', async () => {
		const zip = await JSZip.loadAsync(await deck(LINKED));
		const layout = await zip.file(LAYOUT_7)!.async('string');
		zip.file(LAYOUT_7, layout.replace('<a:srgbClr val="112233"/>', '<a:schemeClr val="bg1"/>'));
		const { handler, data } = await open(await zip.generateAsync({ type: 'arraybuffer' }));
		const scheme = { ...data.theme!.colorScheme!, lt1: '#1F1F1F', dk1: '#FFFFFF' };
		await handler.applyTheme(scheme, {}, 'Dark');
		const { slides } = applyThemeToData(data, scheme);
		expect(slides[0]!.backgroundColor).toBe('#1F1F1F');
		expect(await saved(handler, slides)).toMatchObject({ background: LINKED, linked: true });
		const red = [mergeSlidePatch(slides[0]!, solidBackgroundPatch('#FF0000'))];
		expect((await saved(handler, red)).background).toContain(RED);
	});

	it('is still there when only the text of the slide changed', async () => {
		const { handler, slides } = await open(await deck(LINKED));
		const edited = [{ ...slides[0]!, notes: 'A note', isDirty: true }];
		expect(await saved(handler, edited)).toMatchObject({ background: LINKED, linked: true });
	});
});

describe.each([
	['alone', (slides: PptxSlide[]) => slides],
	['in a room', shared],
])('the background of a duplicated slide (%s)', (_, share) => {
	it.each([
		['gradient', GRADIENT],
		['pattern', PATTERN],
		['theme colour', THEMED],
		['theme style', '<p:bgRef idx="1002"><a:schemeClr val="bg2"/></p:bgRef>'],
		['cropped picture', CROPPED],
	])('is written as it was read: %s', async (kind, background) => {
		const { handler, slides } = await open(await deck(background));
		const copy = { ...duplicateSlide(slides[0]!, 2), id: 'slide-new' };
		// The second save finds the slide in the part that the first one gave it.
		for (let save = 0; save < 2; save++) {
			const second = await saved(handler, share([slides[0]!, copy]), 2);
			expect(second.background).toBe(background);
			if (kind === 'cropped picture') expect(second.picture).toBe(pixel.split(',')[1]);
		}
	});

	it('is what somebody chose for the copy, and comes back when that is undone', async () => {
		const { handler, slides } = await open(await deck(CROPPED));
		const copy = { ...duplicateSlide(slides[0]!, 2), id: 'slide-new' };
		const save = (slide: PptxSlide) => saved(handler, share([slides[0]!, slide]), 2);
		const red = mergeSlidePatch(copy, solidBackgroundPatch('#FF0000'));
		expect((await save(red)).background).toContain(RED);
		expect(await save(copy)).toMatchObject({
			background: CROPPED,
			picture: pixel.split(',')[1],
		});
		const replaced = mergeSlidePatch(copy, { backgroundImage: otherPixel });
		expect((await save(replaced)).picture).toBe(otherPixel.split(',')[1]);
		expect(await save(copy)).toMatchObject({
			background: CROPPED,
			picture: pixel.split(',')[1],
		});
	});

	it('still follows the layout when the slide did', async () => {
		const { handler, slides } = await open(await deck());
		const copy = { ...duplicateSlide(slides[0]!, 2), id: 'slide-new' };
		expect(await saved(handler, share([slides[0]!, copy]), 2)).toMatchObject({
			background: undefined,
			layout: 'slideLayout7',
		});
	});
});

describe('a layout change that was undone', () => {
	it('leaves no colour on the slide when it was saved in between', async () => {
		const { handler, slides } = await open(await deck());
		const changed = [...slides];
		await handler.applyLayoutToSlide(0, LAYOUT_6, changed);
		for (const [step, layout] of [
			[changed, 'slideLayout6'],
			[slides, 'slideLayout7'],
			[changed, 'slideLayout6'],
		] as const)
			expect(await saved(handler, [...step])).toMatchObject({ background: undefined, layout });
	});

	it('is not in the file when nothing was saved in between', async () => {
		const { handler, slides } = await open(await deck());
		await handler.applyLayoutToSlide(0, LAYOUT_6, [...slides]);
		expect(await saved(handler, slides)).toMatchObject({
			background: undefined,
			layout: 'slideLayout7',
		});
	});
});
