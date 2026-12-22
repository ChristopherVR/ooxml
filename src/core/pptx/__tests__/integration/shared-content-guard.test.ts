import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import * as Y from 'yjs';

import { PresentationBuilder } from '../../core/builders/sdk/PresentationBuilder';
import { PptxHandler } from '../../core/PptxHandler';
import type { PptxElement, PptxSlide } from '../../core/types';
import { cloneSlide } from '../../core/utils/clone-utils';
import { shareModel } from '../../core/utils/shared-model';
import { reconcileSlidesInYDoc } from '../../editor/render/collaboration-reconcile';
import {
	continueRoomValues,
	noteLocalText,
	readSlidesFromYDoc,
} from '../../editor/render/collaboration-sync';
import { buildSaveSlides } from '../../editor/render/template-editing';
import { asDoc, factories } from '../helpers/package-collaboration';

const box = { x: 10, y: 10, width: 100, height: 50 };

function shape(fields: Record<string, unknown>): PptxElement {
	return {
		id: 'mine',
		type: 'text',
		...box,
		text: 'Go',
		textSegments: [{ text: 'Go', style: {} }],
		...fields,
	} as unknown as PptxElement;
}

async function open(elements: PptxElement[] = []) {
	const { handler, data, createSlide } = await PresentationBuilder.create();
	const slide = createSlide('Blank').build();
	slide.elements.push(...elements);
	data.slides.push(slide);
	const bytes = await handler.save(data.slides);
	const opened = new PptxHandler();
	const loaded = await opened.load(bytes.buffer as ArrayBuffer);
	return { handler: opened, slides: loaded.slides };
}

/** The slide as a shared session gives it, after someone else put `element` on it. */
const shared = (slide: PptxSlide, ...elements: PptxElement[]): PptxSlide => {
	const copy = cloneSlide(slide);
	copy.elements = [...copy.elements, ...elements];
	return shareModel(copy);
};

async function saved(handler: PptxHandler, slides: PptxSlide[]) {
	const zip = await JSZip.loadAsync(await handler.save(slides));
	const read = async (path: string) => (await zip.file(path)?.async('string')) ?? '';
	return {
		slide: await read('ppt/slides/slide1.xml'),
		rels: await read('ppt/slides/_rels/slide1.xml.rels'),
		codes: handler.getCompatibilityWarnings().map(({ code }) => code),
	};
}

const CODE = 'COLLABORATION_REMOTE_VALUE_REJECTED';
const PROGRAM = { action: 'ppaction://program', url: 'C:\\Tools\\tool.exe' };

describe('content of other people in a saved deck', () => {
	it.each([
		['a program', { actionClick: PROGRAM }],
		['a macro', { actionHover: { action: 'ppaction://macro?name=Run' } }],
		['a file', { actionClick: { action: 'ppaction://hlinkfile', url: 'file:///C:/a.docx' } }],
		['an OLE command', { actionClick: { action: 'ppaction://ole?verb=0' } }],
		['a share address', { actionClick: { url: '\\\\host.test\\share\\a.pptx' } }],
		[
			'a run link to a file',
			{ textSegments: [{ text: 'Go', style: { hyperlink: 'file:///C:/a.docx' } }] },
		],
	])('leaves out %s, says so, and leaves the model alone', async (_name, fields) => {
		const { handler, slides } = await open();
		const slide = shared(slides[0]!, shape(fields));
		const before = JSON.stringify(slide);
		const file = await saved(handler, [slide]);
		expect(file.slide).toContain('Go');
		expect(file.slide).not.toMatch(/ppaction:\/\/(?:program|macro|hlinkfile|ole)/u);
		expect(file.rels).not.toContain('TargetMode="External"');
		expect(file.codes).toContain(CODE);
		expect(JSON.stringify(slide)).toBe(before);
	});

	it.each([
		['a web address', { actionClick: { url: 'https://example.test/' } }, 'https://example.test/'],
		['mail', { actionClick: { url: 'mailto:a@example.test' } }, 'mailto:a@example.test'],
		['a phone number', { actionClick: { url: 'tel:+123' } }, 'tel:+123'],
	])('keeps %s', async (_name, fields, target) => {
		const { handler, slides } = await open();
		const file = await saved(handler, [shared(slides[0]!, shape(fields))]);
		expect(file.rels).toContain(target);
		expect(file.codes).not.toContain(CODE);
	});

	it('keeps the commands of the slide show', async () => {
		const { handler, slides } = await open();
		const action = 'ppaction://hlinkshowjump?jump=nextslide';
		const file = await saved(handler, [shared(slides[0]!, shape({ actionClick: { action } }))]);
		expect(file.slide).toContain(action);
		expect(file.codes).not.toContain(CODE);
	});

	it('keeps what the opened file has itself', async () => {
		const { handler, slides } = await open([shape({ actionClick: PROGRAM })]);
		const slide = shared(slides[0]!);
		slide.elements[0]!.x += 5;
		const file = await saved(handler, [slide]);
		expect(file.slide).toContain('ppaction://program');
		expect(file.rels).toContain('tool.exe');
		expect(file.codes).not.toContain(CODE);
	});

	it('keeps what the opened file had when an undo brings it back after a save', async () => {
		const { handler, slides } = await open([shape({ actionClick: PROGRAM })]);
		const without = shared(slides[0]!);
		without.elements = [];
		expect((await saved(handler, [without])).slide).not.toContain('ppaction://program');
		const back = await saved(handler, [shared(slides[0]!)]);
		expect(back.slide).toContain('ppaction://program');
		expect(back.codes).not.toContain(CODE);
	});

	it('does not touch a deck outside a shared session', async () => {
		const { handler, slides } = await open();
		slides[0]!.elements.push(shape({ actionClick: PROGRAM }));
		expect((await saved(handler, slides)).slide).toContain('ppaction://program');
	});

	it('leaves out timing with a command that is not for media, and keeps playFrom', async () => {
		const timing = (type: string, cmd: string) => ({
			'p:tnLst': {
				'p:par': {
					'p:cTn': {
						'@_id': '1',
						'@_nodeType': 'tmRoot',
						'p:childTnLst': {
							'p:cmd': {
								'@_type': type,
								'@_cmd': cmd,
								'p:cBhvr': {
									'p:cTn': { '@_id': '2', '@_dur': '1' },
									'p:tgtEl': { 'p:sldTgt': {} },
								},
							},
						},
					},
				},
			},
		});
		const { handler, slides } = await open();
		const verb = shared(slides[0]!);
		verb.rawTiming = timing('verb', '0');
		const refused = await saved(handler, [verb]);
		expect(refused.slide).not.toContain('<p:cmd');
		expect(refused.codes).toContain(CODE);
		const play = shared(slides[0]!);
		play.rawTiming = timing('call', 'playFrom(0.0)');
		expect((await saved(handler, [play])).slide).toContain('playFrom(0.0)');
	});

	it('drops a key of raw markup that is not a name', async () => {
		const { handler, slides } = await open([shape({})]);
		const slide = shared(slides[0]!);
		const raw = slide.elements[0]!.rawXml as Record<string, Record<string, unknown>>;
		raw['p:nvSpPr']!['p:nvPr'] = { 'p:x><a:hlinkClick action="ppaction://macro"/><p:y': '' };
		slide.elements[0]!.x += 5;
		const file = await saved(handler, [slide]);
		expect(file.slide).not.toContain('ppaction://macro');
		expect(file.codes).toContain(CODE);
	});

	it('saves a foreign notes equation without its link, and leaves the model alone', async () => {
		const { handler, slides } = await open();
		const slide = shared(slides[0]!);
		const markup = {
			'm:oMath': { 'm:r': { 'a:rPr': { '@_b': '1', 'a:hlinkClick': {} }, 'm:t': 'x' } },
		};
		slide.notes = '[Equation]';
		slide.notesSegments = [
			{
				text: '[Equation]',
				style: {},
				equationXml: markup,
				equationSourceXml: { 'a14:m': markup },
			},
		] as unknown as NonNullable<PptxSlide['notesSegments']>;
		const before = JSON.stringify(slide);
		const zip = await JSZip.loadAsync(await handler.save([slide]));
		const notes = await zip.file('ppt/notesSlides/notesSlide1.xml')!.async('string');
		expect(notes).toContain('<m:oMath');
		expect(notes).not.toContain('hlinkClick');
		expect(handler.getCompatibilityWarnings().map(({ code }) => code)).toContain(CODE);
		expect(JSON.stringify(slide)).toBe(before);
	});

	it('looks into a group whose child has the id of an inherited shape', async () => {
		const { handler, slides } = await open();
		const child = shape({ id: 'layout-x', actionClick: PROGRAM });
		const group = { id: 'group', type: 'group', ...box, children: [child] };
		const slide = shared(slides[0]!, group as unknown as PptxElement);
		const file = await saved(handler, [slide]);
		expect(file.slide).toContain('Go');
		expect(file.slide).not.toContain('ppaction://program');
		expect(file.codes).toContain(CODE);
		expect(child.actionClick).toEqual(PROGRAM);
	});

	it.each([
		['an action', { 'a:hlinkClick': { '@_r:id': '', '@_action': 'ppaction://macro?name=Run' } }],
		['a name', { 'p:x><a:hlinkClick action="ppaction://macro"/><p:y': '' }],
	])('takes an inherited shape with %s off the copy and leaves it whole', async (_name, inner) => {
		const { handler, slides } = await open();
		const rawXml = {
			'p:nvSpPr': { 'p:cNvPr': { '@_id': '90', '@_name': 'x', ...inner }, 'p:cNvSpPr': {} },
			'p:spPr': {},
		};
		const slide = shared(slides[0]!, shape({ id: 'layout-x', rawXml }));
		const element = slide.elements.at(-1)!;
		const before = structuredClone(element.rawXml);
		const zip = await JSZip.loadAsync(await handler.save([slide]));
		for (const path of Object.keys(zip.files)) {
			if (!/^ppt\/slide.*\.xml$/u.test(path)) continue;
			expect(await zip.file(path)!.async('string')).not.toContain('ppaction://macro');
		}
		expect(slide.elements).toContain(element);
		expect(element.rawXml).toEqual(before);
		expect(handler.getCompatibilityWarnings().map(({ code }) => code)).toContain(CODE);
	});

	it.each([
		['an element', { 'a:hlinkClick#pptx-order-1': { '@_action': 'ppaction://macro?name=Run' } }],
		['an attribute', { 'a:hlinkClick': { '@_action#pptx-order-1': 'ppaction://macro?name=Run' } }],
		['a value', { 'a:hlinkClick': { '@_action': 'ppaction://ma#pptx-order-1cro?name=Run' } }],
	])('is not misled by an order mark in %s', async (_name, inner) => {
		const { handler, slides } = await open([shape({})]);
		const slide = shared(slides[0]!);
		const raw = slide.elements[0]!.rawXml as Record<string, Record<string, object>>;
		Object.assign(raw['p:nvSpPr']!['p:cNvPr']!, inner);
		slide.elements[0]!.x += 5;
		const file = await saved(handler, [slide]);
		expect(file.slide).not.toContain('ppaction://macro');
		expect(file.codes).toContain(CODE);
	});

	it('is not misled by an order mark before an address', async () => {
		const { handler, slides } = await open();
		const link = { actionClick: { url: '#pptx-order-1file:///C:/a.docx' } };
		const file = await saved(handler, [shared(slides[0]!, shape(link))]);
		expect(file.rels).not.toContain('file:///');
		expect(file.codes).toContain(CODE);
	});

	it.each(['/ppt/slides/slide2.xml', '../slides/second.xml'])(
		'keeps a jump of the opened file to %s',
		async (target) => {
			const { handler, data, createSlide } = await PresentationBuilder.create();
			const jump = shape({
				actionClick: { action: 'ppaction://hlinksldjump', targetSlideIndex: 1 },
			});
			data.slides.push(createSlide('Blank').build(), createSlide('Blank').build());
			data.slides[0]!.elements.push(jump);
			const zip = await JSZip.loadAsync(await handler.save(data.slides));
			const edit = async (path: string, from: string, to: string) =>
				zip.file(path, (await zip.file(path)!.async('string')).replace(from, to));
			if (target.endsWith('second.xml')) {
				for (const [from, to] of [
					['ppt/slides/slide2.xml', 'ppt/slides/second.xml'],
					['ppt/slides/_rels/slide2.xml.rels', 'ppt/slides/_rels/second.xml.rels'],
				] as const) {
					zip.file(to, await zip.file(from)!.async('string'));
					zip.remove(from);
				}
				await edit('[Content_Types].xml', '/slide2.xml', '/second.xml');
				await edit('ppt/_rels/presentation.xml.rels', 'slides/slide2.xml', 'slides/second.xml');
			}
			await edit(
				'ppt/slides/_rels/slide1.xml.rels',
				/Target="([^"]*slide2\.xml)"/u.exec(
					await zip.file('ppt/slides/_rels/slide1.xml.rels')!.async('string'),
				)![1]!,
				target,
			);
			const opened = new PptxHandler();
			const loaded = await opened.load(await zip.generateAsync({ type: 'arraybuffer' }));
			const slide = shared(loaded.slides[0]!);
			slide.elements[0]!.x += 5;
			const file = await saved(opened, [slide, loaded.slides[1]!]);
			expect(file.slide).toContain('ppaction://hlinksldjump');
			expect(file.codes).not.toContain(CODE);
		},
	);
});

describe('what the person at this page adds in a session', () => {
	const macro = { actionClick: { action: 'ppaction://macro?name=Theirs' } };
	const publish = (doc: Y.Doc, slides: PptxSlide[]) =>
		reconcileSlidesInYDoc(slides, asDoc(doc), factories);
	const withShape = (slide: PptxSlide, element: PptxElement): PptxSlide => ({
		...slide,
		elements: [...slide.elements, element],
	});

	it('is saved, also from before the deck was shared, and after it came back', async () => {
		const { handler, slides } = await open();
		const doc = new Y.Doc();
		const link = shape({ id: 'link', actionClick: { url: 'file:///C:/a.docx' } });
		publish(doc, [withShape(slides[0]!, link)]);
		const [room] = readSlidesFromYDoc(asDoc(doc));
		const edited = withShape(room!, shape({ actionClick: PROGRAM }));
		// Before the change is in the room, and after.
		for (const step of ['made', 'shared']) {
			const shown = step === 'made' ? [edited] : readSlidesFromYDoc(asDoc(doc));
			const file = await saved(handler, shown);
			expect(file.slide).toContain('ppaction://program');
			expect(file.rels).toContain('file:///C:/a.docx');
			expect(file.codes).not.toContain(CODE);
			publish(doc, [edited]);
		}
	});

	it('is not what a co-author added, also when it is copied or published again here', async () => {
		const { handler, slides } = await open();
		const mine = new Y.Doc();
		const theirs = new Y.Doc();
		publish(mine, slides);
		Y.applyUpdate(theirs, Y.encodeStateAsUpdate(mine));
		publish(theirs, [withShape(readSlidesFromYDoc(asDoc(theirs))[0]!, shape(macro))]);
		Y.applyUpdate(mine, Y.encodeStateAsUpdate(theirs));
		const [room] = readSlidesFromYDoc(asDoc(mine));
		const copy = structuredClone(room!.elements.at(-1)!);
		const edited = withShape(room!, { ...copy, id: 'copy' });
		for (let round = 0; round < 2; round++) {
			const file = await saved(handler, [edited]);
			expect(file.slide).not.toContain('ppaction://macro');
			expect(file.codes).toContain(CODE);
			publish(mine, [edited]);
		}
		const [warning] = handler.getCompatibilityWarnings().filter(({ code }) => code === CODE);
		expect(warning?.message).not.toMatch(/collaborator/iu);
	});

	it('is saved when it was typed in an editor that was still open', async () => {
		const { handler, slides } = await open();
		const doc = new Y.Doc();
		publish(doc, slides);
		const style = { hyperlink: 'file:///C:/typed.docx' };
		noteLocalText(asDoc(doc), [{ insert: 'Go', attributes: { s: JSON.stringify(style) } }]);
		const typed = shape({ textSegments: [{ text: 'Go', style }] });
		// The open editor writes into the room itself, before the slides do.
		const other = new Y.Doc();
		Y.applyUpdate(other, Y.encodeStateAsUpdate(doc));
		publish(other, [withShape(readSlidesFromYDoc(asDoc(other))[0]!, typed)]);
		Y.applyUpdate(doc, Y.encodeStateAsUpdate(other));
		const file = await saved(handler, readSlidesFromYDoc(asDoc(doc)));
		expect(file.rels).toContain('file:///C:/typed.docx');
		expect(file.codes).not.toContain(CODE);
	});

	/** The room after someone else put `element` on the first slide of it. */
	const addedByOther = (doc: Y.Doc, element: PptxElement): PptxSlide[] => {
		const theirs = new Y.Doc();
		Y.applyUpdate(theirs, Y.encodeStateAsUpdate(doc));
		publish(theirs, [withShape(readSlidesFromYDoc(asDoc(theirs))[0]!, element)]);
		Y.applyUpdate(doc, Y.encodeStateAsUpdate(theirs));
		return readSlidesFromYDoc(asDoc(doc));
	};

	it.each(['attached', 'only published'])(
		"does not count a co-author's when the deck is shared again in a new room (%s)",
		async (how) => {
			const { handler, slides } = await open();
			const first = new Y.Doc();
			publish(first, slides);
			const shown = addedByOther(first, shape(macro));
			const second = new Y.Doc();
			if (how === 'attached') continueRoomValues(asDoc(second), shown);
			else readSlidesFromYDoc(asDoc(second));
			publish(second, shown);
			const file = await saved(handler, readSlidesFromYDoc(asDoc(second)));
			expect(file.slide).not.toContain('ppaction://macro');
			expect(file.codes).toContain(CODE);
		},
	);

	it('stays theirs when they leave and rejoin without a reload', async () => {
		const { handler, slides } = await open();
		const first = new Y.Doc();
		publish(first, [withShape(slides[0]!, shape({ actionClick: PROGRAM }))]);
		const shown = readSlidesFromYDoc(asDoc(first));
		const again = new Y.Doc();
		continueRoomValues(asDoc(again), shown);
		Y.applyUpdate(again, Y.encodeStateAsUpdate(first));
		const file = await saved(handler, readSlidesFromYDoc(asDoc(again)));
		expect(file.slide).toContain('ppaction://program');
		expect(file.codes).not.toContain(CODE);
	});

	it('is forgotten when another file is opened in the room', async () => {
		const mine = await open();
		const doc = new Y.Doc();
		publish(doc, [withShape(mine.slides[0]!, shape({ actionClick: PROGRAM }))]);
		const other = await open();
		publish(doc, other.slides);
		const shown = addedByOther(doc, shape({ actionClick: PROGRAM }));
		const file = await saved(other.handler, shown);
		expect(file.slide).not.toContain('ppaction://program');
		expect(file.codes).toContain(CODE);
	});
});

describe('layout shapes in a shared session', () => {
	const LOGO =
		'<p:sp><p:nvSpPr><p:cNvPr id="900" name="Logo"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr>' +
		'<a:xfrm><a:off x="0" y="0"/><a:ext cx="952500" cy="952500"/></a:xfrm>' +
		'<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr><p:txBody><a:bodyPr/>' +
		'<a:p><a:r><a:t>Ours</a:t></a:r></a:p></p:txBody></p:sp>';

	async function withLogo(copies = 1) {
		const { handler, data, createSlide } = await PresentationBuilder.create();
		data.slides.push(createSlide('Blank').build());
		const zip = await JSZip.loadAsync(await handler.save(data.slides));
		for (const path of Object.keys(zip.files)) {
			if (!/^ppt\/slideLayouts\/[^/]+\.xml$/u.test(path)) continue;
			const xml = await zip.file(path)!.async('string');
			zip.file(path, xml.replace('</p:spTree>', `${LOGO.repeat(copies)}</p:spTree>`));
		}
		const opened = new PptxHandler();
		const { slides } = await opened.load(await zip.generateAsync({ type: 'arraybuffer' }));
		const slide = slides[0]!;
		const inherited = slide.elements.filter(({ id }) => /^(?:layout|master)-/u.test(id));
		const layout = async (elements: PptxElement[]) => {
			const model = { ...slide, elements, isDirty: true };
			const saved = await JSZip.loadAsync(await opened.save([shareModel(model)]));
			return saved.file(slide.layoutPath!)!.async('string');
		};
		const logo = inherited.find(({ name }) => name === 'Logo')!;
		return { inherited, logo, layout, opened };
	}
	const renamed = (element: PptxElement, id = element.id): PptxElement =>
		({
			...structuredClone(element),
			id,
			text: 'Theirs',
			textSegments: [{ text: 'Theirs', style: {} }],
		}) as unknown as PptxElement;
	/** `element` as this page reads it from a room someone else wrote it to. */
	const fromRoom = (element: PptxElement): PptxElement => {
		const doc = new Y.Doc();
		const slide = { id: 's', rId: 'rId1', slideNumber: 1, elements: [element] };
		reconcileSlidesInYDoc([slide as unknown as PptxSlide], asDoc(doc), factories);
		return readSlidesFromYDoc(asDoc(doc))[0]!.elements[0]!;
	};

	it('are not replaced or added to by what comes from the room, also edited here', async () => {
		const { inherited, logo, layout } = await withLogo();
		const theirs = fromRoom(renamed(logo));
		const added = fromRoom(renamed(logo, 'layout-new'));
		const xml = await layout([...inherited, theirs, { ...theirs, x: 9 }, added]);
		expect(xml).toContain('Ours');
		expect(xml).not.toContain('Theirs');
	});

	it('are taken from the store of this page when a shared slide is put together', async () => {
		const { inherited, logo } = await withLogo();
		const theirs = { ...fromRoom(renamed(logo)), rawXml: undefined };
		const slide = shareModel({ id: 's', elements: [theirs] } as unknown as PptxSlide);
		expect(buildSaveSlides([slide], { s: inherited })[0]!.elements).toEqual(inherited);
		expect(buildSaveSlides([slide], {})[0]!.elements).toEqual([]);
	});

	it('are changed and pasted by the person at this page, also from a shape of the room', async () => {
		const { inherited, logo, layout } = await withLogo();
		const pasted = structuredClone(fromRoom(renamed(logo, 'copied')));
		pasted.id = 'layout-pasted';
		delete pasted.shapeId;
		const xml = await layout([...inherited, pasted]);
		expect(xml).toContain('Ours');
		expect(xml).toContain('Theirs');
	});

	it('are left alone when it is not known which of two is meant', async () => {
		const { inherited, logo, layout, opened } = await withLogo(2);
		const others = inherited.filter((element) => element !== logo);
		const edited = renamed(logo);
		// The second save must not write into the one that the first took for it.
		for (let save = 0; save < 2; save++) {
			const xml = await layout([...others, edited]);
			expect(xml.match(/Ours/gu)).toHaveLength(2);
			expect(opened.getCompatibilityWarnings({ peek: true })).toContainEqual(
				expect.objectContaining({ code: 'TEMPLATE_SHAPE_AMBIGUOUS', elementId: edited.id }),
			);
		}
	});
});
