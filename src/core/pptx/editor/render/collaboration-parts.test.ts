/** Somebody who lacks the file of a shared deck saves its charts, diagrams and objects complete. */
import { readFileSync } from 'node:fs';
import path from 'node:path';

import JSZip from 'jszip';
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import * as Y from 'yjs';

import {
	parseRelationships,
	relationshipSource,
	resolvePartPath,
} from '../../../opc/relationships';
import { asDoc, factories, pixel } from '../../__tests__/helpers/package-collaboration';
import { PptxHandler } from '../../core/PptxHandler';
import type { ChartPptxElement, PptxElement, PptxSlide } from '../../core/types';
import { replaceOleFile } from '../../core/utils/ole-edit-api';
import { configureCollaborationMedia } from './collaboration-media';
import { YDOC_PARTS_KEY } from './collaboration-media';
import { attachRoomParts } from './collaboration-parts';
import { REMOTE_MEDIA_WITHHELD, REMOTE_PART_MISSING } from './collaboration-remote-values';
import { packPart, unpackPart } from './collaboration-parts-store';
import { reconcileSlidesInYDoc } from './collaboration-reconcile';
import { observeYDocSlides, readSlidesFromYDoc, writeSlidesToYDoc } from './collaboration-sync';

/** One chart with its workbook, and four diagrams. */
const DIAGRAMS = 'smartart-chart-table-mix.pptx';
const LEFT_OUT = 'SAVE_SHARED_PART_LEFT_OUT';
const NETWORK = 'network';

const read = (name: string): Uint8Array<ArrayBuffer> =>
	Uint8Array.from(readFileSync(path.resolve(__dirname, '../../__tests__/fixtures/corpus', name)));

const cleanups: (() => void)[] = [];
beforeEach(() => {
	vi.spyOn(console, 'warn').mockReturnValue();
	vi.spyOn(console, 'info').mockReturnValue();
});
afterEach(() => {
	for (const cleanup of cleanups.splice(0).reverse()) cleanup();
	vi.restoreAllMocks();
});

interface Options {
	maxBytes?: number;
	mayWrite?: boolean;
	/** Whether their file is open by now. */
	isOpen?: () => boolean;
	/** A client of a release that knows nothing of parts. */
	isOld?: boolean;
}

/** Somebody with `file` open, or with a new presentation. */
async function person(file: Uint8Array<ArrayBuffer> | undefined, options: Options = {}) {
	const { maxBytes, mayWrite = true, isOpen = () => true, isOld } = options;
	const opened = file
		? new PptxHandler()
		: (await PptxHandler.create({ initialSlideCount: 1 })).handler;
	const loaded = file ? (await opened.load(file.slice().buffer)).slides : [];
	const doc = new Y.Doc();
	const room = asDoc(doc);
	if (maxBytes !== undefined) configureCollaborationMedia(room, { maxBytes });
	const leave = isOld
		? () => {}
		: attachRoomParts(room, {
				source: () => (isOpen() ? opened.copySource() : undefined),
				mayWrite,
			});
	const sent: Uint8Array[] = [];
	doc.on('update', (update: Uint8Array, origin: unknown) => {
		if (origin !== NETWORK) sent.push(update);
	});
	const me = {
		doc,
		leave,
		sent,
		slides: loaded,
		share: () => writeSlidesToYDoc(me.slides, room, factories, 'local'),
		edit(slides: PptxSlide[]) {
			me.slides = slides;
			reconcileSlidesInYDoc(slides, room, factories, 'local');
		},
		/** As every binding saves in a room; `replacesSharedFile` is the write-back of its owner. */
		async save(replacesSharedFile = false) {
			const options = { sharedSession: true, replacesSharedFile };
			const zip = await JSZip.loadAsync(await opened.save(me.slides, options));
			const lost = opened.getCompatibilityWarnings().filter(({ code }) => code === LEFT_OUT);
			return { zip, lost: lost.map(({ place }) => place) };
		},
		parts: (kind: 'm' | 'w' | 'b') =>
			new Map([...doc.getMap(YDOC_PARTS_KEY)].filter(([key]) => key.startsWith(`${kind}:`))),
		missing: () =>
			me.slides
				.flatMap(({ warnings }) => warnings ?? [])
				.filter(({ code }) => code === REMOTE_PART_MISSING)
				.map(({ place }) => place),
	};
	const stop = observeYDocSlides(room, (_events, transaction) => {
		if (transaction?.origin !== 'local') me.slides = readSlidesFromYDoc(room);
	});
	cleanups.push(() => {
		leave();
		stop();
		doc.destroy();
		opened.dispose();
	});
	return me;
}

/** Both have the same room from now on. */
function connect(one: Y.Doc, other: Y.Doc): void {
	for (const [from, to] of [
		[one, other],
		[other, one],
	] as const) {
		Y.applyUpdate(to, Y.encodeStateAsUpdate(from), NETWORK);
		from.on('update', (update: Uint8Array, origin: unknown) => {
			if (origin !== NETWORK) Y.applyUpdate(to, update, NETWORK);
		});
	}
}

const settled = (check: () => void) => vi.waitFor(check, { timeout: 15_000, interval: 50 });

/** Every relationship that leads to no part. */
async function dangling(zip: JSZip): Promise<string[]> {
	const lost: string[] = [];
	for (const name of Object.keys(zip.files).filter((part) => part.endsWith('.rels'))) {
		const source = relationshipSource(name)!;
		const relationships = parseRelationships(await zip.file(name)!.async('string'));
		for (const { id, mode, target } of relationships.values())
			if (mode !== 'External' && !zip.file(resolvePartPath(source, target)))
				lost.push(`${name} ${id}`);
	}
	return lost;
}
const partsIn = (zip: JSZip, folder: string): string[] =>
	Object.keys(zip.files).filter(
		(name) => name.startsWith(folder) && !name.includes('_rels') && !name.endsWith('/'),
	);

/** The slides with the chart of the deck changed by `change`. */
const withChart = (
	slides: readonly PptxSlide[],
	change: (chart: ChartPptxElement) => ChartPptxElement,
): PptxSlide[] =>
	slides.map((slide) => ({
		...slide,
		elements: slide.elements.map((element) =>
			element.type === 'chart' ? change(element) : element,
		),
	}));

describe('a joiner without the file', () => {
	it('gets what its deck lacks and saves every object complete', async () => {
		const author = await person(read(DIAGRAMS));
		const joiner = await person(undefined);
		connect(author.doc, joiner.doc);
		author.share();
		await settled(() => expect(joiner.parts('b').size).toBe(15));
		await settled(() => expect(joiner.parts('w').size).toBe(0));

		const { zip, lost } = await joiner.save();

		expect(lost).toStrictEqual([]);
		expect(await dangling(zip)).toStrictEqual([]);
		expect(partsIn(zip, 'ppt/charts/')).toHaveLength(3);
		expect(partsIn(zip, 'ppt/diagrams/')).toHaveLength(20);
		const [book] = partsIn(zip, 'ppt/embeddings/');
		const original = await JSZip.loadAsync(read(DIAGRAMS));
		const [sharedBook] = partsIn(original, 'ppt/embeddings/');
		expect(await zip.file(book!)!.async('uint8array')).toStrictEqual(
			await original.file(sharedBook!)!.async('uint8array'),
		);
		expect(joiner.missing()).toStrictEqual([]);
	}, 30_000);

	it('saves what somebody changed in a chart since', async () => {
		const author = await person(read(DIAGRAMS));
		const joiner = await person(undefined);
		connect(author.doc, joiner.doc);
		author.share();
		await settled(() => expect(joiner.parts('b').size).toBe(15));
		const slides = withChart(author.slides, (chart) => {
			const [first, ...others] = chart.chartData!.series;
			const series = [{ ...first!, values: [777, ...first!.values.slice(1)] }, ...others];
			return { ...chart, chartData: { ...chart.chartData!, series } };
		});
		author.edit(slides);

		const { zip, lost } = await joiner.save();

		expect(lost).toStrictEqual([]);
		const [chart] = partsIn(zip, 'ppt/charts/').filter((name) => /chart\d+\.xml$/u.test(name));
		expect(await zip.file(chart!)!.async('string')).toContain('<c:v>777</c:v>');
	}, 30_000);

	it('gets the parts also when its own file opens after the room', async () => {
		let isOpen = false;
		const author = await person(read(DIAGRAMS));
		const joiner = await person(undefined, { isOpen: () => isOpen });
		connect(author.doc, joiner.doc);
		author.share();
		await settled(() => expect(joiner.parts('m').size).toBe(5));
		expect(joiner.parts('w').size + joiner.parts('b').size).toBe(0);
		isOpen = true;

		const { zip, lost } = await joiner.save();

		expect(lost).toStrictEqual([]);
		expect(partsIn(zip, 'ppt/embeddings/')).toHaveLength(1);
	}, 30_000);

	it('is told once what did not reach it, and by the save again', async () => {
		const author = await person(read(DIAGRAMS), { maxBytes: 100 });
		const joiner = await person(undefined, { maxBytes: 100 });
		connect(author.doc, joiner.doc);
		author.share();
		await settled(() => expect(joiner.missing()).toHaveLength(5));

		expect(joiner.missing()[4]).toStrictEqual({ slide: 6, name: 'Chart 1', tooLarge: true });
		const { zip, lost } = await joiner.save();
		expect(lost.map((place) => place?.slide)).toStrictEqual([2, 3, 4, 5, 6]);
		expect(lost[4]).toStrictEqual({ slide: 6, name: 'Chart 1', tooLarge: true });
		expect(await dangling(zip)).toStrictEqual([]);
		expect(partsIn(zip, 'ppt/charts/').length).toBeGreaterThan(0);
		// Its file would replace the one of everybody.
		await expect(joiner.save(true)).rejects.toThrow("'Diagram 1' needs a part of the original");
	}, 30_000);

	it('is told the names of files that are too large, and saves the slides without them', async () => {
		const author = await person(read('ole-embedded-media.pptx'), { maxBytes: 100 });
		const joiner = await person(undefined, { maxBytes: 100 });
		connect(author.doc, joiner.doc);
		author.share();
		await settled(() => expect(joiner.missing()).toHaveLength(4));

		const pictures = joiner.slides
			.flatMap(({ warnings }) => warnings ?? [])
			.filter(({ code }) => code === REMOTE_MEDIA_WITHHELD);
		expect(pictures.map(({ place }) => place)).toStrictEqual([
			{ slide: 3, name: 'Object 1', tooLarge: true },
		]);
		const { zip, lost } = await joiner.save();
		expect(lost).toStrictEqual(joiner.missing());
		expect(lost[3]).toStrictEqual({ slide: 5, name: 'sample-audio', tooLarge: true });
		expect(await dangling(zip)).toStrictEqual([]);
	}, 30_000);

	it('gives a chart it copied to another slide parts of its own', async () => {
		const author = await person(read(DIAGRAMS));
		const joiner = await person(undefined);
		connect(author.doc, joiner.doc);
		author.share();
		await settled(() => expect(joiner.parts('b').size).toBe(15));
		const chart = joiner.slides
			.flatMap(({ elements }) => elements)
			.find(({ type }) => type === 'chart')!;
		const [first, ...others] = joiner.slides;
		const elements = [...first!.elements, { ...chart, id: 'copy' }];
		joiner.edit([{ ...first!, elements }, ...others]);

		for (const { zip, lost } of [await joiner.save(), await author.save()]) {
			expect(lost).toStrictEqual([]);
			expect(await dangling(zip)).toStrictEqual([]);
			expect(partsIn(zip, 'ppt/embeddings/')).toHaveLength(2);
		}
	}, 30_000);
});

/** The deck with a text box and a picture on the notes page of its first slide. */
async function notesPageDeck(): Promise<Uint8Array<ArrayBuffer>> {
	const zip = await JSZip.loadAsync(read(DIAGRAMS));
	const types = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
	const place = '<a:xfrm><a:off x="95250" y="95250"/><a:ext cx="952500" cy="952500"/></a:xfrm>';
	const shape = `<p:spPr>${place}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>`;
	zip.file('ppt/media/note.png', pixel.slice(pixel.indexOf(',') + 1), { base64: true });
	zip.file(
		'ppt/notesSlides/notesSlide1.xml',
		`<p:notes xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="${types}" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"><p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/><p:sp><p:nvSpPr><p:cNvPr id="8" name="Note box"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>${shape}<p:txBody><a:bodyPr/><a:p><a:r><a:t>Remember</a:t></a:r></a:p></p:txBody></p:sp><p:pic><p:nvPicPr><p:cNvPr id="5" name="Note picture"/><p:cNvPicPr/><p:nvPr/></p:nvPicPr><p:blipFill><a:blip r:embed="rId3"/></p:blipFill>${shape}</p:pic></p:spTree></p:cSld></p:notes>`,
	);
	const relationships = (...entries: string[]) =>
		entries.map((entry) => `<Relationship ${entry}/>`).join('') + '</Relationships>';
	zip.file(
		'ppt/notesSlides/_rels/notesSlide1.xml.rels',
		`<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${relationships(
			`Id="rId2" Type="${types}/slide" Target="../slides/slide1.xml"`,
			`Id="rId3" Type="${types}/image" Target="../media/note.png"`,
		)}`,
	);
	const change = async (name: string, from: string, to: string): Promise<void> => {
		zip.file(name, (await zip.file(name)!.async('string')).replace(from, to));
	};
	await change(
		'ppt/slides/_rels/slide1.xml.rels',
		'</Relationships>',
		relationships(`Id="rId90" Type="${types}/notesSlide" Target="../notesSlides/notesSlide1.xml"`),
	);
	await change(
		'[Content_Types].xml',
		'</Types>',
		'<Override PartName="/ppt/media/note.png" ContentType="image/png"/><Override PartName="/ppt/notesSlides/notesSlide1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.notesSlide+xml"/></Types>',
	);
	return zip.generateAsync({ type: 'uint8array' }) as Promise<Uint8Array<ArrayBuffer>>;
}

it.each([
	['no file', undefined],
	['an older file without the notes page', DIAGRAMS],
])(
	'saves the objects of a notes page for a joiner with %s',
	async (_what, file) => {
		const author = await person(await notesPageDeck());
		const joiner = await person(file && read(file));
		connect(author.doc, joiner.doc);
		author.share();
		await settled(() => expect(joiner.parts('b').size).toBe(file ? 1 : 16));

		const { zip, lost } = await joiner.save();

		expect(lost).toStrictEqual([]);
		expect(await dangling(zip)).toStrictEqual([]);
		const [page] = partsIn(zip, 'ppt/notesSlides/');
		const xml = await zip.file(page!)!.async('string');
		expect(xml).toContain('Remember');
		const rels = parseRelationships(
			await zip
				.file(page!.replace('notesSlides/', 'notesSlides/_rels/') + '.rels')!
				.async('string'),
		);
		const picture = rels.get(/<a:blip r:embed="(rId\d+)"/u.exec(xml)![1]!)!;
		expect(picture.type).toMatch(/\/image$/u);
		const bytes = await zip.file(resolvePartPath(page!, picture.target))!.async('base64');
		expect(pixel).toContain(bytes);
	},
	30_000,
);

describe('the write-back of the owner', () => {
	it('goes on when somebody inserts a picture that is too large to share', async () => {
		const owner = await person(read(DIAGRAMS), { maxBytes: 2000 });
		const guest = await person(read(DIAGRAMS), { maxBytes: 2000 });
		connect(owner.doc, guest.doc);
		owner.share();
		const [first, ...others] = guest.slides;
		const large = `data:image/png;base64,${pixel.slice(pixel.indexOf(',') + 1).replace(/=+$/u, '')}${'A'.repeat(80_001)}`;
		const picture = { type: 'image', id: 'large', name: 'Large', imageData: large };
		const box = { x: 0, y: 0, width: 10, height: 10 };
		const elements = [...first!.elements, { ...box, ...picture } as PptxElement];
		guest.edit([{ ...first!, elements }, ...others]);
		await settled(() => expect(owner.slides[0]?.elements).toHaveLength(elements.length));

		const { zip, lost } = await owner.save(true);

		expect(lost).toStrictEqual([{ slide: 1, name: 'Large', tooLarge: true }]);
		expect(await dangling(zip)).toStrictEqual([]);
	}, 30_000);

	it('goes on after an object was replaced and the saved file opened again', async () => {
		const author = await person(read('../e2e/ole-editable.pptx'));
		author.share();
		await settled(() => expect(author.parts('m').size).toBe(1));
		const [slide] = author.slides;
		const text = new TextEncoder().encode('another file');
		const elements = await Promise.all(
			slide!.elements.map((element) =>
				element.type === 'ole' && element.oleTarget?.endsWith('.bin')
					? replaceOleFile(element, text, 'other.txt')
					: element,
			),
		);
		author.edit([{ ...slide!, elements }]);
		const saved = await author.save(true);
		author.leave();

		const owner = await person(await saved.zip.generateAsync({ type: 'uint8array' }));
		connect(author.doc, owner.doc);
		const { zip, lost } = await owner.save(true);

		expect(lost).toStrictEqual([]);
		expect(await dangling(zip)).toStrictEqual([]);
		expect(owner.missing()).toStrictEqual([]);
	}, 45_000);
});

describe('an embedded file that is edited, brought back and deleted', () => {
	it('leaves no earlier version in the file of somebody without the original', async () => {
		const author = await person(read('../e2e/ole-editable.pptx'));
		const joiner = await person(undefined);
		connect(author.doc, joiner.doc);
		author.share();
		await settled(() => expect(joiner.slides[0]?.elements).toHaveLength(6));
		const before = author.slides;
		const text = new TextEncoder().encode('another file');
		const change = async (edit: (element: PptxElement) => Promise<PptxElement[]>) => {
			const [slide, ...others] = before;
			const elements = (await Promise.all(slide!.elements.map(edit))).flat();
			return [{ ...slide!, elements }, ...others];
		};
		const isPackage = (element: PptxElement) =>
			element.type === 'ole' && element.oleTarget?.endsWith('.bin') === true;
		const edited = await change(async (element) =>
			isPackage(element) && element.type === 'ole'
				? [await replaceOleFile(element, text, 'other.txt')]
				: [element],
		);
		const deleted = await change(async (element) => (isPackage(element) ? [] : [element]));
		const files = async (slides: PptxSlide[]) => {
			author.edit(slides);
			const count = slides[0]!.elements.length;
			// The slide can arrive before its embedded files, especially on a busy worker.
			await settled(() => {
				expect(joiner.slides[0]?.elements).toHaveLength(count);
				expect(joiner.parts('b').size).toBeGreaterThanOrEqual(count);
				expect(joiner.missing()).toStrictEqual([]);
			});
			const { zip, lost } = await joiner.save();
			expect(lost).toStrictEqual([]);
			return zip.file(/^ppt\/embeddings\//u).length;
		};

		expect(await files(before)).toBe(6);
		expect(await files(edited)).toBe(6);
		expect(await files(before)).toBe(6);
		expect(await files(deleted)).toBe(5);
		expect(await files(edited)).toBe(6);
	}, 60_000);
});

describe('the room', () => {
	it('sends nobody a part they have, and no part for a move', async () => {
		const author = await person(read(DIAGRAMS));
		const joiner = await person(read(DIAGRAMS));
		connect(author.doc, joiner.doc);
		author.share();
		await settled(() => expect(author.parts('m').size).toBe(5));
		await new Promise((resolve) => setTimeout(resolve, 1000));
		author.sent.length = 0;
		author.edit(withChart(author.slides, (chart) => ({ ...chart, x: chart.x + 10 })));
		await new Promise((resolve) => setTimeout(resolve, 1000));

		expect(joiner.parts('b').size + joiner.parts('w').size).toBe(0);
		expect(author.sent).toHaveLength(1);
		expect((await joiner.save()).lost).toStrictEqual([]);
	}, 30_000);

	it('takes nothing from somebody who only watches', async () => {
		const author = await person(read(DIAGRAMS));
		const viewer = await person(undefined, { mayWrite: false });
		connect(author.doc, viewer.doc);
		author.share();
		await settled(() => expect(author.parts('m').size).toBe(5));
		await new Promise((resolve) => setTimeout(resolve, 1000));

		expect(viewer.sent).toStrictEqual([]);
		expect(viewer.missing()).toStrictEqual([]);
		expect((await viewer.save()).lost).toHaveLength(5);
	}, 30_000);

	it('answers later, by whoever has the file, what was asked while nobody had it', async () => {
		const author = await person(read(DIAGRAMS));
		author.share();
		await settled(() => expect(author.parts('m').size).toBe(5));
		author.leave();
		const joiner = await person(undefined);
		connect(author.doc, joiner.doc);
		await settled(() => expect(joiner.parts('w').size).toBe(15));

		const friend = await person(read(DIAGRAMS));
		connect(joiner.doc, friend.doc);
		await settled(() => expect(joiner.parts('b').size).toBe(15));

		expect((await joiner.save()).lost).toStrictEqual([]);
	}, 40_000);

	it('works with a client of an earlier release on either side', async () => {
		const author = await person(read(DIAGRAMS), { isOld: true });
		const joiner = await person(undefined);
		connect(author.doc, joiner.doc);
		author.share();
		joiner.slides = readSlidesFromYDoc(asDoc(joiner.doc));

		// Nobody describes its slides: the objects are saved from what they show.
		const { zip, lost } = await joiner.save();
		expect(lost).toHaveLength(5);
		expect(await dangling(zip)).toStrictEqual([]);
		joiner.edit(withChart(joiner.slides, (chart) => ({ ...chart, x: chart.x + 10 })));
		const saved = await author.save();
		expect(saved.lost).toStrictEqual([]);
		expect(partsIn(saved.zip, 'ppt/diagrams/')).toHaveLength(20);
	}, 40_000);
});

describe('parts another client wrote', () => {
	/** What a joiner saves of a room in which `change` was done to the parts. */
	async function saved(change: (parts: Y.Map<unknown>) => void) {
		const author = await person(read(DIAGRAMS));
		const first = await person(undefined);
		connect(author.doc, first.doc);
		author.share();
		await settled(() => expect(first.parts('b').size).toBe(15));
		author.leave();
		first.leave();
		change(author.doc.getMap(YDOC_PARTS_KEY));
		const joiner = await person(undefined);
		connect(author.doc, joiner.doc);
		joiner.slides = readSlidesFromYDoc(asDoc(joiner.doc));
		return joiner.save();
	}
	/** Each part as the lines of its text. */
	const rewriteParts =
		(change: (line: Record<string, unknown>) => void) => (map: Y.Map<unknown>) => {
			for (const [key, value] of [...map]) {
				if (!key.startsWith('b:')) continue;
				const lines = unpackPart(value as Uint8Array)!.split('\n');
				const next = lines.map((line) => {
					if (!line) return line;
					const entry = JSON.parse(line) as Record<string, unknown>;
					change(entry);
					return JSON.stringify(entry);
				});
				map.set(key, packPart(next.join('\n')));
			}
		};

	it('have no say in where they are put', async () => {
		const { zip, lost } = await saved((map) => {
			for (const [key, value] of [...map])
				if (key.startsWith('m:'))
					map.set(key, String(value).replaceAll('ppt/embeddings/', '../../outside/'));
		});
		expect(lost).toStrictEqual([]);
		expect(Object.keys(zip.files).filter((name) => /outside|\.\./u.test(name))).toStrictEqual([]);
	}, 30_000);

	it('bring no address outside the web and no file with macros', async () => {
		const links = await saved(
			rewriteParts((entry) => {
				const [root] = (entry.relations as { part: string }[] | undefined) ?? [];
				if (!entry.links || !root) return;
				const type =
					'http://schemas.openxmlformats.org/officeDocument/2006/relationships/oleObject';
				entry.links = [{ from: root.part, id: 'rId77', type, target: 'file:///C:/other.xlsx' }];
			}),
		);
		const rels = Object.keys(links.zip.files).filter((name) => name.endsWith('.rels'));
		for (const name of rels)
			expect(await links.zip.file(name)!.async('string')).not.toContain('other.xlsx');
		expect(links.lost).toHaveLength(5);

		const macros = await saved(
			rewriteParts((entry) => {
				if (String(entry.type).endsWith('/package')) entry.data = btoa('PK xl/vbaProject.bin');
			}),
		);
		expect(partsIn(macros.zip, 'ppt/embeddings/')).toStrictEqual([]);
		expect(macros.lost).toStrictEqual([{ slide: 6, name: 'Chart 1' }]);
	}, 60_000);

	it('are not taken when they are not what was asked for, and asked for again', async () => {
		const author = await person(read(DIAGRAMS));
		const joiner = await person(undefined);
		connect(author.doc, joiner.doc);
		author.share();
		await settled(() => expect(joiner.parts('b').size).toBe(15));
		// They have read all of them by then, and not only received them.
		expect((await joiner.save()).lost).toStrictEqual([]);
		author.leave();
		const parts = joiner.doc.getMap(YDOC_PARTS_KEY);
		const chart = JSON.parse([...joiner.parts('m').values()].at(-1) as string) as { p: string[][] };
		const key = `b:${chart.p.find(([, , , names]) => String(names).includes('/chart'))![2]}`;
		const text = unpackPart(parts.get(key) as Uint8Array)!;
		parts.set(key, packPart(text.replace(/"data":"[^"]+"/u, '"data":"PGE+PC9hPg=="')));
		const late = await person(undefined);
		connect(joiner.doc, late.doc);
		late.slides = readSlidesFromYDoc(asDoc(late.doc));

		expect((await late.save()).lost).toStrictEqual([{ slide: 6, name: 'Chart 1' }]);
		// The first joiner has the right one.
		await settled(() => expect(unpackPart(parts.get(key) as Uint8Array)).toBe(text));
		expect((await late.save()).lost).toStrictEqual([]);
	}, 45_000);

	it('are given out a few times only, however often somebody asks', async () => {
		const author = await person(read(DIAGRAMS));
		const joiner = await person(undefined);
		connect(author.doc, joiner.doc);
		author.share();
		await settled(() => expect(joiner.parts('b').size).toBe(15));
		joiner.leave();
		const parts = joiner.doc.getMap(YDOC_PARTS_KEY);
		const [key] = joiner.parts('b').keys();
		const wanted = `w:${key!.slice(2)}`;
		for (let times = 1; times < 5; times += 1) {
			parts.delete(key!);
			parts.set(wanted, 1);
			await settled(() => expect(parts.has(key!)).toBe(true));
		}
		parts.delete(key!);
		parts.set(wanted, 1);
		await new Promise((resolve) => setTimeout(resolve, 1000));
		expect(parts.has(key!)).toBe(false);
	}, 45_000);

	it('do no harm when they are damaged', async () => {
		const { zip, lost } = await saved((map) => {
			for (const key of [...map.keys()])
				map.set(key, key.startsWith('b:') ? new Uint8Array(9) : '{');
		});
		expect(lost).toHaveLength(5);
		expect(await dangling(zip)).toStrictEqual([]);
	}, 30_000);
});
