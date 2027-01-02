/** The layout of a slide stays what it is for everybody until somebody gives the slide another one. */
import JSZip from 'jszip';
import { afterEach, beforeEach, expect, it, vi } from 'vitest';

import { DECK, editMaster, layout, OWN, withObject } from '../../__tests__/helpers/shared-layouts';
import {
	cleanUp,
	connect,
	partsIn,
	person,
	quiet,
	read,
	settled,
} from '../../__tests__/helpers/shared-room';
import { layoutTexts } from '../../core/carried/layout-chain';
import { SourceFile } from '../../core/carried/source-file';
import { PptxHandler } from '../../core/PptxHandler';
import type { PptxSlide } from '../../core/types';
import { shownLayoutPath } from './collaboration-layout-names';
import { YDOC_PARTS_KEY } from './collaboration-media';

const ADDED = expect.stringMatching(/\/shared-[\da-f]{32}\.xml$/u);
type Person = Awaited<ReturnType<typeof person>>;

const pathsOf = ({ slides }: Person) => slides.map(({ layoutPath }) => layoutPath);
const inRoom = ({ doc }: Person) =>
	(doc.getArray('pptx:slides').toArray() as { get: (key: string) => unknown }[]).map((slide) =>
		slide.get('layoutPath'),
	);
const idOf = async (handler: PptxHandler, part: string | undefined) =>
	(await layoutTexts(new SourceFile(handler.copySource()!), part!))?.layout;
const resting = (time = 1000) => new Promise((resolve) => setTimeout(resolve, time));
const newSlide = (id: string, index: number): PptxSlide => ({
	id,
	rId: '',
	slideNumber: 9,
	elements: [],
	layoutPath: layout(index),
	layoutName: 'Title and Content',
});

async function savedOn(zip: JSZip) {
	const handler = new PptxHandler();
	const { slides } = await handler.load(await zip.generateAsync({ type: 'arraybuffer' }));
	handler.dispose();
	return slides.map(({ layoutPath }) => layoutPath);
}

beforeEach(quiet);
afterEach(cleanUp);

it('keeps the slides of an author whose layouts cannot be shared, and tells the others', async () => {
	const author = await person(await withObject());
	const joiner = await person(undefined);
	const friend = await person(await withObject());
	connect(author.doc, joiner.doc);
	connect(author.doc, friend.doc);
	connect(joiner.doc, friend.doc);
	author.share();
	await settled(() => expect(author.parts('l').size).toBe(4));

	// A new slide of a blank deck: its layouts have the same paths.
	joiner.edit([...joiner.slides, newSlide('new', 2)]);
	await settled(() => expect(pathsOf(author)).toStrictEqual([...OWN, layout(12)]));
	expect(inRoom(author)).toStrictEqual([...OWN, ADDED]);
	await settled(() => expect(pathsOf(friend)).toStrictEqual([...OWN, layout(12)]));
	expect(await idOf(author.handler, layout(12))).toBe(await idOf(joiner.handler, layout(2)));
	const { zip, lostLayouts } = await author.save(true);
	expect(lostLayouts).toStrictEqual([]);
	expect(await savedOn(zip)).toStrictEqual([...OWN, layout(12)]);

	// Nobody pretends that the joiner has them.
	expect(pathsOf(joiner).slice(0, 4).map(shownLayoutPath)).toStrictEqual(Array(4).fill(undefined));
	for (const isForEveryone of [false, true]) {
		const { lostLayouts } = await joiner.save(isForEveryone);
		expect(lostLayouts.map((place) => place?.slide)).toStrictEqual([1, 2, 3, 4]);
	}

	// The author is still known by that file after an edit of the master and a reload.
	const bytes = await editMaster(author, 7);
	await resting();
	const again = await person(Uint8Array.from(bytes));
	connect(author.doc, again.doc);
	await settled(() => expect(pathsOf(again)).toStrictEqual([...OWN, layout(12)]));
	expect((await again.save(true)).lostLayouts).toStrictEqual([]);
}, 60_000);

it('keeps the slides of an author with an earlier release', async () => {
	const author = await person(read(DECK), { isOld: true });
	const joiner = await person(undefined);
	connect(author.doc, joiner.doc);
	author.share();
	joiner.edit([...joiner.slides, newSlide('new', 2), { ...joiner.slides[3]!, id: 'copy' }]);
	await resting();

	expect(inRoom(author)).toStrictEqual([...OWN, ADDED, layout(3)]);
	// The slides of the author are described by nobody.
	expect([...author.parts('l').keys()]).toStrictEqual([`l:${String(inRoom(author)[4])}`]);
	// What is shown is what the joiner has there, and the save says that this can be something else.
	expect(shownLayoutPath(pathsOf(joiner)[1])).toBe(layout(2));
	const { lostLayouts } = await joiner.save();
	expect(lostLayouts.map((place) => place?.slide)).toStrictEqual([1, 2, 3, 4, 6]);
}, 40_000);

it('keeps them through copies, Undo of a deletion, and old steps of Undo', async () => {
	// Nothing fits in this room, so the layouts never arrive.
	const author = await person(read(DECK), { maxBytes: 100 });
	const joiner = await person(undefined, { maxBytes: 100 });
	connect(author.doc, joiner.doc);
	author.share();
	const oldest = joiner.slides;
	await settled(() => expect(author.parts('c').size).toBe(5));
	await resting();
	const all = joiner.slides;
	expect(pathsOf(joiner).map(shownLayoutPath)).toStrictEqual(Array(4).fill(undefined));

	joiner.edit([...all, { ...all[1]!, id: 'copy' }]);
	expect(inRoom(author)).toStrictEqual([...OWN, layout(2)]);
	joiner.edit([all[0]!, all[3]!]);
	joiner.edit(all);
	expect(inRoom(author)).toStrictEqual(OWN);
	joiner.edit([all[2]!]);
	joiner.edit([...oldest]);
	expect(inRoom(author)).toStrictEqual(OWN);
	expect((await author.save(true)).lostLayouts).toStrictEqual([]);

	// Somebody chose this one.
	joiner.edit([...oldest.slice(0, 3), { ...oldest[3]!, layoutPath: layout(3) }]);
	expect(inRoom(author)).toStrictEqual([...OWN.slice(0, 3), ADDED]);
}, 40_000);

it('goes back to the layout when Undo brings a slide from before it came', async () => {
	const author = await person(read(DECK));
	const joiner = await person(undefined);
	connect(author.doc, joiner.doc);
	author.share();
	const oldest = joiner.slides;
	const here = [12, 13, 14, 15].map(layout);
	await settled(() => expect(pathsOf(joiner)).toStrictEqual(here));

	joiner.edit(oldest.map((slide) => ({ ...slide, notes: 'before' })));

	await settled(() => expect(pathsOf(joiner)).toStrictEqual(here));
	expect(inRoom(author)).toStrictEqual(OWN);
}, 40_000);

it('knows a layout by how it was first, however often its master is edited', async () => {
	const author = await person(read(DECK));
	const friend = await person(read(DECK));
	connect(author.doc, friend.doc);
	author.share();
	await settled(() => expect(author.parts('l').size).toBe(4));
	const described = () =>
		JSON.parse(String(author.parts('l').get(`l:${layout(1)}`))) as { ids: string[][] };
	const [first] = described().ids;
	let last: string | undefined;
	for (let times = 1; times <= 10; times += 1) {
		await editMaster(author, times * 7);
		await settled(() => expect(described().ids.at(-1)?.[0]).not.toBe(last ?? first![0]));
		last = described().ids.at(-1)?.[0];
	}
	expect(described().ids).toStrictEqual([first, [last, expect.any(String)]]);
	await resting();

	for (const one of [author, friend]) expect(pathsOf(one)).toStrictEqual(OWN);
	expect(author.parts('k').size + author.parts('c').size).toBe(0);
	expect(partsIn((await friend.save()).zip, 'ppt/slideMasters/')).toHaveLength(1);
}, 60_000);

it('goes on when as many people edited it as a description has places for', async () => {
	const author = await person(read(DECK));
	author.share();
	await settled(() => expect(author.parts('l').size).toBe(4));
	const key = `l:${layout(1)}`;
	const entry = JSON.parse(String(author.parts('l').get(key))) as { ids: string[][] };
	const others = [1, 2, 3, 4, 5, 6, 7].map((digit) => [`${digit}`.repeat(32), entry.ids[0]![1]!]);
	const full = JSON.stringify({ ...entry, ids: [...entry.ids, ...others] });
	author.doc.getMap(YDOC_PARTS_KEY).set(key, full);

	await editMaster(author, 7);
	await resting(1500);

	// Nobody is pushed out, and the author goes by how it was first.
	expect(author.parts('l').get(key)).toBe(full);
	expect(pathsOf(author)).toStrictEqual(OWN);
}, 30_000);

it('tells the layouts apart of two files that start one room at the same moment', async () => {
	const author = await person(read(DECK));
	const other = await person(undefined);
	other.slides = [newSlide('other', 2)];
	author.share();
	other.share();
	const mine = await idOf(author.handler, layout(2));
	const theirs = await idOf(other.handler, layout(2));
	connect(author.doc, other.doc);

	const isRight = async () => {
		for (const who of [author, other])
			for (const [id, wanted] of [
				['other', theirs],
				['ppt/slides/slide2.xml', mine],
			]) {
				const path = who.slides.find((slide) => slide.id === id)?.layoutPath;
				expect(shownLayoutPath(path)).toBe(path);
				expect(await idOf(who.handler, path)).toBe(wanted);
			}
	};
	await vi.waitFor(isRight, { timeout: 15_000, interval: 100 });
	await resting();
	await isRight();
}, 40_000);

it('tells the layouts apart that two people add at the same moment', async () => {
	const author = await person(read(DECK));
	const one = await person(undefined);
	const other = await person(await withObject());
	connect(author.doc, one.doc);
	connect(author.doc, other.doc);
	connect(one.doc, other.doc);
	author.share();
	await settled(() => expect(pathsOf(other).every((path) => path?.startsWith('ppt/'))).toBe(true));

	one.edit([...one.slides, newSlide('one', 3)]);
	other.edit([...other.slides, newSlide('other', 3)]);

	expect(inRoom(author)).toStrictEqual([...OWN, ADDED, ADDED]);
	expect(new Set(inRoom(author)).size).toBe(6);
}, 30_000);

it('keeps the names of layouts when Undo runs right after somebody rejoins', async () => {
	const author = await person(read(DECK));
	const first = await person(undefined);
	connect(author.doc, first.doc);
	author.share();
	await settled(() => expect(pathsOf(first)).toStrictEqual([12, 13, 14, 15].map(layout)));
	const before = first.slides;
	first.leave();

	const again = await person(undefined, { before: first });
	connect(author.doc, again.doc);
	// Before the page has looked at the room.
	again.edit([...before]);

	expect(inRoom(author)).toStrictEqual(OWN);
	await settled(() => expect(pathsOf(again)).toStrictEqual(pathsOf(first)));
	again.edit(again.slides.map((slide) => ({ ...slide, notes: 'later' })));
	expect(inRoom(author)).toStrictEqual(OWN);
	expect(author.parts('l').size).toBe(4);
}, 30_000);

it('keeps them for a page that has not looked at its own file yet', async () => {
	const author = await person(read(DECK));
	author.share();
	await settled(() => expect(author.parts('l').size).toBe(4));
	const late = await person(read(DECK));
	connect(author.doc, late.doc);
	const [one, two, three, four] = late.slides as [PptxSlide, PptxSlide, PptxSlide, PptxSlide];
	late.edit([one, two, three, { ...four, layoutPath: layout(7) }]);

	expect(inRoom(author)).toStrictEqual(OWN);
	// What is shown is what the room has.
	await settled(() => expect(pathsOf(late)).toStrictEqual(OWN));
}, 30_000);

it('forgets layouts no slide is on any more, and has them again after Undo', async () => {
	const author = await person(read(DECK));
	const friend = await person(read(DECK));
	connect(author.doc, friend.doc);
	author.share();
	await settled(() => expect(pathsOf(friend)).toStrictEqual(OWN));
	friend.edit([...friend.slides, newSlide('new', 7)]);
	const name = String(inRoom(author)[4]);
	expect(name).toStrictEqual(ADDED);
	await settled(() => expect(pathsOf(author)[4]).toBe(layout(7)));
	const before = author.slides;
	const text = author.parts('l').get(`l:${name}`);
	author.edit(before.slice(0, 4));
	// Forty more since.
	const map = author.doc.getMap(YDOC_PARTS_KEY);
	for (let index = 10; index < 50; index += 1)
		map.set(`l:ppt/slideLayouts/shared-${String(index).repeat(16)}.xml`, text);
	author.edit(author.slides.map((slide) => ({ ...slide, notes: 'edited' })));
	await settled(() => expect(author.parts('l').size).toBe(4 + 32));
	expect(author.parts('l').has(`l:${name}`)).toBe(false);
	// Whoever described it has left by then.
	friend.leave();

	author.edit([...before]);

	expect(inRoom(author)[4]).toBe(name);
	await settled(() => expect(author.parts('l').get(`l:${name}`)).toBe(text));
	expect(pathsOf(author)[4]).toBe(layout(7));
}, 40_000);
