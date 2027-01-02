/** Somebody who lacks the file of a shared deck sees and saves its slides on their own layouts. */
import JSZip from 'jszip';
import { afterEach, beforeEach, describe, expect, it } from 'vitest';

import { pixel } from '../../__tests__/helpers/package-collaboration';
import {
	cleanUp,
	connect,
	dangling,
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
import { YDOC_PARTS_KEY } from './collaboration-media';
import { packPart } from './collaboration-parts-store';

/** Four slides on the layouts 1, 2, 4 and 3 of one master. */
const DECK = 'master-layout-inheritance-fills.pptx';
const layout = (name: number | string): string =>
	`ppt/slideLayouts/${typeof name === 'number' ? `slideLayout${name}` : name}.xml`;
type Person = Awaited<ReturnType<typeof person>>;

const pathsOf = ({ slides }: Person): (string | undefined)[] =>
	slides.map(({ layoutPath }) => layoutPath);
const idOf = async (handler: PptxHandler, part: string | undefined) =>
	(await layoutTexts(new SourceFile(handler.copySource()!), part!))?.layout;
const idsOf = (one: Person) => Promise.all(pathsOf(one).map((part) => idOf(one.handler, part)));

/** What the layouts of the slides in `zip` say, and how many masters and layouts it has. */
async function opened(zip: JSZip) {
	const handler = new PptxHandler();
	const { slides, slideMasters } = await handler.load(
		await zip.generateAsync({ type: 'arraybuffer' }),
	);
	const ids = await Promise.all(slides.map(({ layoutPath }) => idOf(handler, layoutPath)));
	handler.dispose();
	return { ids, listed: slideMasters?.map(({ layouts }) => layouts?.length) };
}

/** The deck before somebody changed its layout 2. */
async function olderCopy(): Promise<Uint8Array<ArrayBuffer>> {
	const zip = await JSZip.loadAsync(read(DECK));
	const xml = await zip.file(layout(2))!.async('string');
	zip.file(layout(2), xml.replace('<p:sldLayout ', '<p:sldLayout matchingName="old" '));
	return zip.generateAsync({ type: 'uint8array' });
}

const withLayout = (one: Person, index: number, layoutPath: string, layoutName: string) =>
	one.slides.map((slide, at): PptxSlide =>
		at === index ? { ...slide, layoutPath, layoutName } : slide,
	);
const resting = (time = 1000) => new Promise((resolve) => setTimeout(resolve, time));

beforeEach(quiet);
afterEach(cleanUp);

describe('a joiner', () => {
	it('without the file gets the layouts, and saves on them as often as it likes', async () => {
		const author = await person(read(DECK));
		const joiner = await person(undefined);
		connect(author.doc, joiner.doc);
		author.share();
		const expected = await idsOf(author);
		await settled(() => expect(pathsOf(joiner)).toStrictEqual([12, 13, 14, 15].map(layout)));
		expect(await idsOf(joiner)).toStrictEqual(expected);

		for (let times = 0; times < 3; times += 1) {
			joiner.edit(joiner.slides.map((slide) => ({ ...slide, notes: `save ${times}` })));
			const { zip, lostLayouts } = await joiner.save(times === 2);
			expect(lostLayouts).toStrictEqual([]);
			expect(await dangling(zip)).toStrictEqual([]);
			expect(partsIn(zip, 'ppt/slideMasters/')).toHaveLength(2);
			expect(await opened(zip)).toStrictEqual({ ids: expected, listed: [11, 4] });
		}
		// Everybody else keeps the paths of the file it is from.
		expect(pathsOf(author)).toStrictEqual([1, 2, 4, 3].map(layout));
		const map = author.doc.getArray('pptx:slides').toArray() as { get: (key: string) => unknown }[];
		expect(map.map((slide) => slide.get('layoutPath'))).toStrictEqual(pathsOf(author));
	}, 40_000);

	it('does not wait to see them before it saves', async () => {
		const author = await person(read(DECK));
		const joiner = await person(undefined);
		connect(author.doc, joiner.doc);
		author.share();

		const { zip, lostLayouts } = await joiner.save();

		expect(lostLayouts).toStrictEqual([]);
		expect((await opened(zip)).ids).toStrictEqual(await idsOf(author));
	}, 40_000);

	it('with an older copy gets the one layout that is another one there', async () => {
		const author = await person(read(DECK));
		const joiner = await person(await olderCopy());
		const viewer = await person(await olderCopy(), { mayWrite: false });
		connect(author.doc, joiner.doc);
		connect(author.doc, viewer.doc);
		author.share();
		const paths = [1, 12, 4, 3].map(layout);
		await settled(() => expect(pathsOf(joiner)).toStrictEqual(paths));
		// Who only watches uses what somebody else asked for.
		await settled(() => expect(pathsOf(viewer)).toStrictEqual(paths));
		expect(viewer.sent).toStrictEqual([]);
		// Only the layout: they have its master.
		expect(author.parts('c').size).toBe(1);

		const { zip } = await joiner.save();
		expect(await opened(zip)).toStrictEqual({ ids: await idsOf(author), listed: [12] });
	}, 40_000);

	it('gives a slide its own layout under a path that is another one in the room', async () => {
		const author = await person(read(DECK));
		const joiner = await person(await olderCopy());
		connect(author.doc, joiner.doc);
		author.share();
		await settled(() => expect(pathsOf(joiner)[1]).toBe(layout(12)));

		joiner.edit(withLayout(joiner, 3, layout(2), 'Title and Content'));
		await settled(() => expect(pathsOf(author)[3]).toBe(layout(12)));
		expect(await idsOf(author)).toStrictEqual(await idsOf(joiner));
		expect([...author.parts('l').keys()].at(-1)).toMatch(/shared-[\da-f]{32}\.xml$/u);

		// As Undo does.
		joiner.edit(withLayout(joiner, 3, layout(3), 'Section Header'));
		await settled(() => expect(pathsOf(author)[3]).toBe(layout(3)));
		joiner.leave();
		const { zip } = await joiner.save();
		expect((await opened(zip)).ids).toStrictEqual(await idsOf(author));
	}, 40_000);
});

describe('the room', () => {
	it('does not grow by the layouts of a file everybody has', async () => {
		const author = await person(read(DECK));
		const friend = await person(read(DECK));
		connect(author.doc, friend.doc);
		author.share();
		await settled(() => expect(author.parts('l').size).toBe(4));
		await resting();
		expect(author.parts('k').size + author.parts('c').size).toBe(0);
		expect(friend.sent).toStrictEqual([]);
		for (const text of author.parts('l').values()) expect(String(text).length).toBeLessThan(200);
	}, 30_000);

	it('works with a client of an earlier release on either side', async () => {
		const author = await person(read(DECK), { isOld: true });
		const joiner = await person(undefined);
		connect(author.doc, joiner.doc);
		author.share();
		const { zip, lostLayouts } = await joiner.save();
		// As before on the layouts of the joiner's file, but the joiner is told that these can be others.
		expect(lostLayouts).toStrictEqual([1, 2, 3, 4].map((slide) => ({ slide, isLayout: true })));
		expect(partsIn(zip, 'ppt/slideMasters/')).toHaveLength(1);

		const own = await person(read(DECK));
		const old = await person(undefined, { isOld: true });
		connect(own.doc, old.doc);
		own.share();
		await settled(() => expect(own.parts('l').size).toBe(4));
		old.edit(old.slides.map((slide) => ({ ...slide, notes: 'by an old client' })));
		expect(own.parts('l').size).toBe(4);
		expect(pathsOf(own)).toStrictEqual([1, 2, 4, 3].map(layout));
	}, 30_000);

	it('tells of an edited master, and brings nobody the same layouts twice', async () => {
		const author = await person(read(DECK));
		const friend = await person(read(DECK));
		connect(author.doc, friend.doc);
		author.share();
		await settled(() => expect(author.parts('l').size).toBe(4));
		const loaded = new PptxHandler();
		const { slideMasters } = await loaded.load(read(DECK).buffer);
		loaded.dispose();
		const [master] = slideMasters!;
		const [first, ...others] = master!.elements!;
		const elements = [{ ...first!, x: first!.x + 20 }, ...others];
		await author.handler.save(author.slides, {
			sharedSession: true,
			slideMasters: [{ ...master!, elements }],
		});
		await settled(() =>
			expect(JSON.parse(String(author.parts('l').get(`l:${layout(1)}`))).ids).toHaveLength(2),
		);
		await resting();

		expect(pathsOf(friend)).toStrictEqual(pathsOf(author));
		expect(author.parts('c').size).toBe(0);
		// Somebody without the file gets it as it is now.
		const joiner = await person(undefined);
		connect(author.doc, joiner.doc);
		await settled(() => expect(pathsOf(joiner)[0]).toBe(layout(12)));
		expect(await idsOf(joiner)).toStrictEqual(await idsOf(author));
	}, 40_000);

	it('says which slides are saved on another layout when theirs is too large', async () => {
		const author = await person(read(DECK), { maxBytes: 100 });
		const joiner = await person(undefined, { maxBytes: 100 });
		connect(author.doc, joiner.doc);
		author.share();
		await settled(() => expect(author.parts('c').size).toBe(5));

		const { zip, lostLayouts } = await joiner.save();

		expect(lostLayouts).toStrictEqual(
			[1, 2, 3, 4].map((slide) => ({ slide, isLayout: true, tooLarge: true })),
		);
		expect(partsIn(zip, 'ppt/slideMasters/')).toHaveLength(1);
		expect(await dangling(zip)).toStrictEqual([]);
	}, 30_000);
});

it('never puts a picture of a master in a room that keeps them with the host', async () => {
	const zip = await JSZip.loadAsync(read(DECK));
	const master = 'ppt/slideMasters/_rels/slideMaster1.xml.rels';
	const relationship =
		'<Relationship Id="rId90" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/back.png"/>';
	const rels = await zip.file(master)!.async('string');
	zip.file(master, rels.replace('</Relationships>', `${relationship}</Relationships>`));
	zip.file('ppt/media/back.png', pixel.split(',').at(-1)!, { base64: true });
	const author = await person(await zip.generateAsync({ type: 'uint8array' }), {
		isHostOnly: true,
	});
	const joiner = await person(undefined, { isHostOnly: true });
	connect(author.doc, joiner.doc);
	author.share();
	await settled(() => expect(author.parts('c').size).toBe(5));

	expect([...author.parts('c').values()].filter((entry) => entry === 0)).toHaveLength(1);
	expect((await joiner.save()).lostLayouts).toHaveLength(4);
}, 30_000);

it('takes nothing for a layout that is not what was described', async () => {
	const author = await person(read(DECK));
	author.share();
	await settled(() => expect(author.parts('l').size).toBe(4));
	author.leave();
	const map = author.doc.getMap(YDOC_PARTS_KEY);
	const described = JSON.parse(String(map.get(`l:${layout(1)}`))) as { ids: string[][] };
	const [[first, master]] = described.ids as [[string, string]];
	map.set(`c:${first}`, packPart('{"v":1,"relations":[],"links":[]}'));
	map.set(`c:${master}`, new Uint8Array(9));
	map.set(`l:${layout(2)}`, '{"v":1,"ids":"x"}');
	map.set(`l:${layout(4)}`, '{');
	for (let index = 0; index < 1000; index += 1)
		map.set(`l:${layout(`x${index}`)}`, JSON.stringify({ v: 1, ids: [[first, master]] }));
	const joiner = await person(undefined);
	connect(author.doc, joiner.doc);

	const { zip, lostLayouts } = await joiner.save();

	expect(lostLayouts.map((place) => place?.slide)).toStrictEqual([1, 2, 3, 4]);
	expect(partsIn(zip, 'ppt/slideMasters/')).toHaveLength(1);
	expect(joiner.parts('k').size).toBeLessThan(5);
}, 30_000);
