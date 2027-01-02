/** When an owner may write a deck back for everybody although the layout of a slide is unclear. */
import JSZip from 'jszip';
import { afterEach, beforeEach, expect, it } from 'vitest';

import { DECK, editMaster, layout, OWN, withObject } from '../../__tests__/helpers/shared-layouts';
import {
	cleanUp,
	connect,
	person,
	quiet,
	read,
	settled,
} from '../../__tests__/helpers/shared-room';
import { PptxHandler } from '../../core/PptxHandler';
import { YDOC_PARTS_KEY } from './collaboration-media';

const NOBODY = 'f'.repeat(32);
const SLIDE_1 = [{ slide: 1, isLayout: true }];

/** Start a room with `bytes` and leave it. */
async function startedBy(bytes: Uint8Array<ArrayBuffer>) {
	const author = await person(bytes);
	author.share();
	await settled(() => expect(author.parts('l').size).toBe(4));
	author.leave();
	return author;
}

async function layoutsIn(bytes: ArrayBuffer) {
	const handler = new PptxHandler();
	const { slides } = await handler.load(bytes);
	handler.dispose();
	return slides.map(({ layoutPath }) => layoutPath);
}

beforeEach(quiet);
afterEach(cleanUp);

type Entry = { set: (key: string, value: unknown) => void };
const described = (more: object) => JSON.stringify({ v: 1, ids: [[NOBODY, NOBODY]], ...more });

it.each<[string, unknown, string?]>([
	['tells of another layout', described({})],
	['has another name', described({ n: 'zzz' })],
	['has another age', described({ n: 'zzz', d: 'x' })],
	['cannot be read', 5],
	['is for a name no file can have', described({}), '__proto__'],
	['is for a path that leads elsewhere', described({}), 'ppt/slideLayouts/../../x.xml'],
])(
	'goes on for an owner with the file when a description %s',
	async (_name, text, path = layout(1)) => {
		const author = await startedBy(read(DECK));
		author.doc.getMap(YDOC_PARTS_KEY).set(`l:${path}`, text);
		const [first] = author.doc.getArray('pptx:slides').toArray() as Entry[];
		if (path !== layout(1)) first!.set('layoutPath', path);
		const owner = await person(read(DECK));
		connect(author.doc, owner.doc);

		const { zip, lostLayouts } = await owner.save(true);

		expect(lostLayouts).toStrictEqual(SLIDE_1);
		expect(await layoutsIn(await zip.generateAsync({ type: 'arraybuffer' }))).toStrictEqual(OWN);
	},
	30_000,
);

it('goes on for an owner who edited a master that cannot be shared', async () => {
	const file = await withObject();
	const author = await startedBy(file);
	const edited = Uint8Array.from(await editMaster(await person(file), 7));
	const owner = await person(edited);
	connect(author.doc, owner.doc);

	const { zip, lostLayouts } = await owner.save(true);

	expect(lostLayouts.map((place) => place?.slide)).toStrictEqual([1, 2, 3, 4]);
	expect(await layoutsIn(await zip.generateAsync({ type: 'arraybuffer' }))).toStrictEqual(OWN);
}, 30_000);

it.each([
	['says when it was made', true],
	['does not', false],
])(
	'tells an owner with another file, whose first one %s, that it goes on the layout there',
	async (_name, isDated) => {
		// Two new presentations: every layout has the same path and name.
		const { handler, data } = await PptxHandler.create({
			initialSlideCount: 1,
			theme: { colors: { accent1: '#123456' } },
			now: new Date('2001-02-03T04:05:06Z'),
		});
		const zip = await JSZip.loadAsync(await handler.save(data.slides));
		if (!isDated) zip.remove('docProps/core.xml');
		const author = await person(await zip.generateAsync({ type: 'uint8array' }), { maxBytes: 100 });
		handler.dispose();
		const owner = await person(undefined, { maxBytes: 100 });
		connect(author.doc, owner.doc);
		author.share();
		await settled(() => expect(author.parts('c').size).toBe(2));

		expect((await owner.save(true)).lostLayouts).toStrictEqual([{ ...SLIDE_1[0], tooLarge: true }]);
	},
	30_000,
);

it('is refused for a layout this file has no part for, until the slide gets another one', async () => {
	const author = await startedBy(read(DECK));
	const madeUp = 'ppt/slideLayouts/other.xml';
	author.doc.getMap(YDOC_PARTS_KEY).set(`l:${madeUp}`, described({}));
	const [first] = author.doc.getArray('pptx:slides').toArray() as Entry[];
	first!.set('layoutPath', madeUp);
	const owner = await person(read(DECK));
	connect(author.doc, owner.doc);
	await expect(owner.save(true)).rejects.toThrow('give the slide another layout');

	const [slide, ...others] = owner.slides;
	owner.edit([{ ...slide!, layoutPath: layout(1), layoutName: 'Title Slide' }, ...others]);

	expect((await owner.save(true)).lostLayouts).toStrictEqual([]);
}, 40_000);
