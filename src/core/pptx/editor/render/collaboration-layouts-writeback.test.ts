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

it('goes on for an owner with the file when a description is wrong', async () => {
	const author = await startedBy(read(DECK));
	const text = JSON.stringify({ v: 1, ids: [[NOBODY, NOBODY]] });
	author.doc.getMap(YDOC_PARTS_KEY).set(`l:${layout(1)}`, text);
	const owner = await person(read(DECK));
	connect(author.doc, owner.doc);

	const { zip, lostLayouts } = await owner.save(true);

	expect(lostLayouts).toStrictEqual(SLIDE_1);
	expect(await layoutsIn(await zip.generateAsync({ type: 'arraybuffer' }))).toStrictEqual(OWN);
}, 30_000);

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
	'is refused for an owner with another file, whose first one %s',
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

		await expect(owner.save(true)).rejects.toThrow('the layout of slide 1');
	},
	30_000,
);

it('is refused for a layout no file has, until the slide gets another one', async () => {
	const author = await startedBy(read(DECK));
	const madeUp = 'ppt/slideLayouts/other.xml';
	const text = JSON.stringify({ v: 1, ids: [[NOBODY, NOBODY]] });
	author.doc.getMap(YDOC_PARTS_KEY).set(`l:${madeUp}`, text);
	const [first] = author.doc.getArray('pptx:slides').toArray() as {
		set: (key: string, value: unknown) => void;
	}[];
	first!.set('layoutPath', madeUp);
	const owner = await person(read(DECK));
	connect(author.doc, owner.doc);
	await expect(owner.save(true)).rejects.toThrow('give the slide another layout');

	const [slide, ...others] = owner.slides;
	owner.edit([{ ...slide!, layoutPath: layout(1), layoutName: 'Title Slide' }, ...others]);

	expect((await owner.save(true)).lostLayouts).toStrictEqual([]);
}, 40_000);
