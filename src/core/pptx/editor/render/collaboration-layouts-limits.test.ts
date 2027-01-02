/** What the layouts of a room may take: of the room, of an open deck, and of a page's time. */
import { afterEach, beforeEach, expect, it } from 'vitest';

import {
	cleanUp,
	connect,
	partsIn,
	person,
	quiet,
	read,
	settled,
} from '../../__tests__/helpers/shared-room';
import type { PptxElement } from '../../core/types';
import { shownLayoutPath } from './collaboration-layout-names';
import { MAX_UNPACKED } from './collaboration-layouts-store';
import { YDOC_PARTS_KEY } from './collaboration-media';
import { packPart } from './collaboration-parts-store';

const DECK = 'master-layout-inheritance-fills.pptx';
const layout = (index: number): string => `ppt/slideLayouts/slideLayout${index}.xml`;
type Person = Awaited<ReturnType<typeof person>>;
const pathsOf = ({ slides }: Person) => slides.map(({ layoutPath }) => layoutPath);
const tooLarge = [1, 2, 3, 4].map((slide) => ({ slide, isLayout: true, tooLarge: true }));

beforeEach(quiet);
afterEach(cleanUp);

it('takes no more into an open deck than it may, also at its saves', async () => {
	const author = await person(read(DECK));
	const joiner = await person(undefined);
	const { unpacked } = joiner.handler.copySource()!.deck;
	unpacked.length = MAX_UNPACKED;
	connect(author.doc, joiner.doc);
	author.share();
	await settled(() => expect(author.parts('l').size).toBe(4));

	for (let times = 0; times < 2; times += 1) {
		const { zip, lostLayouts } = await joiner.save();
		expect(lostLayouts).toStrictEqual(tooLarge);
		expect(partsIn(zip, 'ppt/slideMasters/')).toHaveLength(1);
	}
	expect(pathsOf(joiner).map(shownLayoutPath)).toStrictEqual(Array(4).fill(undefined));
	expect(unpacked.length).toBe(MAX_UNPACKED);
}, 30_000);

it('unpacks an answer that is nothing once, and counts what that took', async () => {
	const author = await person(read(DECK));
	author.share();
	await settled(() => expect(author.parts('l').size).toBe(4));
	author.leave();
	const map = author.doc.getMap(YDOC_PARTS_KEY);
	const { ids } = JSON.parse(String(map.get(`l:${layout(1)}`))) as { ids: [string, string][] };
	// More than one layout may be.
	for (const id of ids[0]!) map.set(`c:${id}`, packPart('\0'.repeat(30_000_000)));
	const joiner = await person(undefined, { mayWrite: false });
	connect(author.doc, joiner.doc);
	const { unpacked } = joiner.handler.copySource()!.deck;
	await settled(() => expect(unpacked.length).toBeGreaterThan(1_000_000));
	const took = unpacked.length;

	author.edit(author.slides.map((slide) => ({ ...slide, notes: 'again' })));
	expect((await joiner.save()).lostLayouts).toHaveLength(4);

	expect(joiner.slides[0]!.notes).toBe('again');
	expect(unpacked.length).toBe(took);
}, 30_000);

it('gives the place of layouts that arrived to a picture', async () => {
	const author = await person(read(DECK), { maxBytes: 30_000 });
	const joiner = await person(undefined, { maxBytes: 30_000 });
	connect(author.doc, joiner.doc);
	author.share();
	const here = [12, 13, 14, 15].map(layout);
	await settled(() => expect(pathsOf(joiner)).toStrictEqual(here));
	expect(author.parts('c').size).toBe(5);

	const bytes = crypto.getRandomValues(new Uint8Array(16_000));
	const picture = {
		id: 'picture',
		type: 'image',
		x: 0,
		y: 0,
		width: 9,
		height: 9,
		imageData: `data:image/png;base64,${Buffer.from(bytes).toString('base64')}`,
	} as unknown as PptxElement;
	const [first, ...others] = author.slides;
	author.edit([{ ...first!, elements: [...first!.elements, picture] }, ...others]);

	await settled(() => expect(joiner.slides[0]!.elements.at(-1)!.id).toBe('picture'));
	expect(author.parts('c').size).toBe(0);
	const warnings = [author, joiner].flatMap(({ slides }) =>
		slides.flatMap((s) => s.warnings ?? []),
	);
	expect(warnings).toStrictEqual([]);
	expect(pathsOf(joiner)).toStrictEqual(here);
	expect((await joiner.save()).lostLayouts).toStrictEqual([]);
}, 30_000);
