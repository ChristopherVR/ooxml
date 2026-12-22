import { readFile } from 'node:fs/promises';
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';
import { describe, expect, it } from 'vitest';

import { PresentationBuilder } from '../../core/builders/sdk/PresentationBuilder';
import { PptxHandler } from '../../core/PptxHandler';
import type { PptxComment, PptxSlide } from '../../core/types';

/**
 * A part with text in front of its markup is refused. A deck can do without the parts below, so it
 * opens, says so, and a save keeps the part, its relationship and its content type. New notes and
 * comments go to a new part.
 */
type Parts = Record<string, Uint8Array>;

const comment: PptxComment = {
	id: '0',
	author: 'Ann Example',
	createdAt: '2026-01-02T10:00:00Z',
	text: 'Check this.',
	x: 1,
	y: 2,
};

const buffer = (bytes: Uint8Array) =>
	bytes.buffer.slice(bytes.byteOffset, bytes.byteOffset + bytes.byteLength) as ArrayBuffer;

async function built(change: (slide: PptxSlide) => void): Promise<Parts> {
	const { handler, data, createSlide } = await PresentationBuilder.create();
	for (const text of ['One', 'Two'])
		data.slides.push(
			createSlide('Blank').addText(text, { x: 10, y: 10, width: 200, height: 40 }).build(),
		);
	change(data.slides[0]!);
	return unzipSync(await handler.save(data.slides));
}

const withComments = () => built((slide) => void (slide.comments = [comment]));
const withNotes = () => built((slide) => void (slide.notes = 'Say hello.'));
const withSync = () =>
	built(
		(slide) =>
			void (slide.slideSynchronization = {
				serverSlideId: 'server-1',
				serverSlideModifiedTime: '2026-01-02T10:00:00Z',
				clientInsertedTime: '2026-01-02T10:00:00Z',
			}),
	);
const withThreads = async (): Promise<Parts> =>
	unzipSync(
		new Uint8Array(
			await readFile(new URL('../fixtures/e2e/comment-mentions.pptx', import.meta.url)),
		),
	);

/** Puts a letter in front of the one part that `pattern` names. */
function refuse(parts: Parts, pattern: RegExp): { deck: Parts; path: string } {
	const [path, ...others] = Object.keys(parts).filter((name) => pattern.test(name));
	expect(others).toEqual([]);
	return { deck: { ...parts, [path!]: strToU8(`x${strFromU8(parts[path!]!)}`) }, path: path! };
}

async function open(deck: Parts) {
	const handler = new PptxHandler();
	const data = await handler.load(buffer(zipSync(deck)));
	return { handler, data };
}

/** The part as it was, with an entry that names it and a relationship that leads to it. */
function expectKept(saved: Uint8Array, deck: Parts, path: string): void {
	const parts = unzipSync(saved);
	expect(strFromU8(parts[path]!)).toBe(strFromU8(deck[path]!));
	expect(strFromU8(parts['[Content_Types].xml']!)).toContain(`PartName="/${path}"`);
	const name = path.slice(path.lastIndexOf('/') + 1);
	const rels = Object.keys(parts).filter(
		(part) => part.endsWith('.rels') && strFromU8(parts[part]!).includes(`${name}"`),
	);
	expect(rels).not.toEqual([]);
}

const codes = (handler: PptxHandler, path: string) =>
	handler
		.getCompatibilityWarnings()
		.filter((warning) => warning.xmlPath === path)
		.map((warning) => warning.code);

const cases: [name: string, deck: () => Promise<Parts>, part: RegExp][] = [
	['the authors of comments', withComments, /^ppt\/commentAuthors\.xml$/u],
	['the comments of a slide', withComments, /^ppt\/comments\/comment\d+\.xml$/u],
	['the authors of threaded comments', withThreads, /^ppt\/authors\.xml$/u],
	['the threaded comments of a slide', withThreads, /^ppt\/comments\/modernComment[^/]*\.xml$/u],
	['the notes of a slide', withNotes, /^ppt\/notesSlides\/[^/]+\.xml$/u],
	['the synchronization data of a slide', withSync, /^ppt\/slideSyncData\/[^/]+\.xml$/u],
];

describe.each(cases)('a deck in which %s cannot be read', (_name, build, pattern) => {
	it('opens with a warning, and a save keeps the part', async () => {
		const { deck, path } = refuse(await build(), pattern);
		const { handler, data } = await open(deck);
		expect(data.slides.length).toBeGreaterThan(0);
		expect(data.warnings).toContainEqual(
			expect.objectContaining({ code: 'OPTIONAL_PART_NOT_READ', xmlPath: path }),
		);
		const saved = await handler.save(data.slides);
		expectKept(saved, deck, path);
		expect(codes(handler, path)).toEqual([]);
		// The saved deck opens in the same way, and saves again.
		const again = await open(unzipSync(saved));
		expectKept(await again.handler.save(again.data.slides), deck, path);
	});

	it('keeps the part when the slide is written again', async () => {
		const { deck, path } = refuse(await build(), pattern);
		const { handler, data } = await open(deck);
		data.slides[0]!.isDirty = true;
		expectKept(await handler.save(data.slides), deck, path);
	});
});

/** The paths of parts that `pattern` matches and that some relationship of the package names. */
function linked(parts: Parts, pattern: RegExp): string[] {
	const rels = Object.keys(parts)
		.filter((name) => name.endsWith('.rels'))
		.map((name) => strFromU8(parts[name]!))
		.join('');
	return Object.keys(parts).filter(
		(name) => pattern.test(name) && rels.includes(`/${name.slice(name.lastIndexOf('/') + 1)}"`),
	);
}

describe('new content for a part that cannot be read', () => {
	const thread: PptxComment = { ...comment, id: 'new', format: 'modern' };
	it.each<
		[
			string,
			() => Promise<Parts>,
			RegExp,
			(slide: PptxSlide) => void,
			(slide: PptxSlide) => unknown,
		]
	>([
		[
			'a comment',
			withComments,
			/^ppt\/comments\/comment\d+\.xml$/u,
			(slide) => void (slide.comments = [comment]),
			(slide) => slide.comments?.map(({ text }) => text),
		],
		[
			'a threaded comment',
			withThreads,
			/^ppt\/comments\/modernComment[^/]*\.xml$/u,
			(slide) => void (slide.comments = [thread]),
			(slide) => slide.comments?.map(({ text }) => text),
		],
		[
			'notes',
			withNotes,
			/^ppt\/notesSlides\/notesSlide\d+\.xml$/u,
			(slide) => void (slide.notes = 'Check this.'),
			(slide) => [slide.notes],
		],
	])('goes to a new part, with a warning: %s', async (_name, build, pattern, change, read) => {
		const { deck, path } = refuse(await build(), pattern);
		const { handler, data } = await open(deck);
		change(data.slides[0]!);
		data.slides[0]!.isDirty = true;
		const saved = unzipSync(await handler.save(data.slides));
		expect(codes(handler, path)).toEqual(['SAVE_UNREAD_PART_KEPT']);
		expect(strFromU8(saved[path]!)).toBe(strFromU8(deck[path]!));
		const parts = linked(saved, pattern);
		expect(parts).toHaveLength(1);
		expect(parts).not.toContain(path);
		expect(strFromU8(saved['[Content_Types].xml']!)).toContain(`PartName="/${parts[0]}"`);
		const again = await open(saved);
		expect(read(again.data.slides[0]!)).toEqual(['Check this.']);
		expect(again.data.warnings).not.toContainEqual(
			expect.objectContaining({ code: 'OPTIONAL_PART_NOT_READ' }),
		);
	});

	it('leaves unread notes alone when the notes are only cleared', async () => {
		const { deck, path } = refuse(await withNotes(), /^ppt\/notesSlides\/notesSlide\d+\.xml$/u);
		const { handler, data } = await open(deck);
		data.slides[0]!.notes = '';
		data.slides[0]!.isDirty = true;
		expectKept(await handler.save(data.slides), deck, path);
		expect(codes(handler, path)).toEqual([]);
	});

	it('keeps an unread author list and warns that a new name is missing', async () => {
		const { deck, path } = refuse(await withComments(), /^ppt\/commentAuthors\.xml$/u);
		const { handler, data } = await open(deck);
		data.slides[0]!.comments!.push({ ...comment, id: '1', author: 'Bo Example' });
		data.slides[0]!.isDirty = true;
		expectKept(await handler.save(data.slides), deck, path);
		expect(codes(handler, path)).toEqual(['SAVE_UNREAD_PART_KEPT']);
	});

	it('keeps the author ids of the comments whose author list cannot be read', async () => {
		const { deck } = refuse(await withComments(), /^ppt\/commentAuthors\.xml$/u);
		const ids = (parts: Parts) =>
			Object.keys(parts)
				.filter((name) => /^ppt\/comments\/comment\d+\.xml$/u.test(name))
				.map((name) => /authorId="(\d+)"/u.exec(strFromU8(parts[name]!))?.[1]);
		const { handler, data } = await open(deck);
		expect(ids(unzipSync(await handler.save(data.slides)))).toEqual(ids(deck));
	});

	it('goes with a slide that is deleted', async () => {
		const { deck, path } = refuse(await withComments(), /^ppt\/comments\/comment\d+\.xml$/u);
		const { handler, data } = await open(deck);
		const parts = unzipSync(await handler.save(data.slides.slice(1)));
		expect(parts[path]).toBeUndefined();
		expect(strFromU8(parts['[Content_Types].xml']!)).not.toContain(path);
	});
});

describe('parts that a deck needs', () => {
	it.each([
		'ppt/presentation.xml',
		'ppt/slides/slide1.xml',
		'ppt/theme/theme1.xml',
		'ppt/_rels/presentation.xml.rels',
		'ppt/slides/_rels/slide1.xml.rels',
	])('%s still stops the load', async (path) => {
		const parts = await withNotes();
		expect(parts[path]).toBeDefined();
		const deck = { ...parts, [path]: strToU8(`x${strFromU8(parts[path]!)}`) };
		await expect(open(deck)).rejects.toThrow('start with markup');
	});
});

describe('threaded comments in a part named like a legacy one', () => {
	async function renamed(): Promise<Parts> {
		const parts = await withThreads();
		const old = Object.keys(parts).find((name) => /modernComment[^/]*\.xml$/u.test(name))!;
		const name = old.slice(old.lastIndexOf('/') + 1);
		const result: Parts = {};
		for (const [path, bytes] of Object.entries(parts)) {
			const text = /\.(?:xml|rels)$/u.test(path)
				? strToU8(strFromU8(bytes).replaceAll(name, 'comment1.xml'))
				: bytes;
			result[path === old ? 'ppt/comments/comment1.xml' : path] = text;
		}
		return result;
	}

	it('are read once and stay in the saved package', async () => {
		const deck = await renamed();
		const { handler, data } = await open(deck);
		const texts = data.slides[0]!.comments!.map(({ text }) => text);
		const original = await open(await withThreads());
		expect(texts).toEqual(original.data.slides[0]!.comments!.map(({ text }) => text));
		const saved = unzipSync(await handler.save(data.slides));
		expect(linked(saved, /^ppt\/comments\//u)).toEqual(['ppt/comments/comment1.xml']);
		const again = await open(saved);
		expect(again.data.slides[0]!.comments!.map(({ text }) => text)).toEqual(texts);
	});

	it('stay in the package when they cannot be read', async () => {
		const { deck, path } = refuse(await renamed(), /^ppt\/comments\/comment1\.xml$/u);
		const { handler, data } = await open(deck);
		expectKept(await handler.save(data.slides), deck, path);
		const again = await open(deck);
		again.data.slides[0]!.isDirty = true;
		expectKept(await again.handler.save(again.data.slides), deck, path);
	});
});
