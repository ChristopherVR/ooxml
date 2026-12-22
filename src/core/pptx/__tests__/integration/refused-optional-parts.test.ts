import { readFile } from 'node:fs/promises';
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';
import { describe, expect, it } from 'vitest';

import { PresentationBuilder } from '../../core/builders/sdk/PresentationBuilder';
import { PptxHandler } from '../../core/PptxHandler';
import type { PptxComment, PptxSlide } from '../../core/types';

/**
 * A part with text in front of its markup is refused. A deck can do without the parts below, so it
 * opens, says so, and a save keeps the part, its relationship and its content type.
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

describe('new content for a part that cannot be read', () => {
	it.each<[string, () => Promise<Parts>, RegExp, (slide: PptxSlide) => void]>([
		[
			'a comment',
			withComments,
			/^ppt\/comments\/comment\d+\.xml$/u,
			(slide) => void (slide.comments = [comment]),
		],
		[
			'a comment of a new author',
			withComments,
			/^ppt\/commentAuthors\.xml$/u,
			(slide) => slide.comments!.push({ ...comment, id: '1', author: 'Bo Example' }),
		],
		['notes', withNotes, /^ppt\/notesSlides\/[^/]+\.xml$/u, (slide) => void (slide.notes = 'New')],
	])('is not saved over it, with a warning: %s', async (_name, build, pattern, change) => {
		const { deck, path } = refuse(await build(), pattern);
		const { handler, data } = await open(deck);
		change(data.slides[0]!);
		data.slides[0]!.isDirty = true;
		expectKept(await handler.save(data.slides), deck, path);
		expect(codes(handler, path)).toContain('SAVE_UNREAD_PART_KEPT');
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
