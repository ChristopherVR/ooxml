// @vitest-environment node
import { PptxHandler, PresentationBuilder } from 'ooxml-core/pptx';
import type { PptxComment, PptxSlide } from 'ooxml-core/pptx';
import { expect, it } from 'vitest';

import { commentReadKey, commentVersionKeys } from '../../comments/read-state-key';

const flatten = (comments: readonly PptxComment[] = []): PptxComment[] =>
	comments.flatMap((comment) => [comment, ...flatten(comment.replies)]);
/** Author and key of every comment, in the order the slide lists them. */
const keys = (slides: readonly PptxSlide[]) =>
	flatten(slides[0]?.comments)
		.map((comment) => {
			const key = commentReadKey(comment)!;
			// The words are remembered too, so a file must hand them back as it got them.
			return `${comment.author} ${key} ${commentVersionKeys(key, comment.text).version}`;
		})
		.sort();

async function reopen(bytes: Uint8Array) {
	const handler = new PptxHandler();
	return { handler, slides: (await handler.load(new Uint8Array(bytes).buffer)).slides };
}

it('gives a comment the same key through save, reopen and a change to the modern format', async () => {
	const { handler, data, createSlide } = await PresentationBuilder.create();
	const slide = createSlide('Blank').build();
	const written = (author: string, id: string, createdAt: string): PptxComment => ({
		id,
		author,
		createdAt,
		text: `By ${author}`,
	});
	// Each author numbers their own comments in the file, so both of these are index 1 there.
	slide.comments = [
		{
			...written('Ada', 'a', '2026-12-01T10:00:00.120'),
			replies: [
				{ ...written('Bob', 'r', '2026-12-02T09:30:00.000'), parentId: 'a', threadId: 'a' },
			],
		},
		written('Bob', 'b', '2026-12-01T10:00:00.120'),
	];
	data.slides.push(slide);
	const before = keys(data.slides);
	expect(new Set(before).size).toBe(3);

	const legacy = await reopen(await handler.save(data.slides));
	expect(keys(legacy.slides)).toEqual(before);

	// A mention can only be written in the modern comment part, which replaces every id.
	const comments = legacy.slides[0]!.comments!;
	const mentioned = comments.map((comment) => ({
		...comment,
		mentions: [{ personId: 'S::cara@example.com', name: 'Cara', startIndex: 0, length: 2 }],
	}));
	const modern = await reopen(
		await legacy.handler.save([
			{ ...legacy.slides[0]!, comments: mentioned as unknown as PptxComment[] },
		]),
	);
	expect(modern.slides[0]!.comments!.every(({ format }) => format === 'modern')).toBe(true);
	expect(keys(modern.slides)).toEqual(before);

	const again = await reopen(await modern.handler.save(modern.slides));
	expect(keys(again.slides)).toEqual(before);
});
