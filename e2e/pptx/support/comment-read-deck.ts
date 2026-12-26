import { writeFile } from 'node:fs/promises';

import { PptxHandler } from 'pptx-viewer-core';

/** Slides of {@link writeCommentReadDeck}, from 1. */
export const THREAD_SLIDE = 2;
export const OTHER_SLIDE = 3;

/**
 * Three slides with recent comments by people who are not at the screen: none on the first, a
 * comment by Bob with a reply by Cara on the second, one by Dan on the third. Only recent comments
 * can be unread, so the deck is made when the test runs.
 */
export async function writeCommentReadDeck(path: string): Promise<string> {
	const { handler, data, createSlide } = await PptxHandler.createBlank({ initialSlideCount: 0 });
	const slide = (text: string) =>
		createSlide('Blank').addText(text, { x: 80, y: 80, width: 800, height: 90 }).build();
	const at = (minutes: number) => new Date(Date.now() - minutes * 60_000).toISOString();
	const thread = slide('Plan');
	thread.comments = [
		{
			id: '1',
			author: 'Bob',
			text: 'Is this the final date?',
			createdAt: at(50),
			x: 500,
			y: 200,
			replies: [
				{
					id: '2',
					author: 'Cara',
					text: 'Yes, agreed on Monday',
					createdAt: at(40),
					parentId: '1',
					threadId: '1',
				},
			],
		},
	];
	const other = slide('Budget');
	other.comments = [
		{ id: '3', author: 'Dan', text: 'Please add the total', createdAt: at(30), x: 500, y: 200 },
	];
	data.slides.push(slide('Welcome'), thread, other);
	await writeFile(path, await handler.save(data.slides));
	handler.dispose();
	return path;
}
