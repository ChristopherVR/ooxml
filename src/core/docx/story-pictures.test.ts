import { describe, expect, it } from 'vitest';
import type { InlineImage } from './inline-model';
import type { Block, Paragraph } from './model';
import { mapStoryPictures, storyPictures } from './story-pictures';

const picture = (partName: string): InlineImage =>
	({
		relId: 'rId1',
		partName,
		contentType: 'image/png',
		widthPx: 10,
		heightPx: 10,
		pictureFill: { kind: 'picture' },
	}) as InlineImage;
const paragraph = (id: string, ...images: InlineImage[]): Paragraph => ({
	type: 'paragraph',
	id,
	runs: [{ text: 'a' }, ...images.map((image) => ({ text: '', image }))],
});
const box = (blocks: Block[], rest: Partial<InlineImage> = {}): InlineImage =>
	({
		relId: '',
		partName: '',
		contentType: '',
		widthPx: 100,
		heightPx: 50,
		shape: { preset: 'rect' },
		textBoxContent: { blocks },
		...rest,
	}) as InlineImage;
const names = (blocks: Block[]) => storyPictures(blocks).map(({ partName }) => partName);

describe('the pictures of a story', () => {
	it('lists those of paragraphs, cells and nested text boxes', () => {
		const inner = box([paragraph('p3', picture('c.png'))]);
		const table = {
			type: 'table',
			id: 't',
			rows: [[{ paragraphs: [paragraph('p4', picture('b.png'))] }]],
		} as unknown as Block;
		expect(
			names([
				paragraph('p1', picture('a.png')),
				table,
				paragraph('p2', box([paragraph('p5', inner)])),
			]),
		).toEqual(['a.png', 'b.png', 'c.png']);
	});

	it('leaves legacy boxes and deleted pictures alone', () => {
		const legacy = box([paragraph('p1', picture('a.png'))], {
			shape: { preset: 'rect', legacyVml: true },
		} as Partial<InlineImage>);
		const deleted = paragraph('p2');
		deleted.runs.push({
			text: '',
			image: picture('b.png'),
			revision: { id: '1', kind: 'delete', author: 'A' },
		} as Paragraph['runs'][number]);
		expect(names([paragraph('p3', legacy), deleted])).toEqual([]);
	});

	it('returns the same blocks when nothing changed, and only new ones on the way to a change', () => {
		const kept = paragraph('p1', picture('a.png'));
		const blocks: Block[] = [kept, paragraph('p2', box([paragraph('p3', picture('b.png'))]))];
		expect(mapStoryPictures(blocks, (image) => image)).toBe(blocks);
		const next = mapStoryPictures(blocks, (image) =>
			image.partName === 'b.png' ? { ...image, partName: 'c.png' } : image,
		);
		expect(next[0]).toBe(kept);
		expect(names(next)).toEqual(['a.png', 'c.png']);
		expect(names(blocks)).toEqual(['a.png', 'b.png']);
	});
});
