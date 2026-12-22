import type { Comment, DocumentModel } from 'ooxml-core/docx';
import { expect, it, vi } from 'vitest';
import type { OfficeUiCommentsPane } from '../comments/comments-pane';
import { createCommentsPanel } from './comments-panel';

const line = (text: string) => ({ kind: 'paragraph' as const, items: [{ text }] });
const panelOf = (comments: Comment[], content?: unknown) => {
	const model = {
		comments,
		commentContent: content ?? {
			'0': [
				{
					kind: 'paragraph',
					items: [
						{ text: 'a' },
						{ picture: { partName: 'p.png', contentType: 'image/png', widthPx: 2, heightPx: 1 } },
					],
				},
				{ kind: 'table', rows: [[[line('b')]]] },
			],
		},
	} as unknown as DocumentModel;
	const none = () => undefined;
	const panel = createCommentsPanel({
		getModel: () => model,
		canAdd: () => true,
		pictureUrl: (part) => `blob:${part}`,
		onAdd: none,
		onReply: none,
		onResolve: vi.fn(),
		onDelete: none,
	});
	panel.setLocale('de');
	return panel.element as OfficeUiCommentsPane;
};
const rich: Comment = { id: '0', author: 'Ada', text: 'a\nb', fixedParagraphs: [1, 1] };

it('shows the pictures and tables of a comment, also in a pasted copy', () => {
	const pane = panelOf([rich, { ...rich, id: 'constructor', copiedFromId: '0' }]);
	const shown = [
		{
			kind: 'paragraph',
			items: [
				{ text: 'a' },
				{ picture: { alt: 'Bild', widthPx: 2, heightPx: 1, url: 'blob:p.png' } },
			],
		},
		{ kind: 'table', rows: [[[line('b')]]] },
	];
	expect(pane.threads.map((thread) => thread.comments[0]!.content)).toEqual([shown, shown]);
});

it.each([
	{},
	[null],
	[{ kind: 'paragraph', items: {} }],
	[{ kind: 'paragraph', items: [{ picture: null }] }],
	[{ kind: 'paragraph', items: [{ picture: { widthPx: '1', heightPx: 1 } }] }],
	[{ kind: 'table', rows: [{}] }],
	[{ kind: 'table', rows: [[{}]] }],
])('shows the text of a comment whose content another editor wrote wrongly: %j', (content) => {
	const pane = panelOf([rich], { '0': content });
	const [comment] = pane.threads[0]!.comments;
	expect(comment!.text).toBe('a\nb');
	expect(comment!.content).toBeUndefined();
});

it('says why paragraphs cannot be joined', () => {
	const pane = panelOf([rich]);
	const [comment] = pane.threads[0]!.comments;
	expect(pane.checkEdit!(comment!, 'x\nb')).toBeUndefined();
	expect(pane.checkEdit!(comment!, 'ab')).toContain('Absätze');
});
