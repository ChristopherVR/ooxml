import type { Comment, DocumentModel } from 'ooxml-core/docx';
import { expect, it, vi } from 'vitest';
import type { OfficeUiCommentsPane } from '../comments/comments-pane';
import { commentLinkTarget, mentionLinkTarget, createCommentsPanel } from './comments-panel';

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

it('shows a drawn object as an image, which can run nothing', () => {
	const svg = '<svg xmlns="http://www.w3.org/2000/svg"><text>#1 & "2"</text></svg>';
	const pane = panelOf([{ id: '0', author: 'Ada', text: '' }], {
		'0': [{ kind: 'paragraph', items: [{ picture: { svg, widthPx: 2, heightPx: 1 } }] }],
	});
	const [block] = pane.threads[0]!.comments[0]!.content!;
	const [item] = (block as { items: readonly unknown[] }).items;
	const { url } = (item as { picture: { url: string } }).picture;
	expect(url.startsWith('data:image/svg+xml,')).toBe(true);
	expect(decodeURIComponent(url.slice('data:image/svg+xml,'.length))).toBe(svg);
});

it.each([
	['https://example.com/a', 'https://example.com/a'],
	[' example.com/a ', 'https://example.com/a'],
	['ada@example.com', 'mailto:ada@example.com'],
	['tel:+123', 'tel:+123'],
	['javascript:alert(1)', undefined],
	['two words', undefined],
	['', undefined],
])('reads the address %j as a link to %j', (typed, target) => {
	expect(commentLinkTarget(typed)).toBe(target);
});

it.each([
	['ada@example.com', 'mailto:ada@example.com'],
	['ada@example.com?bcc=eve@example.com', undefined],
	['Ada <ada@example.com>', undefined],
	[undefined, undefined],
])('links a mention of somebody whose address is %j to %j', (email, target) => {
	expect(mentionLinkTarget({ ...(email && { email }) })).toBe(target);
});
