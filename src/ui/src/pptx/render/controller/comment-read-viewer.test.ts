// @vitest-environment happy-dom
import type { CommentReadStateProvider } from 'ooxml-core/embedding';
import { afterEach, describe, expect, it, vi } from 'vitest';

import { DEFAULT_VIEWER_OPTIONS } from '../options/viewer-options';
import { createViewerCommentRead } from './comment-read-viewer';

const deck = [
	{
		id: 's1',
		comments: [{ id: 'c', author: 'Bob', text: 'Hi', createdAt: new Date().toISOString() }],
	},
];

afterEach(() => document.body.replaceChildren());

describe('the read state of a viewer', () => {
	it('follows the host and the options, reads its message out and leaves nothing behind', async () => {
		const root = document.createElement('div');
		document.body.append(root);
		const provider: CommentReadStateProvider = { read: async () => [], markRead: vi.fn() };
		let enabled = true;
		const read = createViewerCommentRead({
			slides: () => deck,
			currentSlide: () => 0,
			viewing: () => false,
			author: () => 'Ada',
			customization: () => ({ commentReadState: { enabled, provider } }),
			options: () => DEFAULT_VIEWER_OPTIONS,
			root: () => root,
			translate: (key) => `[${key}]`,
		});
		read.sync();
		await vi.waitFor(() => expect(read.getSnapshot().ribbon?.unread).toBe(1));
		read.markAllRead();
		await vi.waitFor(() => expect(provider.markRead).toHaveBeenCalledOnce());
		await vi.waitFor(() =>
			expect(root.querySelector('[role="status"]')?.textContent).toBe(
				'[pptx.comments.allMarkedRead]',
			),
		);
		enabled = false;
		read.sync();
		expect(read.getSnapshot().ribbon).toBeUndefined();
		read.dispose();
		expect(root.childElementCount).toBe(0);
	});
});
