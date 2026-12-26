import { COMMENT_READ_OFF } from 'ooxml-ui/pptx';
import type { CommentReadController, CommentReadState } from 'ooxml-ui/pptx';
import { vi } from 'vitest';

/** A read state that does not change, for the components that show it. */
export function fixedCommentRead(state: Partial<CommentReadState>): CommentReadController {
	const snapshot = { ...COMMENT_READ_OFF, ...state };
	return {
		getSnapshot: () => snapshot,
		subscribe: () => () => {},
		sync: vi.fn(),
		select: vi.fn(),
		wrote: vi.fn(),
		markAllRead: vi.fn(),
		dispose: vi.fn(),
	};
}
