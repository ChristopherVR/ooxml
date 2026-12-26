import { COMMENT_READ_OFF } from 'ooxml-ui/pptx';
import type { CommentReadController, CommentReadState } from 'ooxml-ui/pptx';
import { createContext, useContext, useSyncExternalStore } from 'react';

import { useController } from '../hooks/useController';

const OFF = { getSnapshot: () => COMMENT_READ_OFF, subscribe: () => () => {} };

/** The viewer's comment read state; `PowerPointViewer` provides it. Without one nothing is new. */
export const CommentReadContext = /* @__PURE__ */ createContext<CommentReadController | null>(null);

/** Which comments are new, for the ribbon, the comments pane and the markers on the slide. */
export function useCommentRead(): CommentReadState {
	return useController(useContext(CommentReadContext) ?? OFF);
}

/** The unread comments of one slide: a thumbnail renders again only when its own number changes. */
export function useUnreadOnSlide(slideIndex: number): number {
	const { subscribe, getSnapshot } = useContext(CommentReadContext) ?? OFF;
	const read = () => getSnapshot().unreadBySlide[slideIndex] ?? 0;
	return useSyncExternalStore(subscribe, read, read);
}
