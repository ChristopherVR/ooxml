import { COMMENT_READ_OFF, unreadSlideCue } from 'ooxml-ui/pptx';
import type { CommentReadController, CommentReadState, UnreadSlideCue } from 'ooxml-ui/pptx';
import { createContext, useContext, useSyncExternalStore } from 'react';

import { useController } from '../hooks/useController';

const OFF = { getSnapshot: () => COMMENT_READ_OFF, subscribe: () => () => {} };

/** The viewer's comment read state; `PowerPointViewer` provides it. Without one nothing is new. */
export const CommentReadContext = /* @__PURE__ */ createContext<CommentReadController | null>(null);

/** Which comments are new, for the ribbon, the comments pane and the markers on the slide. */
export function useCommentRead(): CommentReadState {
	return useController(useContext(CommentReadContext) ?? OFF);
}

/** The cue of one thumbnail: it renders again only when what is unread on its slide changes. */
export function useUnreadSlideCue(slideIndex: number): UnreadSlideCue {
	const { subscribe, getSnapshot } = useContext(CommentReadContext) ?? OFF;
	const read = () => {
		const { unreadBySlide, slideChanges } = getSnapshot();
		return (unreadBySlide[slideIndex] ? 1 : 0) + (slideChanges?.changed[slideIndex] ? 2 : 0);
	};
	useSyncExternalStore(subscribe, read, read);
	return unreadSlideCue(getSnapshot(), 'rail', slideIndex);
}
