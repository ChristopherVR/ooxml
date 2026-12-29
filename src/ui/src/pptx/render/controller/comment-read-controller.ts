/**
 * Which comments the person at the screen has not read, for every binding: the count for Review >
 * Mark All as Read, the slides with unread comments, and the comments marked as new.
 *
 * Office keeps this per person and outside the file, and so does this: nothing here changes the
 * presentation, its undo history or a shared session. A comment stays marked as new until the user
 * leaves its slide, so a mark does not vanish while it is being read.
 *
 * This part is small and stays in the binding's first download. The session that does the work, and
 * the store on the device, load once the deck has a recent comment by someone else.
 *
 * A binding creates one per viewer, calls {@link CommentReadController.sync} whenever the slides,
 * the current slide, the view or the settings change (it returns at once when nothing did), and
 * reads the state through its store adapter.
 *
 * @module render/controller/comment-read-controller
 */
import type { CommentReadStateProvider, ResolvedCommentReadState } from 'ooxml-core/embedding';
import type { PptxComment, PptxSlide } from 'ooxml-core/pptx';

import { canBeUnread } from '../../../comments/read-state';
import { clearCommentReadState } from '../../../comments/read-state-database';
import type { ViewerAdvancedOptions } from '../options/viewer-options';
import type { CommentReadSession } from './comment-read-session';
import { createControllerStore, type PptxController } from './controller';
import type { SlideChangesState } from './slide-changes-controller';

export type CommentReadSlide = Pick<PptxSlide, 'id' | 'comments'>;

export interface CommentReadState {
	/** For `ReviewRibbonState.commentReadState`; undefined while the host has read state off. */
	readonly ribbon: { unread: number; showBadge: boolean } | undefined;
	/** The slides others changed; undefined outside a shared session. */
	readonly slideChanges?: SlideChangesState | undefined;
	/** The unread comments of each slide, for its thumbnail; empty when the user hides the cues. */
	readonly unreadBySlide: readonly number[];
	/** Whether to mark this comment or reply, on its own, as new. */
	isNew(comment: PptxComment): boolean;
	/** Whether to mark this comment as new for itself or for one of its replies. */
	isNewThread(comment: PptxComment): boolean;
}

export interface CommentReadSettings {
	/** `ResolvedCustomization.commentReadState`. */
	readonly readState: ResolvedCommentReadState;
	/** The user's options (`ViewerOptions.advanced`). */
	readonly options: Pick<
		ViewerAdvancedOptions,
		'showUnreadComments' | 'commentReadTrigger' | 'rememberReadComments'
	>;
	/**
	 * The name the user or the host chose, whose comments are the person's own. Leave the fallback
	 * author ("You") out: others have the same one.
	 */
	readonly author?: string | undefined;
}

export interface CommentReadControllerDeps {
	slides(): readonly CommentReadSlide[];
	currentSlide(): number;
	/** Whether the current slide is on screen for editing or reading: not in a show or the sorter. */
	viewing(): boolean;
	settings(): CommentReadSettings;
	/** Read out a message, by its translation key, through the binding's live region. */
	announce?(labelKey: string): void;
}

export interface CommentReadController extends PptxController<CommentReadState> {
	sync(): void;
	/** The user picked comment `commentId` of the current slide in the pane or on the slide. */
	select(commentId: string): void;
	/** A comment was written here, so it is read. `CommentsPanelControllerDeps.wrote` takes it. */
	wrote(comment: PptxComment): void;
	/** Review > Mark All as Read, for the whole presentation: comments and slide changes. */
	markAllRead(): void;
	/** Review > Show Changes. `goToSlide` is run for the slide the user picks. */
	showChanges?(goToSlide: (slideIndex: number) => void): void;
	/** Stops it. A later `sync` starts it again, as when a framework mounts a component twice. */
	dispose(): void;
}

const no = (): boolean => false;
/** The state while the host has read state off, and of a view without a controller. */
export const COMMENT_READ_OFF: CommentReadState = {
	ribbon: undefined,
	unreadBySlide: [],
	isNew: no,
	isNewThread: no,
};
const NONE: CommentReadState = { ...COMMENT_READ_OFF, ribbon: { unread: 0, showBadge: false } };

/** After the session failed to load (offline), the wait before another try. */
const RETRY_MS = 30_000;

const hasUnreadCandidate = (
	comments: readonly PptxComment[] | undefined,
	author: string | undefined,
): boolean =>
	!!comments?.some(
		(comment) => canBeUnread(comment, author) || hasUnreadCandidate(comment.replies, author),
	);

export function createCommentReadController(
	deps: CommentReadControllerDeps,
): CommentReadController {
	const store = createControllerStore<CommentReadState>(COMMENT_READ_OFF);
	const openedAt = Date.now();
	let session: CommentReadSession | undefined;
	let loading: object | undefined;
	let retryAt = 0;
	let remembered: boolean | undefined;
	let provider: CommentReadStateProvider | undefined;
	let checked: readonly CommentReadSlide[] | undefined;
	let checkedAuthor: string | undefined;
	/** Written before the session was there. */
	let written: PptxComment[] = [];

	const stop = (): void => {
		session?.dispose();
		session = undefined;
		loading = undefined;
		checked = undefined;
		written = [];
	};

	const load = (): void => {
		if (loading || Date.now() < retryAt) return;
		const own = {};
		loading = own;
		import('./comment-read-session').then(
			({ createCommentReadSession }) => {
				if (loading !== own) return;
				session = createCommentReadSession(deps, store.set, openedAt);
				for (const comment of written) session.wrote(comment);
				written = [];
				session.sync();
			},
			() => {
				// Without it no comment is marked; the deck is untouched.
				if (loading !== own) return;
				loading = undefined;
				checked = undefined;
				retryAt = Date.now() + RETRY_MS;
			},
		);
	};

	return {
		getSnapshot: store.getSnapshot,
		subscribe: store.subscribe,
		sync() {
			const { readState, options, author } = deps.settings();
			if (!readState.enabled) {
				stop();
				remembered = undefined;
				store.set(COMMENT_READ_OFF);
				return;
			}
			if (readState.provider !== provider) {
				stop();
				provider = readState.provider;
				store.set(NONE);
			}
			if (remembered && !options.rememberReadComments) {
				// Also without a session: the switch deletes what earlier decks left.
				void clearCommentReadState(provider).catch(() => {});
			}
			remembered = options.rememberReadComments;
			if (session) {
				session.sync();
				return;
			}
			if (store.getSnapshot() === COMMENT_READ_OFF) store.set(NONE);
			const slides = deps.slides();
			if (loading || (slides === checked && author === checkedAuthor)) return;
			checked = slides;
			checkedAuthor = author;
			if (slides.some((slide) => hasUnreadCandidate(slide.comments, author))) load();
		},
		select(commentId) {
			session?.select(commentId);
		},
		wrote(comment) {
			if (!deps.settings().readState.enabled) return;
			if (session) {
				session.wrote(comment);
				return;
			}
			// Remembered even under the user's own name, which they may change later.
			written.push(comment);
			load();
		},
		markAllRead() {
			session?.markAllRead();
		},
		dispose() {
			stop();
		},
	};
}
