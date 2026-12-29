/**
 * The working half of `comment-read-controller.ts`, loaded once a deck has a comment that may be
 * unread: asks the store about the comments, marks them as read by the user's chosen trigger and
 * keeps the marks of the slide being read until the user leaves it.
 *
 * @module render/controller/comment-read-session
 */
import type { PptxComment } from 'ooxml-core/pptx';

import { canBeUnread } from '../../../comments/read-state';
import { COMMENT_READ_DATABASE } from '../../../comments/read-state-database';
import { commentReadKey, commentVersionKeys } from '../../../comments/read-state-key';
import {
	createCommentReadStore,
	createMemoryCommentReadStore,
} from '../../../comments/read-state-store';
import type {
	CommentReadControllerDeps,
	CommentReadSlide,
	CommentReadState,
} from './comment-read-controller';

export interface CommentReadSession {
	sync(): void;
	select(commentId: string): void;
	wrote(comment: PptxComment): void;
	markAllRead(): void;
	dispose(): void;
}

/** How long a slide is shown before its comments count as read. */
export const COMMENT_READ_DWELL_MS = 1000;
/** After the store failed to answer, the wait before it is asked again. */
const RETRY_MS = 30_000;

interface Entry {
	comment: PptxComment;
	/** What the comment is remembered by, whatever it says (`commentReadKey`). */
	key: string;
	/** What it is remembered by as it reads now, which tells an edit (`commentVersionKeys`). */
	tracked: string;
	version: string;
}
type Status = 'asking' | 'read' | 'unread';

export function createCommentReadSession(
	deps: CommentReadControllerDeps,
	publish: (state: CommentReadState) => void,
	/** When the viewer opened: a comment written later arrived while it was in use. */
	openedAt: number,
): CommentReadSession {
	const { provider } = deps.settings().readState;
	const kept = provider ?? createCommentReadStore(COMMENT_READ_DATABASE);
	const memory = createMemoryCommentReadStore();
	const status = new Map<string, Status>();
	/** Read already, but still marked as new until the user leaves the slide. */
	const held = new Set<string>();
	/** The comments of a slide and their replies; an edit replaces the array. */
	const entriesOf = new WeakMap<readonly PptxComment[], readonly Entry[]>();
	const abort = new AbortController();
	let retryAt = 0;
	let shownSlide: unknown;
	let dwell: { slide: unknown; timer: ReturnType<typeof setTimeout> } | undefined;
	let remember = deps.settings().options.rememberReadComments;
	let published = '';
	let inputs: readonly unknown[] = [];

	const store = () => (remember ? kept : memory);
	const records = (found: readonly Entry[]): string[] => [
		...new Set(found.flatMap(({ tracked, version }) => [tracked, version])),
	];
	const save = (keys: readonly string[]): void => {
		// A failure costs only the memory of it: this session goes on as if it had been kept.
		const target = store();
		if (keys.length > 0) attempt(() => target.markRead(keys)).catch(() => {});
	};

	const entries = (slide: CommentReadSlide | undefined): readonly Entry[] => {
		const comments = slide?.comments;
		if (!comments?.length) return [];
		let found = entriesOf.get(comments);
		if (!found) {
			found = flatten(comments);
			entriesOf.set(comments, found);
		}
		return found;
	};
	const unreadIn = (slide: CommentReadSlide | undefined): Entry[] => {
		const { author } = deps.settings();
		return entries(slide).filter(
			({ comment, version }) => status.get(version) === 'unread' && canBeUnread(comment, author),
		);
	};

	const markRead = (found: readonly Entry[], hold: boolean): void => {
		if (found.length === 0) return;
		for (const { version } of found) {
			status.set(version, 'read');
			if (hold) held.add(version);
		}
		save(records(found));
		update();
	};

	const ask = (found: readonly Entry[]): void => {
		for (const { version } of found) status.set(version, 'asking');
		const settle = (read: ReadonlySet<string> | undefined): void => {
			if (abort.signal.aborted) return;
			for (const { key, tracked, version } of found) {
				// Written or marked here in the meantime: that stands.
				if (status.get(version) !== 'asking') continue;
				if (!read) status.delete(version);
				else {
					const known = read.has(version) || (read.has(key) && !read.has(tracked));
					status.set(version, known ? 'read' : 'unread');
				}
			}
			if (!read) retryAt = Date.now() + RETRY_MS;
			update();
		};
		const source = store();
		const keys = [...new Set(found.flatMap((each) => [each.key, each.tracked, each.version]))];
		attempt(() => source.read(keys, { signal: abort.signal })).then(
			(read) => settle(new Set(read)),
			() => settle(undefined),
		);
	};

	function update(): void {
		const slides = deps.slides();
		const { options, author } = deps.settings();
		if (options.rememberReadComments !== remember) {
			remember = options.rememberReadComments;
			// Turned on again: keep what was read meanwhile. Turned off, the controller deletes it.
			if (remember) {
				save(records(slides.flatMap(entries).filter((e) => status.get(e.version) === 'read')));
			}
		}

		const current = deps.currentSlide();
		const slide = slides[current];
		const id = slide?.id ?? current;
		if (id !== shownSlide) {
			shownSlide = id;
			held.clear();
		}

		const unknown = new Map<string, Entry>();
		let arrived = false;
		for (const candidate of slides) {
			for (const entry of entries(candidate)) {
				const { comment, version } = entry;
				if (status.has(version) || !canBeUnread(comment, author)) continue;
				unknown.set(version, entry);
				if (Date.parse(comment.createdAt ?? '') >= openedAt) arrived = true;
			}
		}
		if (unknown.size > 0 && Date.now() >= retryAt) {
			retryAt = 0;
			ask([...unknown.values()]);
			if (arrived && options.showUnreadComments) deps.announce?.('pptx.comments.newArrived');
		}

		const bySlide = slides.map((candidate) => unreadIn(candidate));
		waitToRead(id, bySlide[current] ?? []);

		const show = options.showUnreadComments;
		const fresh = new Set(show ? [...bySlide.flat().map(({ version }) => version), ...held] : []);
		const counts = bySlide.map((found) => found.length);
		const signature = `${show}|${counts.join()}|${[...fresh].join()}`;
		if (signature === published) return;
		published = signature;
		const isNew = (comment: PptxComment): boolean => {
			const version = fresh.size > 0 ? versionOf(comment) : undefined;
			return version !== undefined && fresh.has(version) && canBeUnread(comment, author);
		};
		const isNewThread = (comment: PptxComment): boolean =>
			isNew(comment) || !!comment.replies?.some(isNewThread);
		publish({
			ribbon: { unread: counts.reduce((sum, count) => sum + count, 0), showBadge: show },
			unreadBySlide: show ? counts : [],
			isNew,
			isNewThread,
		});
	}

	/** Marks the current slide's comments as read after it was shown for a second. */
	function waitToRead(id: unknown, unread: readonly Entry[]): void {
		const { commentReadTrigger } = deps.settings().options;
		const waits =
			unread.length > 0 &&
			commentReadTrigger !== 'comment' &&
			commentReadTrigger !== 'manual' &&
			deps.viewing() &&
			visible();
		if (dwell && (!waits || dwell.slide !== id)) {
			clearTimeout(dwell.timer);
			dwell = undefined;
		}
		if (!waits || dwell) return;
		const timer = setTimeout(() => {
			dwell = undefined;
			markRead(unreadIn(deps.slides()[deps.currentSlide()]), true);
		}, COMMENT_READ_DWELL_MS);
		dwell = { slide: id, timer };
	}

	const onVisibility = (): void => update();
	if (typeof document !== 'undefined') {
		document.addEventListener('visibilitychange', onVisibility);
	}
	// What another window, tab or device read.
	const unsubscribe = kept.subscribe?.((keys) => {
		if (abort.signal.aborted || !remember) return;
		const read = new Set(keys);
		for (const { key, tracked, version } of deps.slides().flatMap(entries)) {
			// A record of the key alone says nothing of the words, so it cannot clear an edit.
			if (read.has(version) || (read.has(key) && !read.has(tracked))) {
				status.set(version, 'read');
			}
		}
		update();
	});

	return {
		sync() {
			const { options, author } = deps.settings();
			const next = [
				deps.slides(),
				deps.currentSlide(),
				deps.viewing(),
				author,
				options.showUnreadComments,
				options.commentReadTrigger,
				options.rememberReadComments,
			];
			// Bindings call this on every change of theirs, such as each step of a drag.
			const retry = retryAt > 0 && Date.now() >= retryAt;
			if (!retry && next.every((value, index) => Object.is(value, inputs[index]))) return;
			inputs = next;
			update();
		},
		select(commentId) {
			if (deps.settings().options.commentReadTrigger === 'manual') return;
			const slide = deps.slides()[deps.currentSlide()];
			// The pane shows a comment with its replies, so picking one reads the thread.
			const threads = (slide?.comments ?? []).filter((comment) => hasId(comment, commentId));
			const versions = new Set(flatten(threads).map(({ version }) => version));
			markRead(
				unreadIn(slide).filter(({ version }) => versions.has(version)),
				true,
			);
		},
		wrote(comment) {
			const key = commentReadKey(comment);
			if (key === undefined) return;
			const written = commentVersionKeys(key, comment.text);
			status.set(written.version, 'read');
			save([written.tracked, written.version]);
		},
		markAllRead() {
			held.clear();
			const unread = deps.slides().flatMap((slide) => unreadIn(slide));
			if (unread.length === 0) {
				update();
				return;
			}
			markRead(unread, false);
			deps.announce?.('pptx.comments.allMarkedRead');
		},
		dispose() {
			abort.abort();
			if (dwell) clearTimeout(dwell.timer);
			dwell = undefined;
			unsubscribe?.();
			if (typeof document !== 'undefined') {
				document.removeEventListener('visibilitychange', onVisibility);
			}
		},
	};
}

/** Runs a store of the host, which may also throw at once. */
const attempt = <T>(run: () => Promise<T>): Promise<T> => Promise.resolve().then(run);

/** Without a document (tests, a worker) the slide counts as visible. */
const visible = (): boolean =>
	typeof document === 'undefined' || document.visibilityState !== 'hidden';

const hasId = (comment: PptxComment, id: string): boolean =>
	comment.id === id || !!comment.replies?.some((reply) => hasId(reply, id));

const versionOf = (comment: PptxComment): string | undefined => {
	const key = commentReadKey(comment);
	return key === undefined ? undefined : commentVersionKeys(key, comment.text).version;
};

/** The comments that have a key, each followed by its replies. */
function flatten(comments: readonly PptxComment[]): Entry[] {
	return comments.flatMap((comment) => {
		const key = commentReadKey(comment);
		const replies = flatten(comment.replies ?? []);
		if (key === undefined) return replies;
		return [{ comment, key, ...commentVersionKeys(key, comment.text) }, ...replies];
	});
}
