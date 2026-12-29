/**
 * Which slides of a shared presentation others changed since the person at the screen saw them,
 * for every binding: the thumbnail marks, Review > Mark All as Read and Show Changes.
 *
 * As PowerPoint does, this is kept per person and outside the file: nothing here changes the
 * presentation or its history. Only this small part is in a viewer's first download; the session
 * that does the work loads once the page is in a room.
 *
 * @module render/controller/slide-changes-controller
 */
import type { CommentReadStateProvider, ResolvedCommentReadState } from 'ooxml-core/embedding';
import type { PptxSlide } from 'ooxml-core/pptx';
import type { SlideChangePart } from 'ooxml-core/pptx/editor/render/collaboration-slide-changes';

import { onSharedSlideRoomsChange, sharedSlideRooms } from '../shared-slide-rooms';
import type { SlideChangesSession } from './slide-changes-session';
import { createControllerStore, type PptxController } from './controller';

/** A slide with changes this person has not seen. */
export interface SlideChange {
	readonly id: string;
	/** Its place in the viewer's slides, from 0. */
	readonly index: number;
	/** The slide was not there when the person last looked. */
	readonly isNew: boolean;
	/** What differs; empty for a new slide. */
	readonly parts: readonly SlideChangePart[];
	/** Who made it what it is now, when their editor says so. */
	readonly author?: string | undefined;
}

export interface SlideChangesState {
	readonly count: number;
	/** By the viewer's slide index. */
	readonly changed: readonly boolean[];
	readonly entries: readonly SlideChange[];
}

export interface SlideChangesDeps {
	slides(): readonly PptxSlide[];
	currentSlide(): number;
	/** Whether the current slide is on screen for editing or reading. */
	viewing(): boolean;
	settings(): {
		/** `ResolvedCustomization.slideChanges`. */
		readonly state: ResolvedCommentReadState;
		/** The user's "remember on this device" option. */
		readonly remember: boolean;
	};
}

export interface SlideChangesController extends PptxController<SlideChangesState | undefined> {
	sync(): void;
	/** Mark every slide as seen. Returns whether there was anything to mark. */
	markAllRead(): boolean;
	dispose(): void;
}

/** After the session failed to load (offline), the wait before another try. */
const RETRY_MS = 30_000;

export function createSlideChangesController(deps: SlideChangesDeps): SlideChangesController {
	const store = createControllerStore<SlideChangesState | undefined>(undefined);
	let session: SlideChangesSession | undefined;
	let loading: object | undefined;
	let retryAt = 0;
	let provider: CommentReadStateProvider | undefined;
	let unwatch: (() => void) | undefined;

	const stop = (): void => {
		session?.dispose();
		session = undefined;
		loading = undefined;
		store.set(undefined);
	};

	const load = (): void => {
		if (loading || Date.now() < retryAt) return;
		const own = {};
		loading = own;
		import('./slide-changes-session').then(
			({ createSlideChangesSession }) => {
				if (loading !== own) return;
				session = createSlideChangesSession(deps, store.set);
				session.sync();
			},
			() => {
				// Without it no slide is marked; the deck is untouched.
				if (loading !== own) return;
				loading = undefined;
				retryAt = Date.now() + RETRY_MS;
			},
		);
	};

	const sync = (): void => {
		// A room opens after the viewer's last change, so it says so itself.
		unwatch ??= onSharedSlideRoomsChange(sync);
		const { state } = deps.settings();
		if (!state.enabled) {
			stop();
			return;
		}
		if (state.provider !== provider) {
			stop();
			provider = state.provider;
		}
		if (session) session.sync();
		else if (sharedSlideRooms().length > 0) load();
	};

	return {
		getSnapshot: store.getSnapshot,
		subscribe: store.subscribe,
		sync,
		markAllRead: () => session?.markAllRead() ?? false,
		dispose() {
			unwatch?.();
			unwatch = undefined;
			stop();
		},
	};
}
