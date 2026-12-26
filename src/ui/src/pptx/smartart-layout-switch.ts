/**
 * The one SmartArt layout switch every binding runs, from the inspector and from the ribbon.
 *
 * A layout comes from the built-in layout library, a download made on first use. Until it is here
 * only a simplified layout could be written, so a pick waits for it: a line in the viewer says so,
 * the last pick for a diagram wins, and what is written is worked out from the diagram as it is
 * when the library arrives, so an edit made meanwhile stays. Deleting the diagram, changing the
 * slide, closing the deck and Undo each take the pick back, and a download that fails is reported
 * and changes nothing.
 *
 * @module smartart-layout-switch
 */
import type { PptxElement } from 'ooxml-core/pptx';
import { findElementPath } from 'ooxml-core/pptx/editor/render/group-drill';

import { loadForCommand } from './on-demand-loader';
import type { EditorHistoryController } from './render/controller/history-controller';
import {
	isCurrentSmartArtLayout,
	smartArtLayoutElementPatch,
} from './render/ribbon-galleries/smartart-gallery-patch';
import {
	requireSmartArtBuiltinLayouts,
	smartArtBuiltinLayoutsLoaded,
} from './render/smartart-builtin-layouts';

/** What the switch reads from a viewer and writes to it. Everything is read when it is needed. */
export interface SmartArtLayoutSwitchHost {
	/** The viewer's root: messages mount in it, so they take its theme. */
	root(): Element | null | undefined;
	/** Translates a key; the key itself or nothing when the dictionary misses it. */
	translate: (key: string) => string | undefined;
	/** The slide on screen as it is now, or nothing while it cannot be edited. */
	slide(): { readonly id: string; readonly elements: readonly PptxElement[] } | undefined;
	/** The deck's theme colours, for a diagram that has none of its own yet. */
	themeColorMap(): Readonly<Record<string, string>> | undefined;
	/** Put back the slides of a Design gallery's hover preview, so the edit is not lost with it. */
	endPreview?(): void;
	/** Merge `patch` onto the element as one undo step. */
	commit(elementId: string, patch: Partial<PptxElement>): void;
	/** Undo, and opening another deck, take a waiting pick back ({@link EditorHistoryController.holdPending}). */
	history: Pick<EditorHistoryController<unknown>, 'holdPending'>;
}

export interface SmartArtLayoutSwitch {
	/** Give the diagram `layout`: a layout family, or the id of a built-in layout. */
	switchTo(elementId: string, layout: string): void;
	/** The slides, the slide on screen or the deck's editability changed. */
	refresh(): void;
	/** Take a waiting pick back (the viewer goes away). */
	cancel(): void;
}

interface PendingSwitch {
	slideId: string;
	/** Element id to its last picked layout. */
	picks: Map<string, string>;
	abort: AbortController;
	/** Takes the progress line away and lets Undo go. */
	release: () => void;
}

/** A line at the foot of `root` while a command waits for its download. */
function showProgress(root: Element, text: string): () => void {
	const line = root.ownerDocument.createElement('div');
	line.dataset.pptxCommandProgress = '';
	line.setAttribute('role', 'status');
	line.style.cssText =
		'position:absolute;left:50%;bottom:40px;transform:translateX(-50%);z-index:30;' +
		'max-width:calc(100% - 24px);padding:6px 12px;border-radius:4px;font-size:12px;' +
		'pointer-events:none;color:var(--office-text,#242424);' +
		'background:var(--office-surface,#fff);border:1px solid var(--office-border,#d1d1d1)';
	root.append(line);
	// Filled once it is in the document, so that it is announced.
	line.textContent = text;
	return () => line.remove();
}

export function createSmartArtLayoutSwitch(host: SmartArtLayoutSwitchHost): SmartArtLayoutSwitch {
	let pending: PendingSwitch | undefined;

	const find = (elementId: string) => {
		// Also inside a group.
		const element = findElementPath(host.slide()?.elements ?? [], elementId)?.at(-1);
		return element?.type === 'smartArt' && element.smartArtData ? element : undefined;
	};
	const text = (key: string, fallback: string) => {
		const value = host.translate(key);
		return value && value !== key ? value : fallback;
	};

	const apply = (elementId: string, layout: string) => {
		host.endPreview?.();
		const element = find(elementId);
		const update = element && smartArtLayoutElementPatch(element, layout, host.themeColorMap());
		if (update) host.commit(update.elementId, update.patch);
	};

	const settle = () => {
		const settled = pending;
		pending = undefined;
		settled?.release();
		return settled;
	};
	const cancel = () => settle()?.abort.abort();

	const refresh = () => {
		if (!pending) return;
		if (host.slide()?.id !== pending.slideId) {
			cancel();
			return;
		}
		for (const elementId of pending.picks.keys()) {
			if (!find(elementId)) pending.picks.delete(elementId);
		}
		if (pending.picks.size === 0) cancel();
	};

	const wait = async (slideId: string, elementId: string, layout: string) => {
		const root = host.root() ?? document.body;
		let hide = () => {};
		const letUndoGo = host.history.holdPending(cancel);
		const own: PendingSwitch = {
			slideId,
			picks: new Map([[elementId, layout]]),
			abort: new AbortController(),
			release: () => {
				hide();
				letUndoGo();
			},
		};
		pending = own;
		const load = () => {
			hide = showProgress(
				root,
				text('pptx.smartart.loadingLayouts', 'Loading SmartArt layouts...'),
			);
			// The line goes before the message that the download failed.
			return requireSmartArtBuiltinLayouts().finally(() => hide());
		};
		const library = await loadForCommand(load, {
			host: root,
			title: text('pptx.smartart.switchLayout', 'Switch layout'),
			translate: host.translate,
			signal: own.abort.signal,
		});
		refresh();
		if (pending !== own) return;
		settle();
		if (library) for (const pick of own.picks) apply(...pick);
	};

	return {
		switchTo(elementId, layout) {
			refresh();
			const slide = host.slide();
			const element = find(elementId);
			if (!slide || !element) return;
			if (pending) {
				pending.picks.set(elementId, layout);
			} else if (isCurrentSmartArtLayout(element.smartArtData, layout)) {
				return;
			} else if (smartArtBuiltinLayoutsLoaded()) {
				apply(elementId, layout);
			} else {
				void wait(slide.id, elementId, layout);
			}
		},
		refresh,
		cancel,
	};
}
