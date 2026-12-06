import type { EditorView } from 'prosemirror-view';
import { bookmarkRanges } from './bookmark-commands';
import {
	applyWordLink,
	removeWordLink,
	wordLinkRangeAt,
	isNavigableHref,
	type LinkTarget,
} from 'ooxml-core/docx/ui';

export type { LinkTarget } from 'ooxml-core/docx/ui';
export const linkRangeAt = (view: EditorView, pos: number) => wordLinkRangeAt(view.state, pos);

export function linkAtSelection(view: EditorView): LinkTarget | undefined {
	const range = linkRangeAt(view, view.state.selection.from);
	if (!range) return undefined;
	const { href, anchor, tooltip } = range.mark.attrs;
	return {
		...(href ? { href } : {}),
		...(anchor ? { anchor } : {}),
		...(tooltip ? { tooltip } : {}),
	};
}

export function applyLink(view: EditorView, target: LinkTarget, displayText?: string): boolean {
	return applyWordLink(target, displayText)(view.state, view.dispatch, view);
}

export function removeLink(view: EditorView): boolean {
	return removeWordLink(view.state, view.dispatch, view);
}

/** Scrolls to the paragraph where bookmark `name` starts; returns whether one was found. */
export function goToBookmark(view: EditorView, name: string): boolean {
	const range = bookmarkRanges(view.state.doc).find((item) => item.name === name);
	if (!range) return false;
	const dom = view.nodeDOM(view.state.doc.resolve(range.from).before());
	if (dom instanceof HTMLElement) dom.scrollIntoView({ block: 'center' });
	return true;
}

/** Bookmark names in document order, for the "Place in this document" list. */
export function bookmarkNames(view: EditorView): string[] {
	return bookmarkRanges(view.state.doc)
		.map((range) => range.name)
		.filter((name) => !name.startsWith('_'));
}

/**
 * Follows the link at `pos` like Word's Ctrl+Click: web and mail links open in a new tab,
 * internal links scroll to their bookmark. Returns whether a link was followed.
 */
export function followLinkAt(view: EditorView, pos: number): boolean {
	const range = linkRangeAt(view, pos);
	if (!range) return false;
	const { href, anchor } = range.mark.attrs;
	if (isNavigableHref(href)) {
		window.open(href, '_blank', 'noopener,noreferrer');
		return true;
	}
	return anchor ? goToBookmark(view, String(anchor)) : false;
}
