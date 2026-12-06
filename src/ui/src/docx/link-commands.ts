import type { EditorView } from 'prosemirror-view';
import { bookmarkRanges } from './bookmark-commands';
import {
	applyWordLink,
	fieldLinkAt,
	hyperlinkInstruction,
	removeWordLink,
	setFieldInstruction,
	unlinkFields,
	wordLinkRangeAt,
	isNavigableHref,
	type LinkTarget,
} from 'ooxml-core/docx/ui';

export type { LinkTarget } from 'ooxml-core/docx/ui';
export const linkRangeAt = (view: EditorView, pos: number) => wordLinkRangeAt(view.state, pos);

/** The HYPERLINK field (or REF with `\h`) at the selection, when no `w:hyperlink` is there. */
const fieldLinkAtSelection = (view: EditorView) =>
	linkRangeAt(view, view.state.selection.from)
		? undefined
		: fieldLinkAt(view.state.doc, view.state.selection.from);

export function linkAtSelection(view: EditorView): LinkTarget | undefined {
	const range = linkRangeAt(view, view.state.selection.from);
	const { href, anchor, tooltip } = range?.mark.attrs ?? fieldLinkAtSelection(view)?.link ?? {};
	if (!href && !anchor) return undefined;
	return {
		...(href ? { href } : {}),
		...(anchor ? { anchor } : {}),
		...(tooltip ? { tooltip } : {}),
	};
}

/**
 * Edit Hyperlink: a link made by a HYPERLINK field keeps its field and takes the new target in
 * its instruction, as Word's dialog does; any other link or selection takes a `w:hyperlink`.
 */
export function applyLink(view: EditorView, target: LinkTarget, displayText?: string): boolean {
	const field =
		view.editable && view.state.selection.empty ? fieldLinkAtSelection(view) : undefined;
	if (field && /^\s*HYPERLINK\b/i.test(field.field.instr) && (target.href || target.anchor)) {
		if (target.href && !isNavigableHref(target.href))
			throw new Error('Links must start with http://, https://, mailto:, tel: or ftp://.');
		const tr = view.state.tr;
		if (!setFieldInstruction(tr, field.field, hyperlinkInstruction(target))) return false;
		view.dispatch(tr.scrollIntoView());
		return true;
	}
	return applyWordLink(target, displayText)(view.state, view.dispatch, view);
}

/** Remove Hyperlink; a field's link is removed with its field, its text kept (Word's unlink). */
export function removeLink(view: EditorView): boolean {
	const field =
		view.editable && view.state.selection.empty ? fieldLinkAtSelection(view) : undefined;
	if (field) {
		const tr = view.state.tr;
		if (!unlinkFields(tr, [field.field])) return false;
		view.dispatch(tr.scrollIntoView());
		return true;
	}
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
	const { href, anchor } = range?.mark.attrs ?? fieldLinkAt(view.state.doc, pos)?.link ?? {};
	if (isNavigableHref(href)) {
		window.open(href, '_blank', 'noopener,noreferrer');
		return true;
	}
	return anchor ? goToBookmark(view, String(anchor)) : false;
}
