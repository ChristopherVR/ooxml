import { Fragment, Slice, type Node as ProseMirrorNode } from 'prosemirror-model';
import { Plugin, PluginKey, TextSelection } from 'prosemirror-state';
import { ReplaceStep } from 'prosemirror-transform';
import { BOOKMARK_ANCHORS } from './bookmark-anchors';

export const paragraphDropKey = new PluginKey('dveParagraphDrop');

/**
 * The blocks of a dragged slice that starts in a paragraph and ends with a paragraph mark. Such a
 * slice has one more child: the start, without text, of the paragraph after the mark.
 */
function blocksWithMark(slice: Slice): readonly ProseMirrorNode[] | undefined {
	let { content, openStart, openEnd } = slice;
	// A drag within one table cell comes with the table, row and cell around it.
	while (content.childCount === 1 && openStart > 1 && openEnd > 1) {
		content = content.firstChild!.content;
		openStart--;
		openEnd--;
	}
	if (openStart !== 1 || content.childCount < 2 || content.firstChild!.type.name !== 'paragraph')
		return undefined;
	// The paragraph after the mark can be the first of a table.
	let after = content.lastChild!;
	for (let depth = openEnd; depth > 1; depth--) {
		if (after.childCount !== 1) return undefined;
		after = after.firstChild!;
	}
	if (openEnd < 1 || after.type.name !== 'paragraph' || after.content.size) return undefined;
	return content.content.slice(0, -1);
}

/**
 * Drops text dragged together with its paragraph mark. By itself the editor joins the text after
 * the drop to the start of the paragraph that followed the mark, and gives it the formatting of that
 * one. In Word it keeps its own: at the start of a paragraph what is dropped goes before it as
 * paragraphs of its own, elsewhere it splits the paragraph there.
 *
 * Every change is a plain replacement, which Track Changes and the bookmarks follow. So where the
 * drop splits a paragraph, its first half keeps its formatting; Word gives that half the formatting
 * of the first mark dropped.
 */
export function paragraphDropPlugin(): Plugin {
	return new Plugin({
		key: paragraphDropKey,
		props: {
			handleDrop(view, event, slice, moved) {
				const blocks = view.dragging ? blocksWithMark(slice) : undefined;
				const at = blocks && view.posAtCoords({ left: event.clientX, top: event.clientY })?.pos;
				if (!blocks || at === undefined) return false;
				const { from, to } = view.state.selection;
				// Dropped on itself, it stays where it is.
				if (moved && at >= from && at <= to) return true;
				const { tr } = view.state;
				if (moved) tr.deleteSelection();
				const $pos = tr.doc.resolve(tr.mapping.map(at));
				const { parent: target, parentOffset } = $pos;
				if (target.type.name !== 'paragraph') return false;
				const start = parentOffset ? $pos.pos : $pos.before();
				const rest = target.type.create({
					...target.attrs,
					bookmarks: [],
					[BOOKMARK_ANCHORS]: null,
				});
				const inserted = parentOffset
					? new Slice(Fragment.from([...blocks, rest]), 1, 1)
					: new Slice(Fragment.from(blocks), 0, 0);
				if (tr.maybeStep(new ReplaceStep(start, start, inserted)).failed) return false;
				tr.setSelection(
					TextSelection.between(tr.doc.resolve(start), tr.doc.resolve(start + inserted.size)),
				);
				view.focus();
				view.dispatch(tr.setMeta('uiEvent', 'drop'));
				return true;
			},
		},
	});
}
