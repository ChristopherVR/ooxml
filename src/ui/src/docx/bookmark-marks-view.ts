// Word's Show bookmarks (File > Options > Advanced): grey brackets around each bookmark and an
// I-beam where an empty one sits. The marks are always in the editor and drawn only while the
// paper has `data-show-bookmarks`; Word's hidden bookmarks (`_Toc`, `_Ref`...) get none, as in
// Word. They are not part of the document and are never printed or exported.
import { AttrStep } from 'prosemirror-transform';
import { Plugin, PluginKey } from 'prosemirror-state';
import type { Node as ProseMirrorNode } from 'prosemirror-model';
import { Decoration, DecorationSet } from 'prosemirror-view';
import { BOOKMARK_ANCHORS } from './bookmark-anchors';
import { bookmarkRanges } from './bookmark-commands';

export const bookmarkMarksKey = new PluginKey<DecorationSet>('docx-bookmark-marks');

function mark(kind: 'start' | 'end' | 'point', name: string): () => HTMLElement {
	return () => {
		const span = document.createElement('span');
		span.className = `dve-bookmark-mark dve-bookmark-${kind}`;
		span.dataset.bookmark = name;
		span.setAttribute('aria-hidden', 'true');
		span.contentEditable = 'false';
		return span;
	};
}

function marks(doc: ProseMirrorNode): DecorationSet {
	const decorations: Decoration[] = [];
	for (const { name, from, to } of bookmarkRanges(doc)) {
		if (name.startsWith('_')) continue;
		// Each mark stays before text typed at it, as the bookmark's edges do.
		const options = { side: -1, ignoreSelection: true, key: `bookmark-${name}` };
		if (from === to)
			decorations.push(
				Decoration.widget(from, mark('point', name), { ...options, key: `${options.key}-point` }),
			);
		else
			decorations.push(
				Decoration.widget(from, mark('start', name), { ...options, key: `${options.key}-start` }),
				Decoration.widget(to, mark('end', name), { ...options, key: `${options.key}-end` }),
			);
	}
	return DecorationSet.create(doc, decorations);
}

const changesBookmarks = (step: unknown) =>
	step instanceof AttrStep && (step.attr === BOOKMARK_ANCHORS || step.attr === 'bookmarks');

/** Draws each bookmark's brackets (shown by `data-show-bookmarks` on the paper). */
export function bookmarkMarksPlugin(): Plugin<DecorationSet> {
	return new Plugin<DecorationSet>({
		key: bookmarkMarksKey,
		state: {
			init: (_, state) => marks(state.doc),
			apply(tr, set, _old, state) {
				if (!tr.docChanged) return set;
				return tr.steps.some(changesBookmarks) ? marks(state.doc) : set.map(tr.mapping, tr.doc);
			},
		},
		props: { decorations: (state) => bookmarkMarksKey.getState(state) },
	});
}
