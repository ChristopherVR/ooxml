// How a drawing shape looks on the editing surface: its geometry as SVG at its size, placed where its
// wrapping puts it, with a resize handle while selected.
import type { Node as ProseMirrorNode } from 'prosemirror-model';
import { NodeSelection } from 'prosemirror-state';
import type { Decoration, EditorView, NodeView } from 'prosemirror-view';
import type { DocumentModel, ShapeSpec, ThemeCatalog } from 'ooxml-core/docx';
import { createGroupMemberOverlay } from './group-member-overlay';
import { createResizeHandle } from './resize-handle';
import { paintShape } from './story-render';
import { mountWordArtHandles } from './word-art-handles';
import type { PictureMedia } from './picture-paint';

const MIN_SIZE = 4;

function parseSpec(value: unknown): ShapeSpec | undefined {
	if (typeof value !== 'string') return undefined;
	try {
		return JSON.parse(value) as ShapeSpec;
	} catch {
		return undefined;
	}
}

export function shapeNodeView(
	initial: ProseMirrorNode,
	view: EditorView,
	getPos: () => number | undefined,
	theme: () => ThemeCatalog | undefined,
	model: () => DocumentModel | undefined = () => undefined,
	media?: PictureMedia,
	initialDecorations: readonly Decoration[] = [],
): NodeView {
	let node = initial;
	let selected = false;
	const dom = document.createElement('span');
	const holder = document.createElement('span');
	holder.className = 'dve-shape-drawing';
	const handle = createResizeHandle('dve-shape-handle', {
		// Only a size the file can take: a shape the model writes, or a simple text box.
		editable: () =>
			view.editable && Boolean(node.attrs.textBoxEditable || parseSpec(node.attrs.shape)?.editable),
		size: () => ({ width: Number(node.attrs.widthPx), height: Number(node.attrs.heightPx) }),
		min: MIN_SIZE,
		keepRatio: () => false,
		zoomOf: () => dom,
		preview: (width, height) => {
			dom.style.width = `${width}px`;
			dom.style.height = `${height}px`;
		},
		commit: (width, height) => {
			const pos = getPos();
			if (pos === undefined) return;
			view.dispatch(
				view.state.tr.setNodeMarkup(pos, undefined, {
					...node.attrs,
					widthPx: width,
					heightPx: height,
				}),
			);
		},
	});
	// One member of a group, picked by a click inside the selected group.
	const member = createGroupMemberOverlay(view, dom, getPos, () => {
		const { selection } = view.state;
		return selection instanceof NodeSelection && selection.from === getPos();
	});
	const adjust = document.createElement('span');
	adjust.className = 'dve-word-art-adjust';
	dom.append(holder, handle, member.element, adjust);
	dom.contentEditable = 'false';

	const pictureUrl = media && ((part: string, type: string) => media.urlFor(part, type));
	let decorations = initialDecorations;
	/** After the transaction, when the view's state holds this selection. */
	const showAdjust = () =>
		queueMicrotask(() => {
			adjust.replaceChildren();
			const { selection } = view.state;
			if (!selected || view.isDestroyed || parseSpec(node.attrs.shape)?.rotation) return;
			if (selection instanceof NodeSelection && selection.node === node)
				mountWordArtHandles(view, adjust);
		});
	const render = () => {
		paintShape(dom, holder, node, theme(), model(), selected, pictureUrl);
		member.update(node, decorations);
	};
	render();
	// Pictures inside a text box repaint when late bytes replace the cache's URLs.
	const unsubscribe = media?.onChange(render);

	return {
		dom,
		update(next, nextDecorations) {
			if (next.type !== node.type || !next.attrs.shape) return false;
			node = next;
			decorations = nextDecorations;
			render();
			if (selected) showAdjust();
			return true;
		},
		selectNode: () => {
			selected = true;
			dom.classList.add('dve-shape-selected');
			showAdjust();
		},
		deselectNode: () => {
			selected = false;
			dom.classList.remove('dve-shape-selected');
			adjust.replaceChildren();
		},
		// The events of a text box edited in place (`text-box-story.ts`) are its own editor's.
		stopEvent: (event) =>
			event.target === handle ||
			(event.target instanceof Node && adjust.contains(event.target)) ||
			member.owns(event) ||
			(event.target instanceof Element && Boolean(event.target.closest('.dve-text-box-editor'))),
		ignoreMutation: () => true,
		...(unsubscribe ? { destroy: unsubscribe } : {}),
	};
}
