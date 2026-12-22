// The adjustment handles of a selected WordArt's transform in the document, for the Draft surface
// and Print Layout. Loaded with the first one selected.
import type { Node as ProseMirrorNode } from 'prosemirror-model';
import { NodeSelection } from 'prosemirror-state';
import type { EditorView } from 'prosemirror-view';
import { lazyModule } from '../lazy-module';
import { dispatchDocumentError } from './editor-host';

const withHandles = lazyModule(() => import('./word-art-handles-mount'));

/** WordArt whose handles could not be loaded: said once, not with every redraw of its frame. */
const reported = new WeakSet<ProseMirrorNode>();

const selectedNode = ({ state: { selection } }: EditorView) =>
	selection instanceof NodeSelection ? selection.node : undefined;

/** Adds the handles of the selected WordArt, if it has any, to `overlay`, placed over its box. */
export function mountWordArtHandles(view: EditorView, overlay: HTMLElement): void {
	const node = selectedNode(view);
	if (!node || !String(node.attrs.textBoxContent).includes('"warp"')) return;
	void withHandles(
		({ showWordArtHandles }) => {
			if (overlay.isConnected && !view.isDestroyed && selectedNode(view) === node)
				showWordArtHandles(view, overlay);
		},
		(cause) => {
			const root = view.dom.getRootNode();
			if (reported.has(node) || !(root instanceof ShadowRoot)) return;
			reported.add(node);
			dispatchDocumentError(root.host as HTMLElement, cause);
		},
	);
}
