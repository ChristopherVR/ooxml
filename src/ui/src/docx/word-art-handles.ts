// The adjustment handles of a selected WordArt's transform in the document, for the Draft surface
// and Print Layout. Loaded with the first one selected.
import { NodeSelection } from 'prosemirror-state';
import type { EditorView } from 'prosemirror-view';
import { lazyModule } from '../lazy-module';

const withHandles = lazyModule(() => import('./word-art-handles-mount'));

const selectedNode = ({ state: { selection } }: EditorView) =>
	selection instanceof NodeSelection ? selection.node : undefined;

/** Adds the handles of the selected WordArt, if it has any, to `overlay`, placed over its box. */
export function mountWordArtHandles(view: EditorView, overlay: HTMLElement): void {
	const node = selectedNode(view);
	if (!String(node?.attrs.textBoxContent).includes('"warp"')) return;
	void withHandles(({ showWordArtHandles }) => {
		if (overlay.isConnected && !view.isDestroyed && selectedNode(view) === node)
			showWordArtHandles(view, overlay);
	});
}
