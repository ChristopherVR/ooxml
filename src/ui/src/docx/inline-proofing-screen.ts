import type { Node as ProseMirrorNode } from 'prosemirror-model';
import type { EditorView } from 'prosemirror-view';
import type { EditorCore } from './editor-core';

type Places = readonly (readonly [ProseMirrorNode, number])[];

/** The first of `items` that ends below `top`; they stand one under the other. */
function firstBelow(count: number, bottom: (index: number) => number | undefined, top: number) {
	let low = 0;
	let high = count;
	while (low < high) {
		const middle = (low + high) >> 1;
		if ((bottom(middle) ?? Infinity) > top) high = middle;
		else low = middle + 1;
	}
	return low < count ? low : 0;
}

/** The index of the paragraph at the top of the screen. */
export function firstOnScreen(core: EditorCore, view: EditorView, places: Places): number {
	const { canvas, printLayout } = core.shell;
	if (!canvas || view !== core.view) return 0;
	const top = Math.max(0, canvas.getBoundingClientRect().top);
	if (core.pages.viewMode === 'print' && printLayout) {
		const below = (element: Element) => element.getBoundingClientRect().bottom > top;
		const pages = [...printLayout.element.querySelectorAll('.dve-print-page')];
		const lines = pages
			.find(below)
			?.querySelectorAll<HTMLElement>('.dve-print-line[data-block-id]');
		const id = [...(lines ?? [])].find(below)?.dataset.blockId;
		return Math.max(
			0,
			places.findIndex(([node]) => String(node.attrs.id) === id),
		);
	}
	return firstBelow(
		places.length,
		(index) => {
			const dom = view.nodeDOM(places[index]![1] - 1);
			return dom instanceof Element ? dom.getBoundingClientRect().bottom : undefined;
		},
		top,
	);
}
