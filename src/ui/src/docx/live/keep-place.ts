// A change by others above what the user reads or types makes the document longer or shorter there.
// This keeps that text where it is on screen, and does not go to the caret if the user is
// somewhere else. Browsers do that themselves in part: not at the top, nor for pages drawn anew.
import type { Node as ProseMirrorNode } from 'prosemirror-model';
import type { Mapping } from 'prosemirror-transform';
import type { EditorCore } from '../editor-core';

const LINE = '.dve-print-line[data-block-id]';

/** The line of the caret if it is on screen, else the first one that is. */
function visibleLine(core: EditorCore, canvas: HTMLElement): HTMLElement | undefined {
	const frame = canvas.getBoundingClientRect();
	const { $head } = core.view!.state.selection;
	const id = String($head.parent.attrs.id);
	let first: HTMLElement | undefined;
	for (const page of core.shell.printLayout!.pageElements()) {
		const sheet = page.getBoundingClientRect();
		if (sheet.bottom <= frame.top || sheet.top >= frame.bottom) continue;
		for (const line of page.querySelectorAll<HTMLElement>(LINE)) {
			if (line.closest('[data-repeated="true"]')) continue;
			const { top, bottom } = line.getBoundingClientRect();
			if (top < frame.top || bottom > frame.bottom) continue;
			if (line.dataset.blockId === id && holds(line, $head.parentOffset)) return line;
			first ??= line;
		}
	}
	return first;
}

const holds = ({ dataset }: HTMLElement, offset: number): boolean =>
	Number(dataset.sourceStart) <= offset && offset <= Number(dataset.sourceEnd);

function placeOf(doc: ProseMirrorNode, { dataset }: HTMLElement): number | undefined {
	let place: number | undefined;
	doc.descendants((node, pos) => {
		if (place === undefined && node.isTextblock && String(node.attrs.id) === dataset.blockId)
			place = pos + 1 + Math.min(Number(dataset.sourceStart) || 0, node.content.size);
		return place === undefined && !node.isTextblock;
	});
	return place;
}

/** The caret if it is on screen, else the first text that is. */
function visiblePlace({ view }: EditorCore, canvas: HTMLElement): number | undefined {
	const frame = canvas.getBoundingClientRect();
	const { head } = view!.state.selection;
	const { top, bottom } = view!.coordsAtPos(head);
	if (top >= frame.top && bottom <= frame.bottom) return head;
	const left = view!.dom.getBoundingClientRect().left + frame.width / 4;
	for (let y = frame.top + 4; y < frame.bottom; y += 24) {
		const found = view!.posAtCoords({ left, top: y });
		if (found) return found.pos;
	}
	return undefined;
}

/** Call it before a change by others is shown, and what it returns right after, with its mapping. */
export function keepPlace(core: EditorCore): (mapping: Mapping) => void {
	const { canvas, printLayout, printEditing } = core.shell;
	const { viewMode } = core.pages;
	const relayout = () => {
		core.pages.relayout(true);
		printEditing?.settled();
	};
	// Nothing is drawn, or pages are turned instead of scrolled.
	if (!canvas?.clientHeight || viewMode === 'read') return relayout;
	if (viewMode !== 'print' || !printLayout) {
		const place = visiblePlace(core, canvas);
		if (place === undefined) return () => {};
		const { top } = core.view!.coordsAtPos(place);
		return (mapping) => {
			canvas.scrollTop += core.view!.coordsAtPos(mapping.map(place, 1)).top - top;
		};
	}
	const line = visibleLine(core, canvas);
	const place = line && placeOf(core.view!.state.doc, line);
	const top = line?.getBoundingClientRect().top ?? 0;
	return (mapping) => {
		relayout();
		if (place === undefined) return;
		const $place = core.view!.state.doc.resolve(mapping.map(place, 1));
		const id = String($place.parent.attrs.id);
		printLayout.ensureBlock(id, $place.parentOffset);
		for (const now of printLayout.element.querySelectorAll<HTMLElement>(LINE)) {
			if (now.dataset.blockId !== id || !holds(now, $place.parentOffset)) continue;
			canvas.scrollTop += now.getBoundingClientRect().top - top;
			return;
		}
	};
}
