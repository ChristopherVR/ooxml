import { printKeyboardNavigation } from './print-keyboard-navigation';
import { followLinkAt } from './link-commands';
import { createPrintDragScroll } from './print-drag-scroll';
import { MatchSelection } from './match-selection';
import { PrintEditingIndex } from './print-editing-index';
import { inlineObjectAt, selectInlineObject } from './print-inline-object';
import { glyphRect, caretRect } from './print-editing-geometry';
import { affinityOnLine, lineForCaret, type CaretAffinity } from './print-caret-affinity';
import type { EditorView } from 'prosemirror-view';
import { NodeSelection, TextSelection } from 'prosemirror-state';
import { flashRects } from './print-reveal';
import type { ShadedRange } from './field-shading';

/** Where an overlay box goes, in viewport pixels. */
type Box = Pick<DOMRect, 'left' | 'top' | 'width' | 'height'>;

/** The smallest box holding every one of `rects`. */
function unionBox(rects: readonly DOMRect[]): Box {
	const left = Math.min(...rects.map((rect) => rect.left));
	const top = Math.min(...rects.map((rect) => rect.top));
	const right = Math.max(...rects.map((rect) => rect.right));
	const bottom = Math.max(...rects.map((rect) => rect.bottom));
	return { left, top, width: right - left, height: bottom - top };
}

/** The table on the page that a line is in, not one inside its cells. */
function outerTable(line: Element): Element | undefined {
	let table: Element | undefined;
	for (
		let at = line.closest('.dve-print-table');
		at;
		at = at.parentElement!.closest('.dve-print-table')
	)
		table = at;
	return table;
}

export interface PrintEditingBridge {
	setActive(active: boolean): void;
	refresh(): void;
	destroy(): void;
	select(blockId: string, offset: number, extend?: boolean, affinity?: CaretAffinity): boolean;
	/** Place the caret on the line nearest a viewport point (the gutter beside the pages). */
	selectNearest(clientX: number, clientY: number): boolean;
	/** Scrolls the range `from..to` into view and highlights it a moment; false when no page shows it. */
	reveal(from: number, to: number): boolean;
	/** The document changed without this user: the next drawing does not scroll to the caret. */
	settled(): void;
}

/** Keep native ProseMirror input, composition, clipboard and history behind the page projection. */
export function createPrintEditingBridge(
	pages: HTMLElement,
	paper: HTMLElement,
	getView: () => EditorView | undefined,
	resolveHit: (target: Element, clientX: number) => { blockId: string; offset: number } | null,
	scrollContainer: HTMLElement = pages.parentElement ?? pages,
	ensureBlock?: (id: string, offset: number) => void,
	/**
	 * Ranges to shade on the pages for as long as they are returned (editable content controls,
	 * fields, a host's decorations), each box with the range's class and CSS part, in order.
	 */
	shadedRanges?: () => readonly ShadedRange[],
	/** Draws edits that the pages do not show yet, before a key goes by their lines. */
	settle?: () => void,
): PrintEditingBridge {
	let active = false;
	let destroyed = false;
	const listeners = new AbortController();
	const index = new PrintEditingIndex(pages);
	const dragScroll = createPrintDragScroll(scrollContainer, extendAt);
	let nativeX = 0;
	let nativeY = 0;
	let dragging = false;
	// The drag already scrolled to the pointer; releasing it must not scroll again.
	let skipScroll = false;
	let previousDoc: EditorView['state']['doc'] | undefined;
	let previousHead = -1;
	// Affinity belongs to one selection head; any other head (typing, programmatic) is downstream.
	let affinity: CaretAffinity = 'downstream';
	let affinityHead = -1;
	const overlay = document.createElement('div');
	overlay.className = 'dve-print-selection-layer';
	overlay.setAttribute('aria-hidden', 'true');
	let frame: number | undefined;

	function position(blockId: string, offset: number): number | undefined {
		const view = getView();
		if (!view || view.isDestroyed || destroyed) return undefined;
		index.update(view.state.doc);
		return index.position(blockId, offset);
	}

	function createBox(rect: Box, parent: DOMRect, scale: number, caret = false): HTMLElement {
		const element = document.createElement('div');
		element.className = caret ? 'dve-print-caret' : 'dve-print-selection';
		// The outer pages container is zoomed. Convert viewport rectangles back to its CSS coordinates.
		Object.assign(element.style, {
			left: `${(rect.left - parent.left) / (scale || 1)}px`,
			top: `${(rect.top - parent.top) / (scale || 1)}px`,
			width: `${caret ? 1 : rect.width / (scale || 1)}px`,
			height: `${rect.height / (scale || 1)}px`,
		});
		return element;
	}

	function draw(): void {
		frame = undefined;
		overlay.replaceChildren();
		if (destroyed || !active || pages.hidden) return;
		const view = getView();
		if (!view || view.isDestroyed) return;
		if (!overlay.isConnected) pages.append(overlay);
		if (!view.dom.hasAttribute('tabindex')) {
			view.dom.tabIndex = 0;
			view.dom.dataset.printTabstop = 'true';
		}
		const { from, to, head, empty } = view.state.selection;
		const { $head } = view.state.selection;
		if ($head.parent.type.name === 'paragraph')
			ensureBlock?.(String($head.parent.attrs.id), $head.parentOffset);
		let caret: DOMRect | undefined;
		const selectionRects: DOMRect[] = [];
		index.update(view.state.doc);
		for (const { id, start, end } of index.between(from, to)) {
			if (head < start || head > end) continue;
			const offset = head - start;
			const line = lineForCaret(
				index.block(id),
				offset,
				head === affinityHead ? affinity : 'downstream',
			);
			if (line) caret = caretRect(line, offset);
		}
		if (view.state.selection instanceof MatchSelection)
			for (const { $from, $to } of view.state.selection.ranges)
				selectionRects.push(...rangeRects($from.pos, $to.pos));
		else if (!empty) selectionRects.push(...rangeRects(from, to));
		const shadedRects = (shadedRanges?.() ?? []).flatMap((range) =>
			shadedBoxes(range).map((rect) => ({ rect, range })),
		);
		const showCaret = Boolean(
			caret && view.hasFocus() && !(view.state.selection instanceof NodeSelection),
		);
		if (selectionRects.length === 0 && shadedRects.length === 0 && !showCaret) return;
		// Measure the pages container once before batching all overlay writes to avoid read/write layout thrashing.
		const parent = pages.getBoundingClientRect();
		const scale = pages.offsetWidth ? parent.width / pages.offsetWidth : 1;
		const batch = document.createDocumentFragment();
		// Before the selection, which paints over the shading.
		for (const { rect, range } of shadedRects) {
			const box = createBox(rect, parent, scale);
			box.className = range.className;
			if (range.part) box.setAttribute('part', range.part);
			batch.append(box);
		}
		for (const rect of selectionRects) {
			batch.append(createBox(rect, parent, scale, false));
		}
		// A selected object (a floating picture) shows its own frame instead of a caret.
		let marker: HTMLElement | undefined;
		if (showCaret && caret) {
			marker = createBox(caret, parent, scale, true);
			if (!empty) {
				marker.style.background = 'transparent';
				marker.style.animation = 'none';
			}
			batch.append(marker);
		}
		overlay.append(batch);
		if (marker && caret) {
			const settle = skipScroll;
			skipScroll = false;
			// While a Draw tool is on, ink edits change the document without moving the view (the
			// editor keeps focus, so Ctrl+Z still undoes them).
			if (
				!dragging &&
				!settle &&
				!view.composing &&
				!scrollContainer.classList.contains('dve-inking') &&
				(previousDoc !== view.state.doc || previousHead !== head)
			)
				marker.scrollIntoView?.({ block: 'nearest', inline: 'nearest' });
			previousDoc = view.state.doc;
			previousHead = head;
			// Candidate windows follow the native contenteditable caret, even though its text is invisible.
			// Do not move the input DOM during composition: browsers own that text until composition ends.
			if (!view.composing) {
				try {
					const source = view.coordsAtPos(head);
					const inputScale = paper.offsetWidth
						? paper.getBoundingClientRect().width / paper.offsetWidth
						: 1;
					nativeX += (caret.left - source.left) / (inputScale || 1);
					nativeY += (caret.top - source.top) / (inputScale || 1);
					paper.style.translate = `${nativeX}px ${nativeY}px`;
				} catch {
					/* Missing layout geometry only suppresses native caret anchoring. */
				}
			}
		}
	}

	/** The glyph boxes of the range `from..to` on the pages in the DOM. */
	function rangeRects(from: number, to: number): DOMRect[] {
		return rangeLines(from, to).flatMap((line) => line.rects);
	}

	/** The lines the range `from..to` touches on the pages in the DOM, each with its glyph boxes. */
	function rangeLines(from: number, to: number): { line: HTMLElement; rects: DOMRect[] }[] {
		const lines: { line: HTMLElement; rects: DOMRect[] }[] = [];
		for (const { id, start, end } of index.between(from, to)) {
			if (from > end || to < start) continue;
			for (const line of index.block(id)) {
				const a = Math.max(from - start, Number(line.dataset.sourceStart));
				const b = Math.min(to - start, Number(line.dataset.sourceEnd));
				if (b <= a) continue;
				const rects: DOMRect[] = [];
				for (const fragment of line.querySelectorAll<HTMLElement>('[data-source-start]')) {
					const low = Math.max(a, Number(fragment.dataset.sourceStart));
					const high = Math.min(b, Number(fragment.dataset.sourceEnd));
					if (high > low) rects.push(glyphRect(fragment, low, high));
				}
				if (rects.length) lines.push({ line, rects });
			}
		}
		return lines;
	}

	/**
	 * A shaded range's boxes: one per line, from its first glyph to its last; or, for a `block`
	 * range, one over all its lines from the left to the right edge of their text area, split where
	 * the lines move to another column or page. The lines of a table's cells count with the lines
	 * around the table, so a block range over a table is one box, not one per cell; it is then as
	 * wide as the table too, which can stand out of the text area by its cell margins.
	 */
	function shadedBoxes(range: ShadedRange): Box[] {
		const lines = rangeLines(range.from, range.to);
		if (range.box !== 'block') return lines.map(({ rects }) => unionBox(rects));
		const boxes: Box[] = [];
		const outside = lines.some(({ line }) => !line.closest('.dve-print-table'));
		let area: { column: Element | null; rects: DOMRect[] } | undefined;
		for (const { line } of lines) {
			const column = line.closest('.dve-print-column') ?? line.closest('.dve-print-page');
			const rects = [line.getBoundingClientRect()];
			const table = outside ? outerTable(line) : undefined;
			if (table) {
				const { left, width } = table.getBoundingClientRect();
				rects.push(new DOMRect(left, rects[0]!.top, width, rects[0]!.height));
			}
			if (area?.column === column) area.rects.push(...rects);
			else {
				if (area) boxes.push(unionBox(area.rects));
				area = { column, rects };
			}
		}
		if (area) boxes.push(unionBox(area.rects));
		return boxes;
	}

	function currentHead(): number {
		return getView()?.state.selection.head ?? -1;
	}

	function refresh() {
		if (destroyed) return;
		if (frame !== undefined) cancelAnimationFrame(frame);
		frame = requestAnimationFrame(draw);
	}
	function select(
		blockId: string,
		offset: number,
		extend = false,
		side: CaretAffinity = 'downstream',
	): boolean {
		const view = getView(),
			target = position(blockId, offset);
		if (!view || target === undefined) return false;
		view.dispatch(
			view.state.tr.setSelection(
				TextSelection.create(view.state.doc, extend ? view.state.selection.anchor : target, target),
			),
		);
		affinity = side;
		affinityHead = view.state.selection.head;
		if (!view.dom.hasAttribute('tabindex')) {
			view.dom.tabIndex = 0;
			view.dom.dataset.printTabstop = 'true';
		}
		view.focus();
		refresh();
		return true;
	}
	/**
	 * Resolve a pointer to a text position. A pointer over a line uses it directly; anywhere else on
	 * the pages (margins, the gap between paragraphs, blank space below the text) falls back to the
	 * nearest line, the way Word places the caret.
	 */
	function hit(event: PointerEvent) {
		const found = locate(event);
		if (!found) return undefined;
		return { ...found.target, affinity: sideOf(found.line, found.target) };
	}
	function sideOf(line: HTMLElement, target: { blockId: string; offset: number }): CaretAffinity {
		return affinityOnLine(line, target.offset, index.block(target.blockId));
	}
	function locate(event: PointerEvent) {
		const root = pages.getRootNode() as Document | ShadowRoot;
		const target = root.elementFromPoint?.(event.clientX, event.clientY);
		const line = target?.closest<HTMLElement>('.dve-print-line[data-block-id]');
		const view = getView();
		if (!view || view.isDestroyed) return undefined;
		index.update(view.state.doc);
		if (line && pages.contains(line) && (index.has(line) || !line.closest('[data-merge-origin]'))) {
			const resolved = resolveHit(target!, event.clientX);
			return resolved ? { line, target: resolved } : undefined;
		}
		const origin = event.target instanceof Element ? event.target : target;
		if (origin?.closest('button, a, input, textarea, select, [contenteditable="true"]'))
			return undefined;
		const cell = origin?.closest<HTMLElement>('.dve-print-cell') ?? undefined;
		const owner = cell?.dataset.mergeOrigin;
		if (owner && !index.mergeLines(owner).length && index.position(owner, 0) !== undefined) {
			ensureBlock?.(owner, 0);
			index.update(view.state.doc);
		}
		const nearest = index.nearest(event.clientX, event.clientY, cell);
		if (!nearest) return undefined;
		const resolved = resolveHit(nearest, event.clientX);
		return resolved ? { line: nearest, target: resolved } : undefined;
	}

	function selectNearest(x: number, y: number): boolean {
		const view = getView();
		if (!active || !view || view.isDestroyed) return false;
		index.update(view.state.doc);
		const line = index.nearest(x, y);
		const target = line && resolveHit(line, x);
		if (!line || !target) return false;
		return select(target.blockId, target.offset, false, sideOf(line, target));
	}

	/**
	 * A right click moves the caret there, or selects the picture there, as Word does, unless it
	 * lands inside the selection.
	 */
	function placeForMenu(event: PointerEvent) {
		if (event.target instanceof Element && event.target.closest('[data-read-only="true"]')) return;
		const view = getView();
		if (!view || view.isDestroyed) return;
		const { from, to, empty } = view.state.selection;
		const object = inlineObjectAt(view, event.target, position);
		if (object !== undefined) {
			if (empty || object < from || object >= to) selectInlineObject(view, event.target, position);
			refresh();
			return;
		}
		const target = hit(event);
		if (!target) return;
		const at = position(target.blockId, target.offset);
		if (at === undefined || (!empty && at >= from && at <= to)) return;
		select(target.blockId, target.offset, false, target.affinity);
	}

	function extendAt(x: number, y: number) {
		const view = getView();
		if (!view || view.isDestroyed) return;
		index.update(view.state.doc);
		const root = pages.getRootNode() as Document | ShadowRoot;
		const cell = root.elementFromPoint?.(x, y)?.closest<HTMLElement>('.dve-print-cell');
		const line = index.nearest(x, y, cell && pages.contains(cell) ? cell : undefined);
		if (!line) return;
		const target = resolveHit(line, x);
		if (!target) return;
		select(target.blockId, target.offset, true, sideOf(line, target));
	}
	function move(event: PointerEvent) {
		if (!dragging) return;
		extendAt(event.clientX, event.clientY);
		dragScroll.update(event.clientX, event.clientY);
	}

	function up() {
		if (dragging) skipScroll = true;
		dragging = false;
		dragScroll.stop();
		window.removeEventListener('pointermove', move);
		window.removeEventListener('pointerup', up);
		window.removeEventListener('pointercancel', up);
		window.removeEventListener('blur', up);
	}
	pages.addEventListener(
		'pointerdown',
		(event) => {
			if (active && event.button === 2) return placeForMenu(event);
			if (!active || event.button !== 0) return;
			if (event.target instanceof Element && event.target.closest('[data-read-only="true"]')) {
				getView()?.dom.blur();
				return;
			}
			const view = getView();
			if (view && selectInlineObject(view, event.target, position)) {
				event.preventDefault();
				refresh();
				return;
			}
			const target = hit(event);
			// Ctrl+Click follows a link, a HYPERLINK field's included, as on the editing surface.
			const at = target ? position(target.blockId, target.offset) : undefined;
			if (view && at !== undefined && (event.ctrlKey || event.metaKey) && followLinkAt(view, at)) {
				event.preventDefault();
				return;
			}
			if (!target || !select(target.blockId, target.offset, event.shiftKey, target.affinity))
				return;
			event.preventDefault();
			dragging = true;
			window.addEventListener('pointermove', move);
			window.addEventListener('pointerup', up);
			window.addEventListener('pointercancel', up);
			window.addEventListener('blur', up);
			dragScroll.update(event.clientX, event.clientY);
		},
		{ signal: listeners.signal },
	);
	paper.addEventListener(
		'keydown',
		printKeyboardNavigation({
			active: () => active,
			getView,
			index,
			position,
			select,
			resolveHit,
			scrollContainer,
			affinity: () => (currentHead() === affinityHead ? affinity : 'downstream'),
			settle,
		}),
		{ capture: true, signal: listeners.signal },
	);
	pages.addEventListener(
		'dblclick',
		(event) => {
			if (!active || !(event.target instanceof Element)) return;
			const target = resolveHit(event.target, event.clientX);
			const view = getView();
			const pos = target ? position(target.blockId, target.offset) : undefined;
			if (!view || pos === undefined) return;
			const resolved = view.state.doc.resolve(pos);
			const text = resolved.parent.textBetween(0, resolved.parent.content.size, '', '\ufffc');
			const word = [...new Intl.Segmenter(undefined, { granularity: 'word' }).segment(text)].find(
				(part) =>
					part.isWordLike &&
					resolved.parentOffset >= part.index &&
					resolved.parentOffset <= part.index + part.segment.length,
			);
			if (!word) return;
			view.dispatch(
				view.state.tr.setSelection(
					TextSelection.create(
						view.state.doc,
						resolved.start() + word.index,
						resolved.start() + word.index + word.segment.length,
					),
				),
			);
			view.focus();
			refresh();
			event.preventDefault();
		},
		{ signal: listeners.signal },
	);
	paper.addEventListener('focusin', refresh, { signal: listeners.signal });
	paper.addEventListener('focusout', refresh, { signal: listeners.signal });
	paper.addEventListener('compositionend', refresh, { signal: listeners.signal });
	// Zoom and a wider window move the pages under what is drawn over them.
	const resized =
		typeof ResizeObserver === 'undefined' ? undefined : new ResizeObserver(() => refresh());
	resized?.observe(pages);
	return {
		setActive(value) {
			if (destroyed) return;
			active = value;
			paper.classList.toggle('dve-print-input', value);
			if (!value) {
				up();
				paper.style.translate = '';
				nativeX = 0;
				nativeY = 0;
				overlay.remove();
				const view = getView();
				if (view?.dom.dataset.printTabstop) {
					view.dom.removeAttribute('tabindex');
					delete view.dom.dataset.printTabstop;
				}
			}
			refresh();
		},
		destroy() {
			if (destroyed) return;
			this.setActive(false);
			destroyed = true;
			if (frame !== undefined) cancelAnimationFrame(frame);
			frame = undefined;
			up();
			listeners.abort();
			resized?.disconnect();
			index.clear();
			dragScroll.destroy();
			previousDoc = undefined;
		},
		refresh,
		select,
		selectNearest,
		settled() {
			previousDoc = getView()?.state.doc;
			previousHead = getView()?.state.selection.head ?? -1;
		},
		reveal(from, to) {
			const view = getView();
			if (destroyed || !active || !view || view.isDestroyed) return false;
			index.update(view.state.doc);
			const [first] = index.between(from, to);
			// The page that holds the start may not be in the DOM yet: lay it out first.
			if (first) ensureBlock?.(first.id, Math.max(0, from - first.start));
			index.update(view.state.doc);
			return flashRects(pages, rangeRects(from, to));
		},
	};
}
