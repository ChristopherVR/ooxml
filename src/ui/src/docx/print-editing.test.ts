// @vitest-environment jsdom
import { afterEach, describe, expect, it, vi } from 'vitest';
import { Schema } from 'prosemirror-model';
import { EditorState, TextSelection } from 'prosemirror-state';
import { EditorView } from 'prosemirror-view';
import { createPrintEditingBridge } from './print-editing';
import type { ShadedRange } from './field-shading';
const schema = new Schema({
	nodes: {
		doc: { content: 'paragraph+' },
		paragraph: { content: 'text*', attrs: { id: { default: null } }, toDOM: () => ['p', 0] },
		text: {},
	},
});
afterEach(() => {
	vi.restoreAllMocks();
	vi.useRealTimers();
	document.body.replaceChildren();
});
function setup(count = 1, shaded?: () => ShadedRange[], settle?: (line: HTMLElement) => void) {
	vi.useFakeTimers();
	const paper = document.createElement('div'),
		pages = document.createElement('div');
	document.body.append(paper, pages);
	pages.innerHTML = `<div class="dve-print-page" data-page-index="0">${Array.from({ length: count }, (_, index) => `<div class="dve-print-line" data-block-id="${index ? 'body' + index : 'body'}" data-source-start="0" data-source-end="4"><span data-source-start="0" data-source-end="4">Text</span></div>`).join('')}</div>`;
	const line = pages.querySelector<HTMLElement>('.dve-print-line')!,
		span = line.querySelector('span')!;
	vi.spyOn(line, 'getBoundingClientRect').mockReturnValue(new DOMRect(100, 20, 80, 20));
	vi.spyOn(span, 'getBoundingClientRect').mockReturnValue(new DOMRect(100, 20, 40, 20));
	const view = new EditorView(paper, {
		state: EditorState.create({
			doc: schema.node(
				'doc',
				null,
				Array.from({ length: count }, (_, index) =>
					schema.node('paragraph', { id: index ? 'body' + index : 'body' }, schema.text('Text')),
				),
			),
		}),
	});
	vi.spyOn(view, 'coordsAtPos').mockReturnValue({ left: 100, right: 100, top: 20, bottom: 40 });
	vi.spyOn(view, 'hasFocus').mockReturnValue(true);
	const bridge = createPrintEditingBridge(
		pages,
		paper,
		() => view,
		(target) => ({
			blockId: target.closest<HTMLElement>('.dve-print-line')!.dataset.blockId!,
			offset: 1,
		}),
		undefined,
		undefined,
		shaded,
		() => settle?.(line),
	);
	bridge.setActive(true);
	return { bridge, paper, pages, view };
}
describe('ProseMirror print input bridge', () => {
	it('draws one block box over a table and the lines around it, not one per cell', () => {
		vi.useFakeTimers();
		const paper = document.createElement('div'),
			pages = document.createElement('div');
		document.body.append(paper, pages);
		// In one column: Start, a 2x2 table indented past the column's left edge, then End.
		const ids = ['start', 'a1', 'b1', 'a2', 'b2', 'end'];
		const line = (id: string) =>
			`<div class="dve-print-line" data-block-id="${id}" data-source-start="0" data-source-end="2"><span data-source-start="0" data-source-end="2">${id.slice(0, 2)}</span></div>`;
		pages.innerHTML = `<div class="dve-print-page"><div class="dve-print-column">${line('start')}<div class="dve-print-table">${ids
			.slice(1, 5)
			.map((id) => `<div class="dve-print-cell">${line(id)}</div>`)
			.join('')}</div>${line('end')}</div></div>`;
		// Start and End span the column, 100 to 400; the cells are 90 to 240 and 240 to 390, and the
		// table stands out by its cell margins, 83 to 397.
		const rects: Record<string, DOMRect> = {
			start: new DOMRect(100, 20, 300, 20),
			a1: new DOMRect(90, 40, 150, 20),
			b1: new DOMRect(240, 40, 150, 20),
			a2: new DOMRect(90, 60, 150, 20),
			b2: new DOMRect(240, 60, 150, 20),
			end: new DOMRect(100, 80, 300, 20),
		};
		for (const element of pages.querySelectorAll<HTMLElement>('.dve-print-line')) {
			const rect = rects[element.dataset.blockId!]!;
			vi.spyOn(element, 'getBoundingClientRect').mockReturnValue(rect);
			vi.spyOn(element.querySelector('span')!, 'getBoundingClientRect').mockReturnValue(
				new DOMRect(rect.left + 5, rect.top, 20, rect.height),
			);
		}
		vi.spyOn(pages.querySelector('.dve-print-table')!, 'getBoundingClientRect').mockReturnValue(
			new DOMRect(83, 40, 314, 40),
		);
		const view = new EditorView(paper, {
			state: EditorState.create({
				doc: schema.node(
					'doc',
					null,
					ids.map((id) => schema.node('paragraph', { id }, schema.text(id.slice(0, 2)))),
				),
			}),
		});
		vi.spyOn(view, 'hasFocus').mockReturnValue(false);
		const bridge = createPrintEditingBridge(
			pages,
			paper,
			() => view,
			() => null,
			undefined,
			undefined,
			() => [{ from: 0, to: view.state.doc.content.size, className: 'block', box: 'block' }],
		);
		bridge.setActive(true);
		vi.advanceTimersByTime(20);
		const boxes = [...pages.querySelectorAll<HTMLElement>('.block')].map((box) => [
			box.style.left,
			box.style.top,
			box.style.width,
			box.style.height,
		]);
		expect(boxes).toEqual([['83px', '20px', '317px', '80px']]);
		bridge.destroy();
		view.destroy();
	});
	it('draws one shaded box per line, or one block box over the lines', () => {
		vi.useFakeTimers();
		const paper = document.createElement('div'),
			pages = document.createElement('div');
		document.body.append(paper, pages);
		// "Two words here" on two lines: two fragments on the first, one on the second.
		pages.innerHTML = `<div class="dve-print-page"><div class="dve-print-line" data-block-id="p" data-source-start="0" data-source-end="9"><span data-source-start="0" data-source-end="4">Two </span><span data-source-start="4" data-source-end="9">words</span></div><div class="dve-print-line" data-block-id="p" data-source-start="9" data-source-end="14"><span data-source-start="9" data-source-end="14"> here</span></div></div>`;
		const [first, second] = pages.querySelectorAll<HTMLElement>('.dve-print-line');
		const [two, words, here] = pages.querySelectorAll<HTMLElement>('span');
		vi.spyOn(first!, 'getBoundingClientRect').mockReturnValue(new DOMRect(100, 20, 300, 20));
		vi.spyOn(second!, 'getBoundingClientRect').mockReturnValue(new DOMRect(100, 40, 300, 20));
		vi.spyOn(two!, 'getBoundingClientRect').mockReturnValue(new DOMRect(110, 20, 40, 20));
		vi.spyOn(words!, 'getBoundingClientRect').mockReturnValue(new DOMRect(150, 22, 50, 16));
		vi.spyOn(here!, 'getBoundingClientRect').mockReturnValue(new DOMRect(110, 40, 50, 20));
		const view = new EditorView(paper, {
			state: EditorState.create({
				doc: schema.node('doc', null, [
					schema.node('paragraph', { id: 'p' }, schema.text('Two words here')),
				]),
			}),
		});
		vi.spyOn(view, 'hasFocus').mockReturnValue(false);
		let ranges: ShadedRange[] = [{ from: 1, to: 15, className: 'inline' }];
		const bridge = createPrintEditingBridge(
			pages,
			paper,
			() => view,
			() => null,
			undefined,
			undefined,
			() => ranges,
		);
		bridge.setActive(true);
		vi.advanceTimersByTime(20);
		const boxes = (name: string) =>
			[...pages.querySelectorAll<HTMLElement>(`.${name}`)].map((box) => [
				box.style.left,
				box.style.top,
				box.style.width,
				box.style.height,
			]);
		expect(boxes('inline')).toEqual([
			['110px', '20px', '90px', '20px'],
			['110px', '40px', '50px', '20px'],
		]);
		ranges = [{ from: 1, to: 15, className: 'block', box: 'block' }];
		bridge.refresh();
		vi.advanceTimersByTime(20);
		expect(boxes('block')).toEqual([['100px', '20px', '300px', '40px']]);
		bridge.destroy();
		view.destroy();
	});
	it('shades the ranges it is given on every draw, under the selection, without the focus', () => {
		let ranges: ShadedRange[] = [{ from: 2, to: 4, className: 'dve-print-editable-control' }];
		const { bridge, pages, view } = setup(1, () => ranges);
		vi.spyOn(view, 'hasFocus').mockReturnValue(false);
		bridge.refresh();
		vi.advanceTimersByTime(20);
		const boxes = () => pages.querySelectorAll<HTMLElement>('.dve-print-editable-control');
		expect(boxes()).toHaveLength(1);
		expect(boxes()[0]!.style.width).toBe('20px');
		view.dispatch(view.state.tr.setSelection(TextSelection.create(view.state.doc, 1, 3)));
		bridge.refresh();
		vi.advanceTimersByTime(20);
		const layer = pages.querySelector('.dve-print-selection-layer')!;
		expect(layer.firstElementChild!.className).toBe('dve-print-editable-control');
		expect(layer.lastElementChild!.className).toBe('dve-print-selection');
		// Each box takes its range's class, and its part when it has one.
		ranges = [{ from: 2, to: 4, className: 'dve-print-decoration to-check', part: 'to-check' }];
		bridge.refresh();
		vi.advanceTimersByTime(20);
		const decoration = pages.querySelector<HTMLElement>('.dve-print-decoration.to-check')!;
		expect(decoration.getAttribute('part')).toBe('to-check');
		expect(boxes()).toHaveLength(0);
		ranges = [];
		bridge.refresh();
		vi.advanceTimersByTime(20);
		expect(boxes()).toHaveLength(0);
		bridge.destroy();
		view.destroy();
	});
	it('reveals a range with a highlight that goes by itself, the selection kept', () => {
		const { bridge, pages, view } = setup(1);
		const scroll = vi.fn();
		Object.defineProperty(HTMLElement.prototype, 'scrollIntoView', {
			value: scroll,
			configurable: true,
		});
		try {
			const selection = view.state.selection.toJSON();
			expect(bridge.reveal(2, 4)).toBe(true);
			expect(pages.querySelectorAll('.dve-print-reveal-layer .dve-print-reveal')).toHaveLength(1);
			expect(scroll).toHaveBeenCalledOnce();
			expect(view.state.selection.toJSON()).toEqual(selection);
			vi.advanceTimersByTime(1600);
			expect(pages.querySelector('.dve-print-reveal-layer')).toBeNull();
			expect(bridge.reveal(20, 30)).toBe(false);
		} finally {
			delete (HTMLElement.prototype as { scrollIntoView?: unknown }).scrollIntoView;
		}
		bridge.destroy();
		view.destroy();
	});
	it('selects the nearest line for a point in the gutter beside the pages', () => {
		const { bridge, view } = setup(1);
		expect(bridge.selectNearest(5, 300)).toBe(true);
		expect(view.state.selection.head).toBe(2);
		bridge.setActive(false);
		expect(bridge.selectNearest(5, 300)).toBe(false);
		bridge.destroy();
		view.destroy();
	});
	it('places the caret on the nearest line when the pointer is off any text', () => {
		const { bridge, pages, view } = setup(1);
		const event = new MouseEvent('pointerdown', {
			bubbles: true,
			cancelable: true,
			button: 0,
			clientX: 400,
			clientY: 300,
		});
		pages.querySelector('.dve-print-page')!.dispatchEvent(event);
		expect(event.defaultPrevented).toBe(true);
		expect(view.state.selection.head).toBe(2);
		bridge.destroy();
		view.destroy();
	});

	it('moves the caret on a right click outside the selection and keeps a selection it hits', () => {
		const { bridge, pages, view } = setup(1);
		const rightClick = () =>
			pages.querySelector('.dve-print-page')!.dispatchEvent(
				new MouseEvent('pointerdown', {
					bubbles: true,
					cancelable: true,
					button: 2,
					clientX: 400,
					clientY: 300,
				}),
			);
		rightClick();
		expect(view.state.selection.head).toBe(2);
		view.dispatch(view.state.tr.setSelection(TextSelection.create(view.state.doc, 1, 4)));
		rightClick();
		expect([view.state.selection.from, view.state.selection.to]).toEqual([1, 4]);
		bridge.destroy();
		view.destroy();
	});

	it('uses the existing editor selection and rejects unknown stories', () => {
		const { bridge, view } = setup();
		expect(bridge.select('body', 2)).toBe(true);
		expect(view.state.selection.head).toBe(3);
		expect(bridge.select('footnote', 0)).toBe(false);
		expect(view.state.selection.head).toBe(3);
		bridge.destroy();
		view.destroy();
	});
	it('projects selected source ranges and restores the continuous surface', () => {
		const { bridge, paper, pages, view } = setup();
		view.dispatch(view.state.tr.setSelection(TextSelection.create(view.state.doc, 2, 4)));
		bridge.refresh();
		vi.advanceTimersByTime(20);
		expect(pages.querySelector<HTMLElement>('.dve-print-selection')!.style.width).toBe('20px');
		expect(paper.classList.contains('dve-print-input')).toBe(true);
		bridge.setActive(false);
		vi.advanceTimersByTime(20);
		expect(paper.classList.contains('dve-print-input')).toBe(false);
		expect(pages.querySelector('.dve-print-selection-layer')).toBeNull();
		expect(view.state.doc.textContent).toBe('Text');
		bridge.destroy();
		view.destroy();
	});
	it('does not relocate native input while the browser owns a composition', () => {
		const { bridge, paper, view } = setup();
		Object.defineProperty(view, 'composing', { get: () => true });
		bridge.select('body', 2);
		vi.advanceTimersByTime(20);
		expect(paper.style.translate).toBe('');
		bridge.destroy();
		view.destroy();
	});
	it('indexes a thousand paragraphs once across caret moves and invalidates edited document positions', () => {
		const { bridge, paper, pages, view } = setup(1000);
		const scan = vi.spyOn(view.state.doc, 'descendants');
		const query = vi.spyOn(pages, 'querySelectorAll');
		for (let i = 0; i < 200; i++) expect(bridge.select('body999', i % 4)).toBe(true);
		bridge.refresh();
		vi.advanceTimersByTime(20);
		expect(scan).toHaveBeenCalledTimes(1);
		expect(query).toHaveBeenCalledTimes(1);
		view.dispatch(view.state.tr.insertText('XX', 1));
		const nextScan = vi.spyOn(view.state.doc, 'descendants');
		expect(bridge.select('body999', 2)).toBe(true);
		expect(view.state.selection.head).toBe(5999);
		paper.dispatchEvent(
			new KeyboardEvent('keydown', { key: 'ArrowUp', bubbles: true, cancelable: true }),
		);
		expect(view.state.selection.head).toBe(5992);
		expect(nextScan).toHaveBeenCalledTimes(1);
		expect(query).toHaveBeenCalledTimes(1);
		bridge.destroy();
		view.destroy();
	});
	it('takes End to the end of text that the pages do not show yet', () => {
		const { bridge, paper, view } = setup(1, undefined, (line) => {
			for (const drawn of [line, line.querySelector('span')!]) drawn.dataset.sourceEnd = '6';
		});
		view.dispatch(view.state.tr.insertText('XX', 1));
		paper.dispatchEvent(
			new KeyboardEvent('keydown', { key: 'End', bubbles: true, cancelable: true }),
		);
		expect(view.state.selection.head).toBe(7);
		bridge.destroy();
		view.destroy();
	});
	it('disposes native input and global drag listeners before pending drawing can run', () => {
		const { bridge, paper, pages, view } = setup();
		const line = pages.querySelector('.dve-print-line')!;
		Object.defineProperty(document, 'elementFromPoint', { configurable: true, value: () => line });
		const add = vi.spyOn(window, 'addEventListener'),
			remove = vi.spyOn(window, 'removeEventListener');
		const cancel = vi.spyOn(globalThis, 'cancelAnimationFrame');
		pages.dispatchEvent(
			new MouseEvent('pointerdown', { button: 0, bubbles: true, cancelable: true }),
		);
		expect(add).toHaveBeenCalledWith('pointermove', expect.any(Function));
		const dispatch = vi.spyOn(view, 'dispatch');
		bridge.destroy();
		bridge.destroy();
		expect(remove).toHaveBeenCalledWith('pointermove', expect.any(Function));
		expect(remove).toHaveBeenCalledWith('pointerup', expect.any(Function));
		expect(remove).toHaveBeenCalledWith('pointercancel', expect.any(Function));
		expect(cancel).toHaveBeenCalled();
		window.dispatchEvent(new MouseEvent('pointermove', { bubbles: true }));
		pages.dispatchEvent(new MouseEvent('pointerdown', { button: 0, bubbles: true }));
		paper.dispatchEvent(new KeyboardEvent('keydown', { key: 'End', bubbles: true }));
		bridge.refresh();
		bridge.setActive(true);
		expect(bridge.select('body', 2)).toBe(false);
		vi.advanceTimersByTime(20);
		expect(dispatch).not.toHaveBeenCalled();
		expect(paper.classList.contains('dve-print-input')).toBe(false);
		expect(pages.querySelector('.dve-print-selection-layer')).toBeNull();
		delete (document as unknown as { elementFromPoint?: unknown }).elementFromPoint;
		view.destroy();
	});
});
