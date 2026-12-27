// @vitest-environment jsdom
import { describe, expect, it, vi } from 'vitest';
import type { DocumentModel } from 'ooxml-core/docx';
import { createPrintLayoutController } from './print-layout-view';

function model(): DocumentModel {
	return {
		blocks: [{ type: 'paragraph', id: 'p1', runs: [{ text: 'Hello Print Layout' }] }],
		page: {
			width: 300,
			height: 200,
			marginTop: 10,
			marginRight: 10,
			marginBottom: 10,
			marginLeft: 10,
		},
		warnings: [],
	};
}

describe('createPrintLayoutController', () => {
	it('renders the latest input during continuous typing without waiting for a pause', () => {
		vi.useFakeTimers();
		const controller = createPrintLayoutController(document.createElement('div'), () => {});
		try {
			controller.setActive(true);
			controller.scheduleRelayout(model());
			vi.advanceTimersByTime(20);
			const typed = model();
			typed.blocks = [{ type: 'paragraph', id: 'p1', runs: [{ text: 'Latest input' }] }];
			controller.scheduleRelayout(typed);
			vi.advanceTimersByTime(20);
			expect(controller.layoutVersion()).toBe(1);
			expect(controller.element.textContent).toContain('Latest input');
		} finally {
			controller.disconnect();
			vi.useRealTimers();
		}
	});

	it('draws a waiting edit at once when a key needs the lines, and only once', () => {
		vi.useFakeTimers();
		const controller = createPrintLayoutController(document.createElement('div'), () => {});
		try {
			controller.setActive(true);
			controller.relayoutNow(model());
			controller.settle();
			expect(controller.layoutVersion()).toBe(1);
			const typed = model();
			typed.blocks = [{ type: 'paragraph', id: 'p1', runs: [{ text: 'Typed last' }] }];
			controller.scheduleRelayout(typed);
			expect(controller.element.textContent).not.toContain('Typed last');
			controller.settle();
			expect(controller.element.textContent).toContain('Typed last');
			vi.runAllTimers();
			expect(controller.layoutVersion()).toBe(2);
		} finally {
			controller.disconnect();
			vi.useRealTimers();
		}
	});

	it('draws an edit that is still waiting when one story closes and the next one opens', () => {
		vi.useFakeTimers();
		const controller = createPrintLayoutController(document.createElement('div'), () => {});
		try {
			controller.setActive(true);
			controller.relayoutNow(model());
			controller.holdLayout(true, 0);
			const typed = model();
			typed.blocks = [{ type: 'paragraph', id: 'p1', runs: [{ text: 'Typed last' }] }];
			controller.scheduleRelayout(typed);
			controller.holdLayout(false);
			controller.holdLayout(true, 0);
			expect(controller.element.textContent).toContain('Typed last');
			// The edit does not come a second time.
			const version = controller.layoutVersion();
			vi.runAllTimers();
			controller.holdLayout(false);
			expect(controller.element.textContent).toContain('Typed last');
			expect(controller.layoutVersion()).toBeLessThanOrEqual(version + 1);
		} finally {
			controller.disconnect();
			vi.useRealTimers();
		}
	});

	it('starts inactive with no page status until a relayout runs', () => {
		const scrollContainer = document.createElement('div');
		const controller = createPrintLayoutController(scrollContainer, () => {});
		expect(controller.element.hidden).toBe(true);
		expect(controller.pageStatus()).toBeNull();
		controller.disconnect();
	});

	it('mounts a reopened document before the existing selection layer', () => {
		const controller = createPrintLayoutController(document.createElement('div'), () => {});
		controller.relayoutNow(model());
		const oldPage = controller.pageElements()[0]!;
		const overlay = document.createElement('div');
		controller.element.append(overlay);

		controller.reset();
		controller.relayoutNow(model());

		expect(controller.element.firstElementChild).toBe(controller.pageElements()[0]?.parentElement);
		expect(controller.element.lastElementChild).toBe(overlay);
		expect(controller.element.contains(oldPage)).toBe(false);
	});

	it('keeps existing page shells while rendering changed pages and removing surplus pages', () => {
		const controller = createPrintLayoutController(document.createElement('div'), () => {});
		const original = model();
		original.blocks = [
			...original.blocks,
			{ type: 'paragraph', id: 'p2', pageBreakBefore: true, runs: [{ text: 'Second sheet' }] },
		];
		try {
			controller.relayoutNow(original);
			const [first, second] = controller.pageElements();
			expect(second?.textContent).toContain('Second sheet');
			const updated = { ...original, blocks: model().blocks };
			updated.blocks = [{ type: 'paragraph', id: 'p1', runs: [{ text: 'Updated first sheet' }] }];
			controller.relayoutNow(updated);
			expect(controller.pageElements()).toEqual([first]);
			expect(controller.pageElements()[0]).toBe(first);
			expect(first?.textContent).toContain('Updated first sheet');
			expect(controller.element.contains(second!)).toBe(false);
		} finally {
			controller.disconnect();
		}
	});

	it('shows revision decorations in All Markup and joins deleted marks in No Markup', () => {
		const deleted = { kind: 'delete' as const, author: 'Author', id: '1' };
		const inserted = { kind: 'insert' as const, author: 'Author', id: '2' };
		const input = model();
		input.blocks = [
			{
				type: 'paragraph',
				id: 'p1',
				markRevision: deleted,
				runs: [{ text: 'Remove', revision: deleted }],
			},
			{
				type: 'paragraph',
				id: 'p2',
				markRevision: deleted,
				runs: [{ text: 'Keep ', revision: inserted }],
			},
			{ type: 'paragraph', id: 'p3', runs: [{ text: 'this' }] },
			{ type: 'paragraph', id: 'p4', runs: [{ text: 'Editable' }] },
		];
		let mode: 'all' | 'final' = 'all';
		const controller = createPrintLayoutController(
			document.createElement('div'),
			() => {},
			undefined,
			undefined,
			() => mode,
		);
		try {
			controller.relayoutNow(input);
			const revised = controller.element.querySelectorAll<HTMLElement>(
				'.dve-print-line-revised > span',
			);
			expect(revised[0]?.style.textDecorationLine).toBe('line-through');
			expect(revised[1]?.style.textDecorationLine).toBe('underline');
			expect(revised[0]?.style.color).toBe(revised[1]?.style.color);
			expect(revised[0]?.style.color).not.toBe('');
			mode = 'final';
			controller.relayoutNow(input);
			expect(
				[...controller.element.querySelectorAll('.dve-print-line')].map((line) => line.textContent),
			).toEqual(['Keep this', 'Editable']);
			const joined = controller.element.querySelector('[data-read-only="true"] span')!;
			expect(controller.resolveClick(joined, 0)).toBeNull();
			const unjoined = controller.element.querySelector('[data-block-id="p4"] span')!;
			expect(controller.resolveClick(unjoined, 0)).toMatchObject({ blockId: 'p4' });
		} finally {
			controller.disconnect();
		}
	});

	it('debounces scheduleRelayout and produces a paginated render', () => {
		vi.useFakeTimers();
		try {
			const scrollContainer = document.createElement('div');
			document.body.append(scrollContainer);
			const controller = createPrintLayoutController(scrollContainer, () => {});
			controller.setActive(true);
			controller.scheduleRelayout(model());
			controller.scheduleRelayout(model()); // a second call within the debounce window should not double-render
			expect(controller.element.querySelectorAll('.dve-print-page')).toHaveLength(0);
			vi.runAllTimers();
			expect(controller.element.querySelectorAll('.dve-print-page').length).toBeGreaterThan(0);
			expect(controller.pageStatus()?.total).toBeGreaterThan(0);
			controller.disconnect();
			scrollContainer.remove();
		} finally {
			vi.useRealTimers();
		}
	});

	it('relayoutNow lays out at once and cancels the pending debounced layout', () => {
		vi.useFakeTimers();
		try {
			const controller = createPrintLayoutController(document.createElement('div'), () => {});
			controller.setActive(true);
			controller.scheduleRelayout(model());
			controller.relayoutNow(model());
			expect(controller.layoutVersion()).toBe(1);
			vi.runAllTimers();
			expect(controller.layoutVersion()).toBe(1);
			controller.disconnect();
		} finally {
			vi.useRealTimers();
		}
	});

	it('invokes the cursor callback with a blockId/offset when a rendered line is clicked', () => {
		vi.useFakeTimers();
		try {
			const scrollContainer = document.createElement('div');
			document.body.append(scrollContainer);
			const onRequestCursor = vi.fn();
			const controller = createPrintLayoutController(scrollContainer, onRequestCursor);
			controller.scheduleRelayout(model());
			vi.runAllTimers();
			const line = controller.element.querySelector('.dve-print-line') as HTMLElement;
			document.body.append(controller.element);
			line.dispatchEvent(new MouseEvent('click', { bubbles: true, clientX: 0 }));
			expect(onRequestCursor).toHaveBeenCalledWith('p1', expect.any(Number));
			controller.disconnect();
			scrollContainer.remove();
		} finally {
			vi.useRealTimers();
		}
	});

	it('shows its pages while printing from the draft view, then hides them again', () => {
		// Outside Print Layout the controller is hidden and the print stylesheet hides the draft
		// surface, so Print from the draft view printed blank pages.
		const controller = createPrintLayoutController(document.createElement('div'), () => {});
		document.body.append(controller.element);
		const shownWhilePrinting: boolean[] = [];
		const print = vi.spyOn(window, 'print').mockImplementation(() => {
			shownWhilePrinting.push(!controller.element.hidden);
		});
		try {
			expect(controller.element.hidden).toBe(true);
			controller.print(model(), () => {});
			expect(print).toHaveBeenCalledTimes(1);
			expect(shownWhilePrinting).toEqual([true]);
			expect(controller.element.querySelectorAll('.dve-print-page').length).toBeGreaterThan(0);
			expect(controller.element.hidden).toBe(true);
		} finally {
			print.mockRestore();
			controller.disconnect();
			controller.element.remove();
		}
	});

	it('hides its pages again when printing from the draft view throws', () => {
		const controller = createPrintLayoutController(document.createElement('div'), () => {});
		const shownWhilePrinting: boolean[] = [];
		const print = vi.spyOn(window, 'print').mockImplementation(() => {
			shownWhilePrinting.push(!controller.element.hidden);
			throw new Error('print blocked');
		});
		try {
			expect(() => controller.print(model(), () => {})).toThrow('print blocked');
			expect(shownWhilePrinting).toEqual([true]);
			expect(controller.element.hidden).toBe(true);
		} finally {
			print.mockRestore();
			controller.disconnect();
		}
	});

	it('keeps its pages shown after printing from Print Layout', () => {
		const controller = createPrintLayoutController(document.createElement('div'), () => {});
		const shownWhilePrinting: boolean[] = [];
		const print = vi.spyOn(window, 'print').mockImplementation(() => {
			shownWhilePrinting.push(!controller.element.hidden);
		});
		try {
			controller.setActive(true);
			controller.print(model(), () => {});
			expect(shownWhilePrinting).toEqual([true]);
			expect(controller.element.hidden).toBe(false);
		} finally {
			print.mockRestore();
			controller.disconnect();
		}
	});
});
