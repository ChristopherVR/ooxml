import { afterEach, expect, it, vi } from 'vitest';
import type { ChartFormatPaneHost } from './chart-format-pane';
import { chartFormatPaneSlot } from './chart-format-pane-slot';

// The first download fails, as it does offline; the next one succeeds.
const { createPane } = vi.hoisted(() => ({ createPane: vi.fn() }));
vi.mock(import('./chart-format-pane'), () => ({ createChartFormatPane: createPane }));

afterEach(() => document.body.replaceChildren());

it('reports a pane that cannot load and loads it when it is opened again', async () => {
	const open = vi.fn();
	const element = document.createElement('div');
	createPane
		.mockImplementationOnce(() => {
			throw new Error('offline');
		})
		.mockReturnValue({ element, isOpen: true, open, close: vi.fn(), refresh: vi.fn() });
	const report = vi.fn();
	const slot = chartFormatPaneSlot({} as ChartFormatPaneHost, report);
	document.body.append(slot.element);

	slot.open(undefined as never);
	await vi.waitFor(() => expect(report).toHaveBeenCalledOnce());
	expect(slot.isOpen).toBe(false);

	slot.open(undefined as never);
	await vi.waitFor(() => expect(open).toHaveBeenCalledOnce());
	expect(report).toHaveBeenCalledOnce();
	expect(document.body.firstElementChild).toBe(element);
});
