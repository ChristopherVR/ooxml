import { describe, expect, it, vi } from 'vitest';

import type { PptxAiBridge } from '../ai/bridge';
import type { RibbonDrawTool } from './ribbon-draw-state';
import { HostSlides } from './host-slides';
import { createDrawingControls, gateHostAiBridge } from './viewer-host-controls';

function drawing(canEdit = true) {
	const state = { tool: 'select' as RibbonDrawTool, color: '#000000', width: 3 };
	const controls = createDrawingControls({
		canEdit: () => canEdit,
		getTool: () => state.tool,
		setTool: (tool) => (state.tool = tool),
		setColor: (color) => (state.color = color),
		setWidth: (width) => (state.width = width),
	});
	return { state, controls };
}

describe('createDrawingControls', () => {
	it('sets the tool, colour and width the way the Draw tab stores them', () => {
		const { state, controls } = drawing();
		controls.setActiveTool('pen');
		controls.setDrawingColor('F80');
		controls.setDrawingWidth(4.6);
		expect(state).toStrictEqual({ tool: 'pen', color: '#ff8800', width: 5 });
		expect(controls.getActiveTool()).toBe('pen');
	});

	it('ignores values the Draw tab cannot produce', () => {
		const { state, controls } = drawing();
		controls.setActiveTool('laser' as RibbonDrawTool);
		controls.setDrawingColor('red');
		controls.setDrawingColor('url(https://example.com/x)');
		controls.setDrawingWidth(Number.NaN);
		expect(state).toStrictEqual({ tool: 'select', color: '#000000', width: 3 });
		controls.setDrawingWidth(-2);
		expect(state.width).toBe(1);
	});

	it('refuses a drawing tool read-only, but always lets the host put the pen down', () => {
		const { state, controls } = drawing(false);
		controls.setActiveTool('pen');
		expect(state.tool).toBe('select');
		state.tool = 'pen';
		controls.setActiveTool('select');
		expect(state.tool).toBe('select');
	});
});

describe('gateHostAiBridge', () => {
	const bridge = () =>
		({
			getSlides: vi.fn(() => []),
			applySlidesUpdate: vi.fn(),
			updateElement: vi.fn(),
			applyTheme: vi.fn(),
			applyDeckData: vi.fn(),
		}) as unknown as PptxAiBridge;
	const writeAll = (target: PptxAiBridge) => {
		target.applySlidesUpdate((slides) => slides, 'a');
		target.updateElement(0, 'x', {});
		target.applyTheme({});
		target.applyDeckData?.((data) => data, 'b');
	};

	it('passes reads through and drops every write while the viewer may not edit', () => {
		const own = bridge();
		let canEdit = false;
		const host = gateHostAiBridge(own, () => canEdit, new HostSlides(() => 1));
		writeAll(host);
		expect(host.getSlides()).toStrictEqual([]);
		for (const write of ['applySlidesUpdate', 'updateElement', 'applyTheme'] as const) {
			expect(own[write]).not.toHaveBeenCalled();
		}
		expect(own.applyDeckData).not.toHaveBeenCalled();

		canEdit = true;
		writeAll(host);
		expect(own.applySlidesUpdate).toHaveBeenCalledOnce();
		expect(own.updateElement).toHaveBeenCalledExactlyOnceWith(0, 'x', {});
		expect(own.applyTheme).toHaveBeenCalledOnce();
		expect(own.applyDeckData).toHaveBeenCalledOnce();
	});

	it('does not claim deck writes for a bridge without them', () => {
		const { applyDeckData: _none, ...slidesOnly } = bridge();
		expect(
			gateHostAiBridge(slidesOnly, () => true, new HostSlides(() => 1)).applyDeckData,
		).toBeUndefined();
	});
});
