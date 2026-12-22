// @vitest-environment happy-dom
import { afterEach, beforeEach, expect, it, vi } from 'vitest';

import { createStageRedrawHold } from './stage-redraw-hold';

beforeEach(() => {
	vi.useFakeTimers();
});
afterEach(() => {
	vi.useRealTimers();
	document.body.replaceChildren();
});

function setup() {
	const container = document.createElement('div');
	const stageWrap = document.createElement('div');
	const toolbar = document.createElement('div');
	container.append(stageWrap, toolbar);
	document.body.append(container);
	const redraw = vi.fn();
	const hold = createStageRedrawHold({ container, getStageWrap: () => stageWrap, redraw });
	const press = (target: HTMLElement) =>
		target.dispatchEvent(new Event('pointerdown', { bubbles: true }));
	return { stageWrap, toolbar, redraw, hold, press };
}

it('redraws at once when the stage is not in use', () => {
	const { hold, redraw, press, toolbar } = setup();
	press(toolbar);
	hold.request();
	expect(redraw).toHaveBeenCalledOnce();
	hold.destroy();
});

it('leaves the shape in place between the presses of a double-click', () => {
	const { hold, redraw, press, stageWrap } = setup();
	press(stageWrap);
	hold.request();
	vi.advanceTimersByTime(300);
	press(stageWrap);
	vi.advanceTimersByTime(400);
	expect(redraw).not.toHaveBeenCalled();
	vi.advanceTimersByTime(300);
	expect(redraw).toHaveBeenCalledOnce();
	hold.destroy();
});

it('waits for an editor inside a shape, and redraws once', () => {
	const { hold, redraw, stageWrap } = setup();
	const editor = document.createElement('textarea');
	stageWrap.append(editor);
	editor.focus();
	hold.request();
	hold.request();
	vi.advanceTimersByTime(5_000);
	expect(redraw).not.toHaveBeenCalled();
	editor.remove();
	vi.advanceTimersByTime(1_000);
	expect(redraw).toHaveBeenCalledOnce();
	hold.destroy();
});

it('drops a waiting redraw with the viewer', () => {
	const { hold, redraw, press, stageWrap } = setup();
	press(stageWrap);
	hold.request();
	hold.destroy();
	vi.advanceTimersByTime(5_000);
	expect(redraw).not.toHaveBeenCalled();
});
