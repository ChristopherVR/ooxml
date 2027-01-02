// @vitest-environment happy-dom
/** Leaving a slide show that has ink: the question about it, and what the answers do. */
import { afterEach, expect, it, vi } from 'vitest';

import { act, renderHook } from '../render.test-support';
import { useAnnotationHandlers } from './useAnnotationHandlers';
import type { UseAnnotationHandlersInput } from './useAnnotationHandlers';

let unmount: (() => void) | undefined;
const original = Object.getOwnPropertyDescriptor(document, 'fullscreenElement');
afterEach(() => {
	unmount?.();
	unmount = undefined;
	if (original) {
		Object.defineProperty(document, 'fullscreenElement', original);
	} else {
		Reflect.deleteProperty(document, 'fullscreenElement');
	}
	Reflect.deleteProperty(document, 'exitFullscreen');
});

function setup(
	more: { hasInk?: boolean; isFullscreen?: boolean; prompts?: boolean; canEdit?: boolean } = {},
) {
	const { hasInk = true, isFullscreen = true, prompts = true, canEdit = true } = more;
	const exitFullscreen = vi.fn(async () => undefined);
	Object.defineProperty(document, 'fullscreenElement', {
		configurable: true,
		get: () => (isFullscreen ? document.body : null),
	});
	Object.defineProperty(document, 'exitFullscreen', { configurable: true, value: exitFullscreen });
	const annotations = {
		hasAnyAnnotations: hasInk,
		allSlideAnnotations: new Map(),
		clearAllAnnotations: vi.fn(),
	};
	const setMode = vi.fn();
	const hook = renderHook(useAnnotationHandlers, {
		mode: 'present',
		presentation: {},
		annotations,
		history: { markDirty: vi.fn() },
		setMode,
		setSlides: vi.fn(),
		promptKeepInkAnnotations: prompts,
		canEdit,
	} as unknown as UseAnnotationHandlersInput);
	unmount = hook.unmount;
	return { hook, exitFullscreen, annotations, setMode };
}

it('leaves full screen to ask about the ink, and stays in the show until the answer', () => {
	const { hook, exitFullscreen, annotations, setMode } = setup();
	act(() => hook.result.current.handleSetMode('edit'));
	expect(hook.result.current.showKeepAnnotationsDialog).toBe(true);
	expect(exitFullscreen).toHaveBeenCalledOnce();
	expect(setMode).not.toHaveBeenCalled();

	act(() => hook.result.current.handleDiscardAnnotations());
	expect(hook.result.current.showKeepAnnotationsDialog).toBe(false);
	expect(annotations.clearAllAnnotations).toHaveBeenCalledOnce();
	expect(setMode).toHaveBeenCalledWith('edit');
});

it('asks just the same without a full screen', () => {
	const { hook, exitFullscreen } = setup({ isFullscreen: false });
	act(() => hook.result.current.handleSetMode('edit'));
	expect(hook.result.current.showKeepAnnotationsDialog).toBe(true);
	expect(exitFullscreen).not.toHaveBeenCalled();
});

it.each([
	['without ink', { hasInk: false }],
	['when the option is off', { prompts: false }],
	['in a deck that cannot keep it', { canEdit: false }],
])('ends the show at once %s', (_name, more) => {
	const { hook, setMode } = setup(more);
	act(() => hook.result.current.handleSetMode('edit'));
	expect(hook.result.current.showKeepAnnotationsDialog).toBe(false);
	expect(setMode).toHaveBeenCalledWith('edit');
});
