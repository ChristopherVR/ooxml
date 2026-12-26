// @vitest-environment happy-dom
/**
 * Slide-show keys, React binding: Escape ends a show from the moment it is shown.
 *
 * A show started from the ribbon's Slide Show tab comes from a custom event, a non-discrete
 * React update whose passive effects run after paint, so a key listener installed there misses
 * an Escape pressed as soon as the first slide appears.
 */
import React, { act, useLayoutEffect, useState } from 'react';
import { createRoot } from 'react-dom/client';
import { expect, test, vi } from 'vitest';

import type { ViewerMode } from '../../types';
import { usePresentationKeyboard } from './usePresentationKeyboard';

test('handles Escape by the time the show is laid out, before passive effects run', () => {
	const target = document.createElement('div');
	document.body.appendChild(target);
	const root = createRoot(target);
	const onSetMode = vi.fn();
	let present: () => void = () => {};
	function Keys({ mode }: { mode: ViewerMode }): null {
		usePresentationKeyboard({
			mode,
			movePresentationSlide: vi.fn(),
			navigateToSlide: vi.fn(),
			slideCount: 2,
			showSlideIndexes: [0, 1],
			onSetMode,
			finishRehearsal: vi.fn(),
		});
		return null;
	}
	// A later sibling's layout effect runs before any passive effect, so it presses Escape then.
	function EscapeProbe({ when }: { when: boolean }): null {
		useLayoutEffect(() => {
			if (when) {
				window.dispatchEvent(new KeyboardEvent('keydown', { key: 'Escape', cancelable: true }));
			}
		}, [when]);
		return null;
	}
	function Harness(): React.ReactElement {
		const [mode, setMode] = useState<ViewerMode>('edit');
		present = () => setMode('present');
		return (
			<>
				<Keys mode={mode} />
				<EscapeProbe when={mode === 'present'} />
			</>
		);
	}
	try {
		act(() => root.render(<Harness />));
		act(() => present());
		expect(onSetMode).toHaveBeenCalledExactlyOnceWith('edit');
	} finally {
		act(() => root.unmount());
		target.remove();
	}
});

test('leaves the keys to the notes while someone writes them in Presenter View', () => {
	const target = document.createElement('div');
	document.body.appendChild(target);
	const root = createRoot(target);
	const movePresentationSlide = vi.fn();
	const onToggleBlackScreen = vi.fn();
	function Show(): React.ReactElement {
		usePresentationKeyboard({
			mode: 'present',
			movePresentationSlide,
			navigateToSlide: vi.fn(),
			slideCount: 2,
			showSlideIndexes: [0, 1],
			onSetMode: vi.fn(),
			onToggleBlackScreen,
			finishRehearsal: vi.fn(),
		});
		return (
			<section data-pptx-presenter-notes>
				<textarea />
			</section>
		);
	}
	const press = (from: Element, key: string): boolean =>
		from.dispatchEvent(new KeyboardEvent('keydown', { key, bubbles: true, cancelable: true }));
	try {
		act(() => root.render(<Show />));
		const field = target.querySelector('textarea')!;
		expect(press(field, ' ')).toBe(true);
		expect(press(field, 'b')).toBe(true);
		expect(movePresentationSlide).not.toHaveBeenCalled();
		expect(onToggleBlackScreen).not.toHaveBeenCalled();
		expect(press(document.body, ' ')).toBe(false);
		expect(movePresentationSlide).toHaveBeenCalledExactlyOnceWith(1);
	} finally {
		act(() => root.unmount());
		target.remove();
	}
});
