// @vitest-environment happy-dom
/**
 * The format painter, React binding: Escape turns it off from the moment it is on.
 *
 * The ribbon turns the painter on through a custom event, a non-discrete React update whose
 * passive effects run after paint, so an Escape listener installed there misses a key pressed
 * as soon as the painter shows as active.
 */
import React, { act, useLayoutEffect, useState } from 'react';
import { createRoot } from 'react-dom/client';
import { expect, test, vi } from 'vitest';

import { useFormatPainterEditing } from './useFormatPainterEditing';

test('handles Escape by the time the painter is laid out, before passive effects run', () => {
	const target = document.createElement('div');
	document.body.appendChild(target);
	const root = createRoot(target);
	const turnedOff = vi.fn();
	let turnOn: () => void = () => {};
	function Painter({
		active,
		setActive,
	}: {
		active: boolean;
		setActive: (active: boolean) => void;
	}): null {
		useFormatPainterEditing({
			selectedElement: null,
			elementLookup: new Map(),
			formatPainterActive: active,
			setFormatPainterActive: setActive,
			canvasHandlers: {} as never,
			ops: {} as never,
		});
		return null;
	}
	// A later sibling's layout effect runs before any passive effect, so it presses Escape then.
	function EscapeProbe({ when }: { when: boolean }): null {
		useLayoutEffect(() => {
			if (when) {
				window.dispatchEvent(new KeyboardEvent('keydown', { key: 'Escape' }));
			}
		}, [when]);
		return null;
	}
	function Harness(): React.ReactElement {
		const [active, setActive] = useState(false);
		turnOn = () => setActive(true);
		const set = (next: boolean): void => {
			if (!next) {
				turnedOff();
			}
			setActive(next);
		};
		return (
			<>
				<Painter active={active} setActive={set} />
				<EscapeProbe when={active} />
			</>
		);
	}
	try {
		act(() => root.render(<Harness />));
		act(() => turnOn());
		expect(turnedOff).toHaveBeenCalledOnce();
	} finally {
		act(() => root.unmount());
		target.remove();
	}
});
