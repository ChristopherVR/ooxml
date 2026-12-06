// @vitest-environment happy-dom
/**
 * The Find bar, React binding: Escape closes it from the moment it is shown.
 *
 * The bar opens from the ribbon's Find command, a custom event whose React update is
 * non-discrete, so passive effects run after paint. Escape is handled by the search box, so
 * the box must have focus before then.
 */
import React, { act, useLayoutEffect } from 'react';
import { createRoot } from 'react-dom/client';
import type { Root } from 'react-dom/client';
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';

vi.mock(import('../i18n/use-translation'), () => ({
	useTranslation: () => ({ t: (key: string) => key }),
}));

const { FindReplacePanel } = await import('./FindReplacePanel');

let container: HTMLDivElement;
let root: Root;

beforeEach(() => {
	container = document.createElement('div');
	document.body.append(container);
	root = createRoot(container);
});

afterEach(() => {
	act(() => root.unmount());
	container.remove();
});

describe('find and replace panel', () => {
	it('handles Escape by the time the bar is laid out, before passive effects run', () => {
		// A later sibling's layout effect runs before any passive effect, so it presses Escape
		// then, where focus is at that moment.
		const onClose = vi.fn();
		function EscapeProbe(): null {
			useLayoutEffect(() => {
				(document.activeElement ?? document.body).dispatchEvent(
					new KeyboardEvent('keydown', { key: 'Escape', bubbles: true }),
				);
			}, []);
			return null;
		}
		act(() =>
			root.render(
				<>
					<FindReplacePanel
						findQuery=''
						replaceQuery=''
						findMatchCase={false}
						findResults={[]}
						findResultIndex={-1}
						onSetFindQuery={vi.fn()}
						onSetReplaceQuery={vi.fn()}
						onSetFindMatchCase={vi.fn()}
						onPerformFind={vi.fn()}
						onNavigateResult={vi.fn()}
						onReplace={vi.fn()}
						onReplaceAll={vi.fn()}
						onClose={onClose}
					/>
					<EscapeProbe />
				</>,
			),
		);
		expect(onClose).toHaveBeenCalledOnce();
	});
});
