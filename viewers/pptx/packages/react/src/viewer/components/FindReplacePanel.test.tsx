// @vitest-environment happy-dom
/**
 * The Find bar, React binding: Escape closes it from the moment it is shown.
 *
 * The bar opens from the ribbon's Find command, a custom event whose React update is
 * non-discrete, so passive effects run after paint. Escape reaches the bar through the focused
 * search box, so it must have focus before then.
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

function renderFindPanel(onClose: () => void): React.ReactElement {
	return (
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
	);
}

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
					{renderFindPanel(onClose)}
					<EscapeProbe />
				</>,
			),
		);

		expect(onClose).toHaveBeenCalledOnce();
	});

	it.each(['pptx.findReplace.toggleMatchCase', 'pptx.findReplace.includeChartTitles'])(
		'closes from the focused %s control without forwarding Escape to the editor',
		(label) => {
			const onClose = vi.fn();
			const onEditorKeyDown = vi.fn();
			act(() => root.render(<div onKeyDown={onEditorKeyDown}>{renderFindPanel(onClose)}</div>));
			const control = container.querySelector<HTMLElement>(`[aria-label="${label}"]`);
			if (!control) {
				throw new Error('Missing Find control');
			}
			control.focus();

			expect(document.activeElement).toBe(control);

			const escape = new KeyboardEvent('keydown', {
				key: 'Escape',
				bubbles: true,
				cancelable: true,
			});
			act(() => {
				control.dispatchEvent(escape);
			});

			expect(onClose).toHaveBeenCalledOnce();
			expect(escape.defaultPrevented).toBeTruthy();
			expect(onEditorKeyDown).not.toHaveBeenCalled();
		},
	);
});
