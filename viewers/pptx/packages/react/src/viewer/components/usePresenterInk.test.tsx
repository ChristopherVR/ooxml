// @vitest-environment happy-dom
/**
 * The presenter console's ink capture runs on the shared
 * `createPresenterInkInput`: points are fractions of the slide box, strokes use
 * the shared show widths, and every move reaches the snapshot even before the
 * next render hands the hook the merged one.
 */
import { createInitialPresentationSnapshot, PRESENTATION_PEN_WIDTH } from 'ooxml-ui/pptx';
import type { PresentationSnapshot } from 'ooxml-ui/pptx';
import { act } from 'react';
import { createRoot } from 'react-dom/client';
import { afterEach, describe, expect, it, vi } from 'vitest';

import { usePresenterInk } from './usePresenterInk';

function Pane(props: {
	snapshot: PresentationSnapshot;
	onUpdate: (patch: Partial<PresentationSnapshot>) => void;
}) {
	const ink = usePresenterInk(props.snapshot, props.onUpdate);
	return <div data-testid='pane' {...ink} />;
}

afterEach(() => {
	document.body.replaceChildren();
	vi.restoreAllMocks();
	globalThis.IS_REACT_ACT_ENVIRONMENT = false;
});

describe('usePresenterInk', () => {
	it('draws a pen stroke in slide fractions with the shared width', () => {
		globalThis.IS_REACT_ACT_ENVIRONMENT = true;
		const host = document.createElement('div');
		document.body.append(host);
		const root = createRoot(host);
		const onUpdate = vi.fn();
		act(() => {
			root.render(
				<Pane
					snapshot={{
						...createInitialPresentationSnapshot(),
						pointer: { tool: 'pen', x: 0.5, y: 0.5, color: '#00f' },
					}}
					onUpdate={onUpdate}
				/>,
			);
		});
		const pane = host.querySelector<HTMLElement>('[data-testid="pane"]')!;
		pane.setPointerCapture = vi.fn();
		vi.spyOn(pane, 'getBoundingClientRect').mockReturnValue(
			DOMRect.fromRect({ x: 0, y: 100, width: 800, height: 450 }),
		);
		act(() => {
			pane.dispatchEvent(
				new PointerEvent('pointerdown', { bubbles: true, clientX: 200, clientY: 100, buttons: 1 }),
			);
			pane.dispatchEvent(
				new PointerEvent('pointermove', { bubbles: true, clientX: 400, clientY: 325, buttons: 1 }),
			);
		});
		const last = onUpdate.mock.calls.at(-1)?.[0] as Partial<PresentationSnapshot>;
		expect(last.inkStrokes?.[0]).toMatchObject({
			tool: 'pen',
			width: PRESENTATION_PEN_WIDTH,
			points: [
				{ x: 0.25, y: 0 },
				{ x: 0.5, y: 0.5 },
			],
		});
		act(() => root.unmount());
	});
});
