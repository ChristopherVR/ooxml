// @vitest-environment happy-dom
/**
 * What the show asks when it ends. Ink and timings go by slide number, so changes of others wait
 * for as long as a modal dialog is open (`live/editor-busy` in ooxml-ui).
 */
import React, { act } from 'react';
import { createRoot } from 'react-dom/client';
import type { Root } from 'react-dom/client';
import { afterEach, beforeEach, expect, it, vi } from 'vitest';

import { KeepAnnotationsDialog } from './KeepAnnotationsDialog';
import { RehearseTimingsSummary } from './RehearseTimingsSummary';

let container: HTMLDivElement;
let root: Root;

beforeEach(() => {
	container = document.createElement('div');
	document.body.appendChild(container);
	root = createRoot(container);
});

afterEach(() => {
	act(() => root.unmount());
	container.remove();
});

const discard = vi.fn();

it.each([
	[
		'keep the ink',
		<KeepAnnotationsDialog
			key='ink'
			isOpen
			annotationCount={2}
			slideCount={1}
			onKeep={() => {}}
			onDiscard={discard}
		/>,
	],
	[
		'keep the timings',
		<RehearseTimingsSummary
			key='timings'
			slides={[]}
			canvasSize={{ width: 1280, height: 720 }}
			recordedTimings={{ 0: 1000 }}
			onSave={() => {}}
			onDiscard={discard}
		/>,
	],
])('asks whether to %s in a named modal dialog that Escape does not answer', async (_, dialog) => {
	// The focus moves in a microtask.
	await act(async () => root.render(dialog));
	const panel = container.querySelector('[role="dialog"]')!;
	expect(panel.getAttribute('aria-modal')).toBe('true');
	const title = document.getElementById(panel.getAttribute('aria-labelledby')!);
	expect(title?.textContent?.trim()).toBeTruthy();
	expect(panel.contains(document.activeElement)).toBe(true);
	document.activeElement!.dispatchEvent(
		new KeyboardEvent('keydown', { key: 'Escape', bubbles: true }),
	);
	expect(discard).not.toHaveBeenCalled();
});
