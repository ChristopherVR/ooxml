// @vitest-environment happy-dom
/** An equation of the speaker notes opens the viewer's equation dialog, and its answer replaces it. */
import type { NotesEquationRequest } from 'ooxml-ui/pptx';
import type { PptxSlide, TextSegment } from 'pptx-viewer-core';
import React, { act, useRef } from 'react';
import { createRoot } from 'react-dom/client';
import type { Root } from 'react-dom/client';
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';

import { useViewerDialogs } from '../hooks/useViewerDialogs';
import type { UseViewerDialogsInput, ViewerDialogsResult } from '../hooks/useViewerDialogs';
import { SlideNotesPanel } from './SlideNotesPanel';

const omml = (text: string) => ({ 'm:oMath': { 'm:r': { 'm:t': text } } });
const slide = {
	id: 's1',
	rId: 'rId2',
	slideNumber: 1,
	elements: [],
	notes: 'If [Equation]',
	notesSegments: [
		{ text: 'If ', style: {} },
		{ text: '[Equation]', style: {}, equationXml: omml('x') },
	],
} as PptxSlide;

let container: HTMLDivElement;
let root: Root;
let dialogs: ViewerDialogsResult;
const onUpdateNotes = vi.fn<(notes: string, segments?: TextSegment[]) => void>();

function Viewer({ hasDialog = true }: { hasDialog?: boolean }): React.ReactElement {
	const containerRef = useRef<HTMLDivElement>(null);
	dialogs = useViewerDialogs({
		mode: 'edit',
		slides: [slide],
		customShows: [],
		canvasSize: { width: 960, height: 540 },
		signatures: undefined,
		history: { markDirty: vi.fn() },
		containerRef,
		hasEquationDialog: hasDialog,
	} as unknown as UseViewerDialogsInput);
	return (
		<div data-pptx-viewer=''>
			<div ref={containerRef}>
				<SlideNotesPanel
					activeSlide={slide}
					isExpanded
					canEdit
					onToggle={() => {}}
					onUpdateNotes={onUpdateNotes}
				/>
			</div>
			<div data-testid='notes-page' />
		</div>
	);
}

beforeEach(() => {
	onUpdateNotes.mockClear();
	container = document.body.appendChild(document.createElement('div'));
	root = createRoot(container);
	act(() => root.render(<Viewer />));
});

afterEach(() => {
	act(() => root.unmount());
	container.remove();
});

describe('an equation in the notes panel', () => {
	it('is edited in the equation dialog', () => {
		const piece = container.querySelector('[contenteditable="true"] [contenteditable="false"]')!;
		act(() => {
			piece.dispatchEvent(new MouseEvent('dblclick', { bubbles: true, cancelable: true }));
		});
		expect(dialogs.isEquationDialogOpen).toBe(true);
		expect(dialogs.editingEquationOmml).toEqual(omml('x'));
		act(() => void dialogs.notesEquations.submit(omml('y')));
		expect(onUpdateNotes).toHaveBeenCalledOnce();
		const segments = onUpdateNotes.mock.lastCall![1]!;
		expect(segments.map(({ text, equationXml }) => equationXml ?? text)).toEqual([
			'If ',
			omml('y'),
		]);
	});

	it('stays as it is in a viewer without the equation dialog', () => {
		act(() => root.render(<Viewer hasDialog={false} />));
		const piece = container.querySelector('[contenteditable="true"] [contenteditable="false"]')!;
		act(() => {
			piece.dispatchEvent(new MouseEvent('dblclick', { bubbles: true, cancelable: true }));
		});
		expect(dialogs.isEquationDialogOpen).toBe(false);
		expect(container.querySelector('[data-under-dialog]')).toBeNull();
	});

	it('opens the dialog from the Notes Page too, which lies beside the measured container', () => {
		const page = container.querySelector('[data-testid="notes-page"]')!;
		const detail: NotesEquationRequest = { omml: omml('x'), apply: () => true, closed: vi.fn() };
		act(() => {
			page.dispatchEvent(new CustomEvent('pptx-notes-equation', { bubbles: true, detail }));
		});
		expect(dialogs.isEquationDialogOpen).toBe(true);
		expect(dialogs.editingEquationOmml).toEqual(omml('x'));
		expect(page.hasAttribute('data-under-dialog')).toBe(true);
	});

	it('is explained below the field, which the field names', () => {
		const field = container.querySelector('[role="textbox"]')!;
		const hint = container.querySelector(`#${field.getAttribute('aria-describedby')}`);
		expect(hint?.textContent).toMatch(/double-click|equationEditHint/iu);
	});
});
