// @vitest-environment happy-dom
/**
 * An edit that is on screen can be undone by the next Ctrl+Z, however fast it comes.
 *
 * The undo steps are recorded by an effect, which can run after the key press: after paint for an
 * edit made outside a browser event (a paste), and not before a pointer is released. The history
 * also used to ignore every change until a timer after an undo had fired, which a busy browser
 * delayed past the next edit. The real {@link useEditorHistory} is driven through those orders
 * here without waiting: layout effects stand for "on screen", and no timer is awaited.
 */
import type { PptxSlide } from 'pptx-viewer-core';
import React, { act, useCallback, useLayoutEffect, useRef, useState } from 'react';
import { createRoot } from 'react-dom/client';
import type { Root } from 'react-dom/client';
import { afterEach, describe, expect, it, vi } from 'vitest';

import type { CanvasSize } from '../types';
import type { EditorHistoryResult } from './useEditorHistory';
import { useEditorHistory } from './useEditorHistory';
import { useSlideState } from './useSlideState';

function slide(color: string): PptxSlide {
	return {
		id: 'slide-1',
		rId: 'rId1',
		slideNumber: 1,
		backgroundColor: color,
		elements: [],
	} as unknown as PptxSlide;
}

function noop<T>(): React.Dispatch<React.SetStateAction<T>> {
	return () => {};
}

let history: EditorHistoryResult;
let shown: string | undefined;
let install: (color: string) => void;
let saveNow: (() => void) | undefined;
/** Runs when `shown` reaches the screen, before React runs the tracking effect. */
let onScreen: ((color: string | undefined) => void) | undefined;
let pointerDown = false;
let dirtyReports = 0;

function Harness(): React.ReactElement {
	const { slides, setSlides, slidesRef } = useSlideState();
	const [canvasSize, setCanvasSize] = useState<CanvasSize>({ width: 960, height: 540 });
	const [activeSlideIndex, setActiveSlideIndex] = useState(0);
	const [templates, setTemplates] = useState({});
	const result = useEditorHistory({
		slides,
		slidesRef,
		canvasSize,
		activeSlideIndex,
		templateElementsBySlideId: templates,
		selectedElementId: null,
		selectedElementIds: [],
		editTemplateMode: false,
		headerFooter: {} as never,
		loading: slides.length === 0,
		error: null,
		hasActivePointerInteraction: useCallback(() => pointerDown, []),
		pointerCommitNonce: 0,
		onDirty: useCallback(() => {
			dirtyReports += 1;
		}, []),
		setSlides,
		setCanvasSize,
		setActiveSlideIndex,
		setTemplateElementsBySlideId: setTemplates,
		setSelectedElementId: noop<string | null>(),
		setSelectedElementIds: noop<string[]>(),
		setEditTemplateMode: noop<boolean>(),
		setHeaderFooter: noop<never>(),
	});
	const latest = useRef(result);
	latest.current = result;
	history = latest.current;
	install = (color) => setSlides([slide(color)]);
	saveNow = result.markSaved;
	const color = slides[0]?.backgroundColor;
	useLayoutEffect(() => {
		shown = color;
		onScreen?.(color);
	}, [color]);
	return <div />;
}

let root: Root | null = null;

function mount(): void {
	pointerDown = false;
	dirtyReports = 0;
	root = createRoot(document.createElement('div'));
	act(() => root?.render(<Harness />));
	act(() => install('#0'));
}

/** One ordinary edit: change the deck, then announce it (every edit path does both). */
function edit(color: string): void {
	install(color);
	history.markDirty();
}

/** Press Ctrl+Z as soon as `color` is on screen, before the tracking effect ran for it. */
function undoOnceShown(color: string): void {
	onScreen = (current) => {
		if (current === color) {
			onScreen = undefined;
			history.handleUndo();
		}
	};
}

function undoAll(): (string | undefined)[] {
	const seen: (string | undefined)[] = [];
	while (history.canUndo) {
		act(() => history.handleUndo());
		seen.push(shown);
	}
	return seen;
}

function redoAll(): (string | undefined)[] {
	const seen: (string | undefined)[] = [];
	while (history.canRedo) {
		act(() => history.handleRedo());
		seen.push(shown);
	}
	return seen;
}

afterEach(() => {
	act(() => root?.unmount());
	root = null;
	onScreen = undefined;
	vi.useRealTimers();
});

describe('Undo right after an edit', () => {
	it('undoes an edit the tracking effect has not recorded yet', () => {
		mount();
		undoOnceShown('#1');
		act(() => edit('#1'));
		expect(shown).toBe('#0');
		expect(history.canUndo).toBe(false);
		expect(redoAll()).toEqual(['#1']);
	});

	it('takes back only that edit, not the one before it', () => {
		mount();
		act(() => edit('#1'));
		undoOnceShown('#2');
		act(() => edit('#2'));
		expect(shown).toBe('#1');
		expect(undoAll()).toEqual(['#0']);
		expect(redoAll()).toEqual(['#1', '#2']);
	});

	it('undoes an edit that was not rendered yet', () => {
		mount();
		act(() => edit('#1'));
		act(() => {
			edit('#2');
			history.handleUndo();
		});
		expect(shown).toBe('#1');
		expect(undoAll()).toEqual(['#0']);
		expect(redoAll()).toEqual(['#1', '#2']);
	});

	it('records an edit made before any timer after an undo has fired', () => {
		vi.useFakeTimers();
		mount();
		act(() => edit('#1'));
		act(() => history.handleUndo());
		act(() => edit('#2'));
		expect(history.canUndo).toBe(true);
		act(() => history.handleUndo());
		expect(shown).toBe('#0');
		expect(redoAll()).toEqual(['#2']);
	});

	it('keeps edits made in quick succession after an undo as separate steps', () => {
		vi.useFakeTimers();
		mount();
		act(() => edit('#1'));
		act(() => history.handleUndo());
		act(() => edit('#2'));
		act(() => edit('#3'));
		expect(undoAll()).toEqual(['#2', '#0']);
		expect(redoAll()).toEqual(['#2', '#3']);
	});

	it('steps once per press when two presses come before a render', () => {
		mount();
		for (const color of ['#1', '#2', '#3']) {
			act(() => edit(color));
		}
		act(() => {
			history.handleUndo();
			history.handleUndo();
		});
		expect(shown).toBe('#1');
		expect(redoAll()).toEqual(['#2', '#3']);
		act(() => {
			history.handleUndo();
			history.handleRedo();
		});
		expect(shown).toBe('#3');
		expect(undoAll()).toEqual(['#2', '#1', '#0']);
	});

	it('keeps an edit made in the same tick as an undo', () => {
		mount();
		act(() => edit('#1'));
		act(() => {
			history.handleUndo();
			edit('#2');
		});
		expect(shown).toBe('#2');
		expect(undoAll()).toEqual(['#0']);
	});

	it('undoes an explicit commit in the same tick', () => {
		mount();
		act(() => edit('#1'));
		act(() => {
			history.commitSlides([slide('#2')], 'batch');
			history.handleUndo();
		});
		expect(shown).toBe('#1');
		expect(undoAll()).toEqual(['#0']);
		expect(redoAll()).toEqual(['#1', '#2']);
	});
});

describe('Undo around a pointer interaction', () => {
	it('undoes a change made while the pointer was down, right after its release', () => {
		vi.useFakeTimers();
		mount();
		act(() => edit('#1'));
		act(() => {
			edit('#2');
			pointerDown = true;
		});
		pointerDown = false;
		act(() => history.handleUndo());
		expect(shown).toBe('#1');
		// The deferred wake-up finds nothing left to record.
		act(() => vi.runAllTimers());
		expect(redoAll()).toEqual(['#2']);
		expect(undoAll()).toEqual(['#1', '#0']);
	});
});

describe('what is not an edit', () => {
	it('leaves an undo out of the undo steps and keeps redo', () => {
		mount();
		act(() => edit('#1'));
		act(() => history.handleUndo());
		// Later renders with no change of the deck.
		act(() => history.markDirty());
		expect(history.canUndo).toBe(false);
		expect(redoAll()).toEqual(['#1']);
	});

	it('does not record a live shade after an undo', () => {
		mount();
		act(() => edit('#1'));
		act(() => history.handleUndo());
		act(() => history.withoutUndoStep(() => edit('#9')));
		expect(shown).toBe('#9');
		expect(history.canUndo).toBe(false);
		expect(history.canRedo).toBe(true);
	});

	it('does not record a held preview when Undo is pressed', () => {
		mount();
		act(() => edit('#1'));
		act(() => {
			history.holdTracking(true);
			install('#9');
		});
		act(() => history.handleUndo());
		expect(shown).toBe('#0');
		expect(history.canUndo).toBe(false);
	});

	it('keeps an edit undoable when a save lands before it was recorded', () => {
		mount();
		onScreen = (current) => {
			if (current === '#1') {
				dirtyReports = 0;
				saveNow?.();
				expect(dirtyReports).toBe(0);
			}
		};
		act(() => edit('#1'));
		expect(undoAll()).toEqual(['#0']);
	});
});
