// @vitest-environment happy-dom
/**
 * The Notes and Handout Masters are not in `slides`, so Undo in their views used to take back an
 * earlier slide edit out of sight. An edit of one is a step of its own; the default master a deck
 * without one gets when the view opens is not.
 */
import type {
	PptxHandoutMaster,
	PptxNotesMaster,
	PptxSlide,
	PptxSlideMaster,
} from 'pptx-viewer-core';
import React, { act, useCallback, useState } from 'react';
import { createRoot } from 'react-dom/client';
import type { Root } from 'react-dom/client';
import { afterEach, describe, expect, it } from 'vitest';

import type { CanvasSize } from '../types';
import { useEditorHistory } from './useEditorHistory';

function slide(id: string): PptxSlide {
	return { id, rId: id, slideNumber: 1, elements: [] } as unknown as PptxSlide;
}

function masterAt(x: number, layouts: string[] = []): PptxSlideMaster {
	return {
		path: 'ppt/slideMasters/slideMaster1.xml',
		elements: [{ id: 'title', type: 'shape', x, y: 0, width: 10, height: 10 }],
		layouts: layouts.map((path) => ({ path, name: path })),
	} as PptxSlideMaster;
}

interface HarnessApi {
	slideIds: () => string[];
	notes: () => PptxNotesMaster | undefined;
	handout: () => PptxHandoutMaster | undefined;
	masters: () => PptxSlideMaster[];
	canUndo: () => boolean;
	setSlides: (slides: PptxSlide[]) => void;
	setNotes: (master: PptxNotesMaster) => void;
	setHandout: (master: PptxHandoutMaster) => void;
	setMasters: (masters: PptxSlideMaster[]) => void;
	undo: () => void;
	redo: () => void;
}

let api: HarnessApi | null = null;
function noop<T>(): React.Dispatch<React.SetStateAction<T>> {
	return () => {};
}

function Harness(): React.ReactElement {
	const [slides, setSlides] = useState<PptxSlide[]>(() => [slide('a'), slide('b')]);
	const [notesMaster, setNotesMaster] = useState<PptxNotesMaster | undefined>();
	const [handoutMaster, setHandoutMaster] = useState<PptxHandoutMaster | undefined>();
	const [slideMasters, setSlideMasters] = useState<PptxSlideMaster[]>(() => [masterAt(0)]);
	const [canvasSize, setCanvasSize] = useState<CanvasSize>({ width: 960, height: 540 });
	const [activeSlideIndex, setActiveSlideIndex] = useState(0);
	const [templates, setTemplates] = useState({});
	const history = useEditorHistory({
		slides,
		canvasSize,
		activeSlideIndex,
		templateElementsBySlideId: templates,
		selectedElementId: null,
		selectedElementIds: [],
		editTemplateMode: false,
		headerFooter: {} as never,
		loading: false,
		error: null,
		hasActivePointerInteraction: useCallback(() => false, []),
		pointerCommitNonce: 0,
		notesMaster,
		handoutMaster,
		setNotesMaster,
		setHandoutMaster,
		slideMasters,
		setSlideMasters,
		setSlides,
		setCanvasSize,
		setActiveSlideIndex,
		setTemplateElementsBySlideId: setTemplates,
		setSelectedElementId: noop<string | null>(),
		setSelectedElementIds: noop<string[]>(),
		setEditTemplateMode: noop<boolean>(),
		setHeaderFooter: noop<never>(),
	});
	api = {
		slideIds: () => slides.map((entry) => entry.id),
		notes: () => notesMaster,
		handout: () => handoutMaster,
		masters: () => slideMasters,
		canUndo: () => history.canUndo,
		setSlides: (next) => {
			setSlides(next);
			history.markDirty();
		},
		setNotes: setNotesMaster,
		setHandout: setHandoutMaster,
		setMasters: setSlideMasters,
		undo: () => history.handleUndo(),
		redo: () => history.handleRedo(),
	};
	return <div />;
}

let root: Root | null = null;
const previousActEnvironment = (globalThis as { IS_REACT_ACT_ENVIRONMENT?: boolean })
	.IS_REACT_ACT_ENVIRONMENT;

async function mount(): Promise<HarnessApi> {
	(globalThis as { IS_REACT_ACT_ENVIRONMENT?: boolean }).IS_REACT_ACT_ENVIRONMENT = true;
	const container = document.createElement('div');
	document.body.append(container);
	root = createRoot(container);
	await act(async () => {
		root!.render(<Harness />);
	});
	return api!;
}

afterEach(async () => {
	await act(async () => {
		root?.unmount();
	});
	root = null;
	api = null;
	document.body.replaceChildren();
	(globalThis as { IS_REACT_ACT_ENVIRONMENT?: boolean }).IS_REACT_ACT_ENVIRONMENT =
		previousActEnvironment;
});

const NOTES: PptxNotesMaster = { path: 'ppt/notesMasters/notesMaster1.xml', elements: [] };
const HANDOUT: PptxHandoutMaster = { path: 'ppt/handoutMasters/handoutMaster1.xml', elements: [] };

describe('useEditorHistory in the Notes and Handout Master views', () => {
	it('undoes the master edit, not the slide edit before it', async () => {
		const harness = await mount();
		await act(async () => harness.setSlides([slide('a'), slide('b'), slide('c')]));
		await act(async () => harness.setNotes(NOTES));
		await act(async () => api!.setNotes({ ...NOTES, backgroundColor: '#FF0000' }));
		await act(async () => api!.undo());
		expect(api!.notes()).toStrictEqual(NOTES);
		expect(api!.slideIds()).toStrictEqual(['a', 'b', 'c']);
		await act(async () => api!.redo());
		expect(api!.notes()?.backgroundColor).toBe('#FF0000');
		await act(async () => api!.undo());
		await act(async () => api!.undo());
		expect(api!.slideIds()).toStrictEqual(['a', 'b']);
		expect(api!.canUndo()).toBe(false);
	});

	it('records handout master edits and no step for the default master', async () => {
		const harness = await mount();
		await act(async () => harness.setHandout(HANDOUT));
		expect(api!.canUndo()).toBe(false);
		await act(async () => api!.setHandout({ ...HANDOUT, slidesPerPage: 3 }));
		expect(api!.canUndo()).toBe(true);
		await act(async () => api!.undo());
		expect(api!.handout()).toStrictEqual(HANDOUT);
		expect(api!.canUndo()).toBe(false);
	});

	it('undoes a shape moved in Slide Master view, and leaves the slides alone', async () => {
		const harness = await mount();
		await act(async () => harness.setSlides([slide('a')]));
		await act(async () => api!.setMasters([masterAt(40)]));
		await act(async () => api!.undo());
		expect(api!.masters()[0]?.elements?.[0]?.x).toBe(0);
		expect(api!.slideIds()).toStrictEqual(['a']);
		await act(async () => api!.redo());
		expect(api!.masters()[0]?.elements?.[0]?.x).toBe(40);
	});

	it('records no step for an inserted layout, and an undo keeps it', async () => {
		const harness = await mount();
		await act(async () => harness.setMasters([masterAt(40)]));
		await act(async () => api!.setMasters([masterAt(40, ['new'])]));
		await act(async () => api!.undo());
		expect(api!.masters()[0]?.elements?.[0]?.x).toBe(0);
		expect(api!.masters()[0]?.layouts).toHaveLength(1);
		expect(api!.canUndo()).toBe(false);
	});

	it('records a slide edit made after a master edit as its own step', async () => {
		const harness = await mount();
		await act(async () => harness.setNotes(NOTES));
		await act(async () => api!.setNotes({ ...NOTES, backgroundColor: '#FF0000' }));
		await act(async () => api!.setSlides([slide('a')]));
		await act(async () => api!.undo());
		expect(api!.slideIds()).toStrictEqual(['a', 'b']);
		expect(api!.notes()?.backgroundColor).toBe('#FF0000');
	});
});
