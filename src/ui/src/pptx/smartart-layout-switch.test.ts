// @vitest-environment jsdom
/**
 * A layout picked before the layout library has downloaded waits for it, in every binding: nothing
 * simplified is written, later picks and edits count, and taking the pick back leaves no trace.
 */
import type { PptxElement, PptxSmartArtData, SmartArtPptxElement } from 'ooxml-core/pptx';
import { afterEach, beforeAll, beforeEach, describe, expect, it, vi } from 'vitest';

import type { OfficeUiMessageDialog } from '../dialog/message-dialog';
import { translationsEn } from './i18n/translations-en';
import { createEditorHistoryController } from './render/controller/history-controller';
import {
	resetSmartArtBuiltinLayouts,
	smartArtLayoutSource,
} from './render/smartart-builtin-layouts';
import { createSmartArtLayoutSwitch } from './smartart-layout-switch';

const load = smartArtLayoutSource.load;
type Library = Awaited<ReturnType<typeof load>>;
let library: Library;
let arrive: () => void;
let fail: () => void;

beforeAll(async () => {
	library = await load();
}, 120_000);
const holdDownload = () =>
	new Promise<Library>((resolve, reject) => {
		arrive = () => resolve(library);
		fail = () => reject(new Error('offline'));
	});
beforeEach(() => {
	resetSmartArtBuiltinLayouts();
	smartArtLayoutSource.load = vi.fn(holdDownload);
});
afterEach(() => {
	smartArtLayoutSource.load = load;
	resetSmartArtBuiltinLayouts();
	document.body.replaceChildren();
});

const diagram = (id: string): SmartArtPptxElement => ({
	id,
	type: 'smartArt',
	x: 0,
	y: 0,
	width: 400,
	height: 300,
	smartArtData: {
		resolvedLayoutType: 'list',
		nodes: ['One', 'Two', 'Three'].map((text, i) => ({ id: `n${i}`, text })),
	} as PptxSmartArtData,
});
const flush = () => new Promise((resolve) => setTimeout(resolve));

/** A viewer reduced to what the switch touches: slides, the shared history, one undo per commit. */
function viewer(elements: PptxElement[] = [diagram('a')]) {
	const root = document.createElement('div');
	document.body.append(root);
	const history = createEditorHistoryController<PptxElement[]>();
	const state = { slideId: 's1', elements, editable: true };
	const write = (id: string, patch: object) => {
		history.record(state.elements, 'Edit');
		state.elements = state.elements.map((el) =>
			el.id === id ? ({ ...el, ...patch } as PptxElement) : el,
		);
		layouts.refresh();
	};
	const commit = vi.fn(write);
	const layouts = createSmartArtLayoutSwitch({
		root: () => root,
		translate: (key) => translationsEn[key],
		slide: () => (state.editable ? { id: state.slideId, elements: state.elements } : undefined),
		themeColorMap: () => ({ lt1: '#1E1E1E' }),
		commit,
		history,
	});
	const undo = () => {
		const step = history.undo(state.elements);
		if (step) state.elements = step.snapshot;
		layouts.refresh();
	};
	const data = (id = 'a') =>
		(state.elements.find((el) => el.id === id) as SmartArtPptxElement).smartArtData!;
	const progress = () => root.querySelector('[data-pptx-command-progress]')?.textContent;
	const dialog = () => document.querySelector<OfficeUiMessageDialog>('office-ui-message-dialog');
	return { state, history, layouts, commit, write, undo, data, progress, dialog };
}

const rename = (data: PptxSmartArtData, text: string) => ({
	smartArtData: { ...data, nodes: data.nodes.map((n, i) => (i === 0 ? { ...n, text } : n)) },
});

describe('a layout picked before the library is here', () => {
	it('changes nothing until it arrives, says so, then lands as one undo step', async () => {
		const v = viewer();
		const before = v.state.elements;
		v.layouts.switchTo('a', 'cycle');
		await flush();
		expect(v.commit).not.toHaveBeenCalled();
		expect(v.state.elements).toBe(before);
		expect(v.progress()).toBe(translationsEn['pptx.smartart.loadingLayouts']);

		arrive();
		await flush();
		expect(v.commit).toHaveBeenCalledOnce();
		expect(v.progress()).toBeUndefined();
		expect(v.data()).toMatchObject({
			resolvedLayoutType: 'cycle',
			builtinLayoutId: library.defaultBuiltinSmartArtLayoutId('cycle'),
			// A diagram made here has no theme colours of its own yet.
			themeLightColor: '#1E1E1E',
		});
		expect(v.data().drawingShapes?.length).toBeGreaterThan(0);
		expect(v.history.getSnapshot().depth).toBe(1);
		v.undo();
		expect(v.state.elements).toBe(before);
	});

	it('is at once when the library is here, and loads nothing for the current layout', async () => {
		const v = viewer();
		v.layouts.switchTo('a', 'list');
		expect(smartArtLayoutSource.load).not.toHaveBeenCalled();
		v.layouts.switchTo('a', 'cycle');
		arrive();
		await flush();
		v.layouts.switchTo('a', 'pyramid');
		expect(v.commit).toHaveBeenCalledTimes(2);
		expect(v.data().resolvedLayoutType).toBe('pyramid');
	});

	it('writes only the last pick, also when that is the layout it has', async () => {
		const v = viewer([diagram('a'), diagram('b')]);
		v.layouts.switchTo('a', 'cycle');
		v.layouts.switchTo('a', 'pyramid');
		v.layouts.switchTo('b', 'cycle');
		v.layouts.switchTo('b', 'list');
		arrive();
		await flush();
		expect(v.commit).toHaveBeenCalledOnce();
		expect(v.data('a').resolvedLayoutType).toBe('pyramid');
		expect(v.data('b').resolvedLayoutType).toBe('list');
	});

	it('keeps an edit and a resize made meanwhile, and Undo takes only the layout back', async () => {
		const v = viewer();
		v.layouts.switchTo('a', 'cycle');
		v.write('a', { ...rename(v.data(), 'Edited'), width: 200 });
		arrive();
		await flush();
		expect(v.data().nodes[0]!.text).toBe('Edited');
		expect(v.data().resolvedLayoutType).toBe('cycle');
		expect(
			Math.max(...v.data().drawingShapes!.map((shape) => shape.x + shape.width)),
		).toBeLessThanOrEqual(201);
		v.undo();
		expect(v.data()).toMatchObject({ resolvedLayoutType: 'list' });
		expect(v.data().nodes[0]!.text).toBe('Edited');
	});

	it.each<[string, (v: ReturnType<typeof viewer>) => void]>([
		['the diagram is deleted', (v) => (v.state.elements = [])],
		['the slide changes', (v) => (v.state.slideId = 's2')],
		['the deck becomes read-only', (v) => (v.state.editable = false)],
		['another deck opens', (v) => v.history.clear()],
		['the viewer closes', (v) => v.layouts.cancel()],
	])('is dropped when %s', async (_, change) => {
		const v = viewer();
		v.layouts.switchTo('a', 'cycle');
		change(v);
		v.layouts.refresh();
		expect(v.progress()).toBeUndefined();
		expect(v.history.getSnapshot().canUndo).toBe(false);
		arrive();
		await flush();
		expect(v.commit).not.toHaveBeenCalled();
	});

	it('is taken back by Undo, which leaves the edit before the pick alone', async () => {
		const v = viewer();
		v.write('a', rename(v.data(), 'Before'));
		v.layouts.switchTo('a', 'cycle');
		v.undo();
		arrive();
		await flush();
		expect(v.commit).not.toHaveBeenCalled();
		expect(v.data().nodes[0]!.text).toBe('Before');
		v.undo();
		expect(v.data().nodes[0]!.text).toBe('One');
	});

	it('goes with the later edit that Undo reverts', async () => {
		const v = viewer();
		v.layouts.switchTo('a', 'cycle');
		v.write('a', rename(v.data(), 'After'));
		v.undo();
		arrive();
		await flush();
		expect(v.commit).not.toHaveBeenCalled();
		expect(v.data().nodes[0]!.text).toBe('One');
	});
});

describe('when the library cannot be downloaded', () => {
	const answer = (dialog: OfficeUiMessageDialog, confirmed: boolean) =>
		dialog.dispatchEvent(
			new CustomEvent((dialog.constructor as unknown as typeof OfficeUiMessageDialog).resultEvent, {
				detail: { confirmed, value: '' },
			}),
		);

	it('says so and leaves the diagram as it was', async () => {
		const v = viewer();
		const before = v.state.elements;
		v.layouts.switchTo('a', 'cycle');
		fail();
		await vi.waitFor(() => expect(v.dialog()).toBeTruthy());
		expect(v.dialog()!.message).toBe(translationsEn['pptx.common.loadFailed']);
		expect(v.progress()).toBeUndefined();
		answer(v.dialog()!, false);
		await flush();
		expect(v.commit).not.toHaveBeenCalled();
		expect(v.state.elements).toBe(before);
		expect(v.history.getSnapshot().canUndo).toBe(false);
	});

	it('switches after Retry', async () => {
		const v = viewer();
		v.layouts.switchTo('a', 'cycle');
		fail();
		await vi.waitFor(() => expect(v.dialog()).toBeTruthy());
		answer(v.dialog()!, true);
		await flush();
		arrive();
		await flush();
		expect(v.data().resolvedLayoutType).toBe('cycle');
	});

	it('downloads again for a pick after the gallery failed to', async () => {
		const { preloadSmartArtBuiltinLayouts } = await import('./render/smartart-builtin-layouts');
		const preload = preloadSmartArtBuiltinLayouts();
		fail();
		await preload;
		const v = viewer();
		v.layouts.switchTo('a', 'cycle');
		arrive();
		await flush();
		expect(v.dialog()).toBeNull();
		expect(v.data().resolvedLayoutType).toBe('cycle');
	});
});
