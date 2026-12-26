/**
 * The vanilla Properties tab as a selection-aware Format pane: the shared
 * section list for the selection, open state kept per category in the
 * viewer's controller, and launcher requests that expand and focus a section.
 */
import {
	createFormatPaneController,
	planFormatFanOut,
	registerPptxWebControls,
	resolveCustomization,
} from 'ooxml-ui/pptx';
import type { FormatPaneController, FormatSectionId } from 'ooxml-ui/pptx';
import type { PptxElement, TablePptxElement } from 'pptx-viewer-core';
import { afterEach, beforeAll, describe, expect, it, vi } from 'vitest';

import { buildInspectorState } from '../../editor/inspector-state-builder';
import { createTestCommentsPanel } from '../comments-panel.test-support';
import { createInspector } from './inspector';
import type { InspectorDeckState, InspectorHandlers } from './types';

type SectionHost = HTMLElement & { open: boolean; label: string; mixed: boolean };

const shape = (id: string, fillColor = '#ff0000'): PptxElement =>
	({
		id,
		type: 'shape',
		shapeType: 'rect',
		x: 0,
		y: 0,
		width: 100,
		height: 50,
		shapeStyle: { fillColor },
		textStyle: {},
	}) as unknown as PptxElement;

beforeAll(() => registerPptxWebControls());
afterEach(() => document.body.replaceChildren());

function mount(pane: FormatPaneController, sectionOrder: readonly FormatSectionId[] = []) {
	const comments = createTestCommentsPanel([], true);
	const handlers = new Proxy(
		{
			formatPane: pane,
			getCustomization: () => resolveCustomization({ inspector: { sectionOrder } }),
			commentsPanel: () => comments.panel,
			patchSelectedElement: vi.fn(),
		} as unknown as InspectorHandlers,
		{
			get: (target, key, receiver) =>
				Reflect.get(target, key, receiver) ?? (key === 'then' ? undefined : vi.fn()),
		},
	);
	const inspector = createInspector(document, (key) => key, handlers);
	document.body.appendChild(inspector.el);
	const select = (primary: PptxElement, selection: PptxElement[] = [primary]): void => {
		// The whole selection beside the primary's state, as the viewer's chrome sync passes them.
		inspector.update({ selection, ...buildInspectorState(primary) });
		inspector.updateDeck({
			slideCount: 1,
			currentSlide: 0,
			canvasSize: { width: 960, height: 540 },
			slideSize: undefined,
			hasDeckElements: true,
			elements: selection,
			selectedIds: selection.map((el) => el.id),
			selectedElementId: primary.id,
			selectedElement: primary,
			comments: [],
			commentMentionAuthors: [],
			customShows: [],
			docTitle: undefined,
			docAuthor: undefined,
			editable: true,
			presentationProperties: {},
			themeOptions: [],
			activeSlide: undefined,
			editTemplateMode: false,
			slideMasters: [],
			colorScheme: undefined,
			fontScheme: undefined,
			themeName: undefined,
			tagCollections: [],
			notesCanvasSize: undefined,
			notesPlaceholderCount: undefined,
			handoutPlaceholderCount: undefined,
		} as InspectorDeckState);
	};
	return { inspector, select, handlers };
}

const section = (id: string) =>
	document.querySelector<SectionHost>(`[data-pptx-format-section="${id}"]`)!;
const shownIds = () =>
	[...document.querySelectorAll<HTMLElement>('[data-pptx-format-section]')]
		.filter((node) => !node.hidden)
		.map((node) => node.dataset.pptxFormatSection);

describe('vanilla Format pane sections', () => {
	it('orders a shape as Fill, Outline open, Effects closed, with panels inside', () => {
		const { select } = mount(createFormatPaneController());
		select(shape('a'));
		expect(shownIds().slice(0, 3)).toEqual(['fill', 'outline', 'effects']);
		expect(section('fill').open).toBe(true);
		expect(section('outline').open).toBe(true);
		expect(section('effects').open).toBe(false);
		expect(section('sizePosition').open).toBe(false);
		expect(
			section('fill').querySelector('[data-pptx-inspector-section="fill-stroke"]'),
		).not.toBeNull();
		expect(
			section('sizePosition').querySelector('[data-pptx-inspector-section="transform"]'),
		).not.toBeNull();
		expect(section('slide').hidden).toBe(true);
	});

	it('puts the sections of the host first in the document, so Tab follows them', () => {
		const { select } = mount(createFormatPaneController(), ['sizePosition', 'font']);
		select(shape('a'));
		expect(shownIds().slice(0, 4)).toEqual(['sizePosition', 'font', 'fill', 'outline']);
	});

	it('remembers a toggled section for the next element of the same category', () => {
		const pane = createFormatPaneController();
		const { select } = mount(pane);
		select(shape('a'));
		section('fill').shadowRoot!.querySelector('summary')!.click();
		expect(section('fill').open).toBe(false);
		select(shape('b'));
		expect(section('fill').open).toBe(false);
		expect(pane.isOpen('shape', { id: 'fill', labelKey: '', defaultOpen: true })).toBe(false);
	});

	it('expands and focuses a requested section', () => {
		vi.useFakeTimers({ toFake: ['requestAnimationFrame'] });
		try {
			const pane = createFormatPaneController();
			const { select } = mount(pane);
			select(shape('a'));
			pane.requestFormatPane('sizePosition', { focus: true });
			expect(section('sizePosition').open).toBe(true);
			vi.advanceTimersToNextFrame();
			const summary = section('sizePosition').shadowRoot!.querySelector('summary');
			expect(section('sizePosition').shadowRoot!.activeElement).toBe(summary);
		} finally {
			vi.useRealTimers();
		}
	});

	it('gives the shown value of a mixed field to the selection as one edit', () => {
		const { select, handlers } = mount(createFormatPaneController());
		const a = shape('a', '#ff0000');
		const b = shape('b', '#00ff00');
		select(a, [a, b]);
		section('fill').shadowRoot!.querySelector<HTMLButtonElement>('.mixed button')!.click();
		expect(handlers.patchSelectedElement).toHaveBeenCalledOnce();
		const [patch] = vi.mocked(handlers.patchSelectedElement).mock.calls[0]!;
		const [other] = planFormatFanOut(a, patch, [a, b]);
		expect(other).toMatchObject({ id: 'b', patch: { shapeStyle: { fillColor: '#ff0000' } } });
	});

	it('formats every cell of a table from its Font section', () => {
		const { select, handlers } = mount(createFormatPaneController());
		const cells = ['a', 'b'].map((text) => ({ text }));
		const table = {
			...shape('t'),
			type: 'table',
			tableData: { columnWidths: [0.5, 0.5], rows: [{ cells }] },
		} as unknown as TablePptxElement;
		select(table);
		expect(shownIds()).toContain('font');
		const bold = section('font').querySelector<HTMLInputElement>(
			'[data-testid="table-text-bold"]',
		)!;
		bold.checked = true;
		bold.dispatchEvent(new Event('change', { bubbles: true }));
		const [patch] = vi.mocked(handlers.patchSelectedElement).mock.calls[0]!;
		const written = (patch as TablePptxElement).tableData!.rows[0]!.cells;
		expect(written.map((cell) => cell.style?.bold)).toEqual([true, true]);
	});

	it('sets the spacing of the selected table cells, or of every cell without any', () => {
		const { inspector, handlers } = mount(createFormatPaneController());
		const cells = ['a', 'b'].map((text) => ({ text }));
		const table = {
			...shape('t'),
			type: 'table',
			tableData: { columnWidths: [0.5, 0.5], rows: [{ cells }] },
		} as unknown as TablePptxElement;
		const spacing = (cell: { row: number; column: number } | null) => {
			inspector.update({ selection: [table], ...buildInspectorState(table, cell) });
			const field = inspector.el.querySelector<HTMLInputElement>(
				'[data-testid="table-paragraph-spaceBefore"]',
			)!;
			field.value = '6';
			field.dispatchEvent(new Event('change', { bubbles: true }));
			const [patch] = vi.mocked(handlers.patchSelectedElement).mock.calls.at(-1)!;
			return (patch as TablePptxElement).tableData!.rows[0]!.cells.map((one) => one.paragraphs);
		};
		const spaced = [{ paragraphSpacingBefore: 8 }];
		expect(spacing({ row: 0, column: 1 })).toEqual([undefined, spaced]);
		expect(inspector.el.textContent).toContain('pptx.formatPane.selectedCells');
		expect(spacing(null)).toEqual([spaced, spaced]);
	});

	it('drops Size and position and tags differing values for a multi-selection', () => {
		const { select } = mount(createFormatPaneController());
		const a = shape('a', '#ff0000');
		select(a, [a, shape('b', '#00ff00')]);
		expect(shownIds()).not.toContain('sizePosition');
		expect(section('fill').mixed).toBe(true);
		expect(section('outline').mixed).toBe(false);
	});
});

it('says that a number box and a drop-down are mixed, and gives the first dash to all', () => {
	const { select, handlers } = mount(createFormatPaneController());
	const setShapeStyle = vi.fn();
	Object.assign(handlers, { setShapeStyle });
	const line = (id: string, strokeWidth: number, strokeDash: string) =>
		({ ...shape(id), shapeStyle: { strokeWidth, strokeDash } }) as PptxElement;
	const a = line('a', 2, 'solid');
	const b = line('b', 5, 'dash');
	select(a, [a, b]);
	const outline = section('outline');
	const width = outline.querySelector<HTMLInputElement>('[data-testid="line-width"]')!;
	expect(width.value).toBe('');
	expect(width.getAttribute('aria-description')).toBe('pptx.formatPane.mixed');
	const dash = outline.querySelector<HTMLSelectElement>('[data-testid="line-dash"]')!;
	expect(dash.value).toBe('');
	const { shadowRoot } = dash;
	shadowRoot!.querySelector<HTMLElement>('button[role="combobox"]')!.click();
	shadowRoot!.querySelector<HTMLElement>('[data-index="0"]')!.click();
	expect(setShapeStyle.mock.calls).toEqual([[{ strokeDash: 'solid' }]]);
});

it('crosses out the fill colour the selection disagrees on', () => {
	const { select } = mount(createFormatPaneController());
	const a = shape('a', '#ff0000');
	select(a, [a, shape('b', '#00ff00')]);
	const fill = section('fill');
	const color = fill.querySelector<HTMLInputElement>('input[type="color"]')!;
	expect(color.dataset.mixed).toBe('');
	expect(color.getAttribute('aria-description')).toBeTruthy();
});
