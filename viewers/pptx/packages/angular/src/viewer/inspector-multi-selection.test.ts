// @vitest-fresh-modules: the held paragraphs follow the page through listeners installed once per
// module instance, and a shared worker removes document listeners between files.
/**
 * The Format pane over two selected elements: the real inspector (constructed in
 * an injector, see `inspector-colour-live-preview.test.ts`) over a real editor,
 * fed by the real panels. The primary and the other get what the shared planner
 * makes of the same change, in one undo step.
 */
import { computed, Injector, runInInjectionContext, signal } from '@angular/core';
import type { OutputEmitterRef } from '@angular/core';
import {
	buildQuickStylesGallery,
	createLiveParagraphs,
	formatEditPatch,
	heldParagraphs,
	SHAPE_QUICK_STYLES,
} from 'ooxml-ui/pptx';
import type { PptxElement, PptxSlide, TablePptxElement, TextSegment } from 'pptx-viewer-core';
import { describe, expect, it } from 'vitest';

import { componentSource } from './component-source.test-support';
import { EditorStateService } from './editor-state.service';
import { EffectsPanelComponent } from './effects-panel.component';
import { InspectorPanelComponent } from './inspector-panel.component';
import { IsMobileService } from './is-mobile';
import { FormatSelectionService } from './live-paragraph-style';
import { RecentColorsService } from './recent-colors.service';
import { patchTextStyle } from './ribbon-text-helpers';
import { ShapeAuthoringPanelComponent } from './shape-authoring-panel.component';
import { ShapeFillSectionComponent } from './shape-fill-section.component';
import { TableSelectionService } from './table-selection.service';
import {
	colorInputEvent,
	fireTemplateEvent,
	templateEventBindings,
} from './template-events.test-support';

interface Facts {
	shapeStyle: Record<string, unknown>;
	textStyle: Record<string, unknown>;
	textSegments: { style: Record<string, unknown> }[];
}

const shape = (id: string, shapeStyle: Record<string, unknown> = {}): PptxElement =>
	({
		id,
		type: 'shape',
		shapeType: 'rect',
		x: 0,
		y: 0,
		width: 10,
		height: 10,
		text: 'hi',
		textStyle: { color: '#000000' },
		textSegments: [{ text: 'hi', style: { color: '#123456' } }],
		shapeStyle,
	}) as unknown as PptxElement;

const source = (file: string): string => componentSource(import.meta.dirname, file);

function harness(elements: PptxElement[], cells = new TableSelectionService()) {
	const editor = new EditorStateService();
	editor.setSlides([{ id: 's1', rId: 'r1', slideNumber: 1, elements } as PptxSlide]);
	editor.selectedIds.set(elements.map((el) => el.id));
	const inject = <T>(build: () => T): T =>
		runInInjectionContext(
			Injector.create({
				providers: [
					{ provide: EditorStateService, useValue: editor },
					{ provide: RecentColorsService, useValue: { recent: signal([]), push: () => {} } },
					{ provide: IsMobileService, useValue: { isMobile: () => false } },
					FormatSelectionService,
					{ provide: TableSelectionService, useValue: cells },
				],
			}),
			build,
		);
	const primary = computed(() => editor.slides()[0]!.elements[0]!);
	const panel = inject(() => new InspectorPanelComponent());
	Object.assign(panel, { element: primary, slideIndex: signal(0), canEdit: signal(true) });
	/** A panel of the Format pane whose `patch` output the inspector commits. */
	const child = <T>(build: () => T, element: () => PptxElement = primary): T => {
		const component = inject(build);
		Object.assign(component as object, { element, disabled: signal(false) });
		(component as unknown as { patch: OutputEmitterRef<unknown> }).patch.subscribe((patch) =>
			(panel as unknown as { onPatch(patch: unknown): void }).onPatch(patch),
		);
		return component;
	};
	const facts = (): Facts[] => editor.slides()[0]!.elements as unknown as Facts[];
	return { editor, panel, child, facts };
}

describe('the Angular Format pane over a multi-selection', () => {
	it('leaves the gradient of the other alone when the transparency changes', () => {
		const { child, facts } = harness([
			shape('a', { fillColor: '#111111', fillMode: 'solid' }),
			shape('b', { fillMode: 'gradient' }),
		]);
		fireTemplateEvent(
			child(() => new ShapeFillSectionComponent()),
			templateEventBindings(source('shape-fill-section.component.ts'), '<pptx-inspector-fields'),
			'patch',
			{ fillOpacity: 0.4 },
		);
		expect(facts().map((el) => [el.shapeStyle.fillMode, el.shapeStyle.fillOpacity])).toEqual([
			['solid', 0.4],
			['gradient', 0.4],
		]);
	});

	it('gives both the line width of a Quick Style, as one undo step', () => {
		const { editor, child, facts } = harness([
			shape('a', { strokeWidth: 4 }),
			shape('b', { strokeWidth: 6 }),
		]);
		fireTemplateEvent(
			child(() => new ShapeAuthoringPanelComponent()),
			templateEventBindings(
				source('shape-authoring-panel.component.ts'),
				'<pptx-ui-ribbon-gallery',
			),
			'gallery-pick',
			{ detail: { itemId: buildQuickStylesGallery().sections[0]!.items[0]!.id } },
		);
		for (const el of facts()) {
			expect(el.shapeStyle).toMatchObject(SHAPE_QUICK_STYLES[0]!.style);
		}
		editor.undo();
		expect(facts().map((el) => el.shapeStyle.strokeWidth)).toEqual([4, 6]);
	});

	it('settles an effect colour drag on both, though the inspector still shows the last shade', () => {
		const { editor, panel, child, facts } = harness([
			shape('a', { glowColor: '#ff0000', glowRadius: 8 }),
			shape('b', { glowColor: '#0000ff', glowRadius: 2 }),
		]);
		// Change detection has not run since the last previewed shade was put back.
		const stale = shape('a', { glowColor: '#00ff00', glowRadius: 8 });
		Object.assign(panel, { element: () => stale });
		fireTemplateEvent(
			child(
				() => new EffectsPanelComponent(),
				() => stale,
			),
			templateEventBindings(source('effects-panel.component.ts'), '<pptx-inspector-fields'),
			'patch',
			{ glowColor: '#00ff00' },
		);
		expect(facts().map((el) => el.shapeStyle)).toEqual([
			{ glowColor: '#00ff00', glowRadius: 8 },
			{ glowColor: '#00ff00', glowRadius: 2 },
		]);
		editor.undo();
		expect(facts().map((el) => el.shapeStyle.glowColor)).toEqual(['#ff0000', '#0000ff']);
	});

	it.each([1, 2])('puts a text colour on the runs of each of %i selected elements', (count) => {
		const { editor, panel, facts } = harness([shape('a'), shape('b')].slice(0, count));
		const bindings = templateEventBindings(
			source('inspector-panel.component.ts'),
			'id="insp-text-color"',
		);
		for (const type of ['input', 'change'] as const) {
			fireTemplateEvent(panel, bindings, type, colorInputEvent(type, '#ff00ff'));
		}
		for (const el of facts()) {
			expect(el.textStyle.color).toBe('#ff00ff');
			expect(el.textSegments[0]!.style.color).toBe('#ff00ff');
		}
		editor.undo();
		expect(facts().map((el) => el.textSegments[0]!.style.color)).not.toContain('#ff00ff');
	});

	it('reaches the runs from the Home ribbon too', () => {
		const { editor, facts } = harness([shape('a')]);
		patchTextStyle(editor, 0, editor.slides()[0]!.elements[0]!, { color: '#ff0000' });
		expect(facts()[0]!.textSegments[0]!.style.color).toBe('#ff0000');
	});
});

const withSecond = (text: string) =>
	({
		...shape('a'),
		text: `One\n${text}`,
		textStyle: {},
		textSegments: [
			{ text: 'One', style: {} },
			{ text: '\n', style: {}, isParagraphBreak: true },
			{ text, style: {} },
		],
	}) as PptxElement;

it.each([
	['formats the paragraph that was being edited before a click into the pane', 'Two', 'center'],
	['writes nothing when that paragraph is gone', 'Rewritten here', undefined],
])('%s', (_, second, align) => {
	createLiveParagraphs();
	const box = withSecond(second);
	const surface = document.createElement('div');
	surface.setAttribute('data-inline-editor', '');
	surface.innerHTML = '<div>One</div><div>Two</div>';
	const pane = document.createElement('div');
	pane.setAttribute('data-pptx-inspector', '');
	document.body.append(surface, pane);
	window.getSelection()!.collapse(surface.lastElementChild!.firstChild, 1);
	pane.dispatchEvent(new Event('pointerdown', { bubbles: true }));
	surface.remove();
	expect(heldParagraphs(withSecond('Two'))).toBeDefined();
	const { editor, panel } = harness([box]);
	try {
		(panel as unknown as { onPatch(patch: Partial<PptxElement>): void }).onPatch(
			formatEditPatch(box, { textStyle: { align: 'center' } }),
		);
	} finally {
		const slide = document.createElement('div');
		slide.setAttribute('data-pptx-viewport', '');
		document.body.append(slide);
		slide.dispatchEvent(new Event('pointerdown', { bubbles: true }));
		slide.remove();
		pane.remove();
	}
	const [written] = editor.slides()[0]!.elements as unknown as { textSegments: TextSegment[] }[];
	expect(written!.textSegments.map((run) => run.paragraphProperties?.align)).toEqual([
		undefined,
		undefined,
		align,
	]);
	expect(editor.canUndo()).toBe(align !== undefined);
});

it('sets the spacing of the selected table cells, or of every cell without any', () => {
	const cells = new TableSelectionService();
	const table = {
		...shape('t'),
		type: 'table',
		tableData: { columnWidths: [0.5, 0.5], rows: [{ cells: [{ text: 'a' }, { text: 'b' }] }] },
	} as unknown as TablePptxElement;
	const { editor, panel } = harness([table], cells);
	const type = (paragraphSpacingBefore: number) => {
		fireTemplateEvent(
			panel,
			templateEventBindings(source('inspector-panel.component.ts'), '"tableParagraphFields()"'),
			'patch',
			{ paragraphSpacingBefore },
		);
		const written = editor.slides()[0]!.elements[0] as TablePptxElement;
		return written.tableData!.rows[0]!.cells.map((cell) => cell.paragraphs);
	};
	const { tableParagraphFields } = panel as unknown as {
		tableParagraphFields(): readonly { labelKey?: string }[];
	};
	cells.selectCell('t', 0, 1);
	expect(tableParagraphFields()[0]!.labelKey).toBe('pptx.formatPane.selectedCells');
	expect(type(8)).toEqual([undefined, [{ paragraphSpacingBefore: 8 }]]);
	cells.selection.set(null);
	expect(tableParagraphFields()[0]!.labelKey).toBeUndefined();
	const every = [{ paragraphSpacingBefore: 4 }];
	expect(type(4)).toEqual([every, every]);
});
