/** The character fields of the Format pane keep to the words that were selected in the text. */
import { computed, Injector, runInInjectionContext, signal } from '@angular/core';
import type { PptxElement, TextSegment } from 'pptx-viewer-core';
import { afterEach, expect, it } from 'vitest';

import { EditorStateService } from './editor-state.service';
import { InspectorPanelComponent } from './inspector-panel.component';
import { IsMobileService } from './is-mobile';
import { FormatSelectionService } from './live-paragraph-style';
import { RecentColorsService } from './recent-colors.service';

/** Select "words" in the text of the box, then press in the Format pane, which ends the edit. */
function goToPane(): void {
	const surface = document.createElement('div');
	surface.dataset.inlineEditor = '';
	surface.textContent = 'two words';
	const pane = document.createElement('div');
	pane.dataset.pptxInspector = '';
	document.body.append(surface, pane);
	window.getSelection()!.setBaseAndExtent(surface.firstChild!, 4, surface.firstChild!, 9);
	pane.dispatchEvent(new Event('pointerdown', { bubbles: true, composed: true }));
	window.getSelection()!.removeAllRanges();
	surface.remove();
	pane.remove();
}

/** Go back to the slide, which lets go of the words. */
function goToSlide(): void {
	const viewport = document.createElement('div');
	viewport.dataset.pptxViewport = '';
	document.body.append(viewport);
	viewport.dispatchEvent(new Event('pointerdown', { bubbles: true, composed: true }));
	viewport.remove();
}

const box = (): PptxElement =>
	({
		id: 'a',
		type: 'text',
		x: 0,
		y: 0,
		width: 100,
		height: 50,
		text: 'two words',
		textStyle: { color: '#111111', fontSize: 24 },
		textSegments: [{ text: 'two words', style: { fontSize: 24 } }],
	}) as unknown as PptxElement;
/** The size and colour of each run. */
const runs = (element: PptxElement) =>
	(element as { textSegments?: TextSegment[] }).textSegments!.map(({ text, style }) => [
		text,
		style.fontSize,
		style.color,
	]);

/** The parts of the panel its template reads and calls. */
interface PanelTemplate {
	characterSeed(): { textColor: string; fontSize: number };
	currentBold(): boolean;
	onBoldToggle(): void;
	onFontSizeChange(event: Event): void;
	textColorInput: { input(hex: string): void; change(hex: string): void };
}

afterEach(goToSlide);

it('changes and shows those words', () => {
	const editor = new EditorStateService();
	editor.setSlides([{ id: 's1', rId: 'r1', slideNumber: 1, elements: [box()] }]);
	editor.select(['a']);
	const recentColors = { recent: signal<string[]>([]), push: () => {} };
	const component = runInInjectionContext(
		Injector.create({
			providers: [
				{ provide: EditorStateService, useValue: editor },
				{ provide: RecentColorsService, useValue: recentColors },
				{ provide: IsMobileService, useValue: { isMobile: () => false } },
				FormatSelectionService,
			],
		}),
		() => new InspectorPanelComponent(),
	);
	const current = () => editor.slides()[0]!.elements[0]!;
	Object.assign(component, {
		element: computed(current),
		slideIndex: signal(0),
		canEdit: signal(true),
	});
	const panel = component as unknown as PanelTemplate;
	expect(panel.characterSeed()).toMatchObject({ textColor: '#111111', fontSize: 18 });
	goToPane();
	const input = document.createElement('input');
	input.value = '30';
	input.addEventListener('change', (event) => panel.onFontSizeChange(event));
	input.dispatchEvent(new Event('change'));
	panel.onBoldToggle();
	panel.textColorInput.input('#ff0000');
	// The drag shows the shade on those words.
	expect(runs(current())[1]).toEqual(['words', 40, '#ff0000']);
	panel.textColorInput.change('#ff0000');
	expect(runs(current())).toEqual([
		['two ', 24, undefined],
		['words', 40, '#ff0000'],
	]);
	expect(panel.characterSeed()).toEqual({ textColor: '#ff0000', fontSize: 30 });
	expect(panel.currentBold()).toBe(true);
	goToSlide();
	expect(panel.characterSeed()).toMatchObject({ fontSize: 18 });
	expect(panel.currentBold()).toBe(false);
});
