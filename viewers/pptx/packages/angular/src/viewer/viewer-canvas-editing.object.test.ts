import { Injector, runInInjectionContext } from '@angular/core';
import { openSlideObject } from 'ooxml-ui/pptx';
import type { PptxElement, PptxSlide } from 'pptx-viewer-core';
import { expect, it, onTestFinished, vi } from 'vitest';

import { CollaborationService } from './collaboration.service';
import { EditorStateService } from './editor-state.service';
import { ViewerCanvasEditingService } from './viewer-canvas-editing.service';
import { ViewerDialogsService } from './viewer-dialogs.service';
import { ViewerFormatPainterService } from './viewer-format-painter.service';

vi.mock(import('ooxml-ui/pptx'), async (original) => ({
	...(await original()),
	openSlideObject: vi.fn((_from, element) => element?.type === 'ole'),
}));

it('opens an embedded file instead of editing text, and stores its edit as one step', () => {
	onTestFinished(() => void vi.mocked(openSlideObject).mockClear());
	const box = { x: 0, y: 0, width: 10, height: 10 };
	const slide = {
		id: 'slide',
		rId: 'rId1',
		slideNumber: 1,
		elements: [
			{ ...box, id: 'object', type: 'ole' },
			{ ...box, id: 'text', type: 'text', text: 'Text' },
		] as PptxElement[],
	} as PptxSlide;
	const state = new EditorStateService();
	state.setSlides([slide]);
	const injector = Injector.create({
		providers: [
			{ provide: EditorStateService, useValue: state },
			{ provide: ViewerDialogsService, useValue: {} },
			{ provide: ViewerFormatPainterService, useValue: {} },
			{ provide: CollaborationService, useValue: {} },
		],
	});
	const canvas = runInInjectionContext(injector, () => new ViewerCanvasEditingService());
	canvas.bind({
		canEdit: () => true,
		activeSlide: () => state.slides()[0],
		activeSlideIndex: () => 0,
		activeTemplateElements: () => [],
	});
	canvas.onTextEditStart('object');
	expect(canvas.editingId()).toBeNull();
	const [, , ports] = vi.mocked(openSlideObject).mock.lastCall!;
	ports.update('object', { oleEmbeddedData: 'new' });
	expect(ports.find('object')).toMatchObject({ oleEmbeddedData: 'new' });
	state.undo();
	expect(ports.find('object')).not.toHaveProperty('oleEmbeddedData');

	canvas.onTextEditStart('text');
	expect(canvas.editingId()).toBe('text');
});
