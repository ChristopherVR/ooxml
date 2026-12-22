import { readFileSync } from 'node:fs';

import { NgStyle } from '@angular/common';
import { NO_ERRORS_SCHEMA, signal } from '@angular/core';
import { TestBed } from '@angular/core/testing';
import { BrowserTestingModule, platformBrowserTesting } from '@angular/platform-browser/testing';
import { provideTranslateService, TranslatePipe, TranslateService } from '@ngx-translate/core';
import { editorThumbnailStep } from 'ooxml-ui/pptx';
import type { PptxSlide } from 'pptx-viewer-core';
import { afterEach, beforeAll, expect, test } from 'vitest';

import { translationsEn } from '../../../../../../src/ui/src/pptx/i18n/translations-en';
import { resolveViewerComponentResources } from './component-resources.test-support';
import { EditorStateService } from './editor-state.service';
import { SlidesPanelComponent } from './slides-panel.component';

beforeAll(async () => {
	TestBed.initTestEnvironment(BrowserTestingModule, platformBrowserTesting());
	await resolveViewerComponentResources();
});
afterEach(() => TestBed.resetTestingModule());

const deck = (length: number): PptxSlide[] =>
	Array.from(
		{ length },
		(_, i) => ({ id: `s${i}`, slideNumber: i + 1, elements: [] }) as unknown as PptxSlide,
	);

function openRail(length: number) {
	TestBed.configureTestingModule({
		imports: [SlidesPanelComponent],
		providers: [provideTranslateService({ fallbackLang: 'en' }), EditorStateService],
	});
	TestBed.overrideComponent(SlidesPanelComponent, {
		set: {
			templateUrl: '',
			template: readFileSync(`${import.meta.dirname}/slides-panel.component.html`, 'utf8'),
			styleUrl: '',
			styles: [readFileSync(`${import.meta.dirname}/slides-panel.component.css`, 'utf8')],
			imports: [NgStyle, TranslatePipe],
			schemas: [NO_ERRORS_SCHEMA],
		},
	});
	TestBed.inject(TranslateService).setTranslation('en', translationsEn);
	TestBed.inject(TranslateService).use('en');
	const editor = TestBed.inject(EditorStateService);
	editor.setSlides(deck(length));
	const fixture = TestBed.createComponent(SlidesPanelComponent);
	// Plain JIT does not discover signal-input metadata; supply the inputs directly.
	const activeIndex = signal(0);
	Object.assign(fixture.componentInstance, {
		canvasSize: signal({ width: 960, height: 540 }),
		activeIndex,
	});
	fixture.detectChanges();
	const root = fixture.nativeElement as HTMLElement;
	const list = root.querySelector<HTMLElement>('[data-pptx-chrome="slide-list"]')!;
	return { fixture, editor, activeIndex, root, list };
}

test('follows scrolling in the next frame, building the rows that entered', async () => {
	const { fixture, root, list } = openRail(100);
	const row = (n: number) => root.querySelector(`[aria-label="Go to slide ${n}"]`);
	expect(row(61)).toBeNull();
	list.scrollTop = 59 * editorThumbnailStep(960, 540);
	list.dispatchEvent(new Event('scroll'));
	await new Promise<void>((resolve) => {
		requestAnimationFrame(() => resolve());
	});
	fixture.detectChanges();
	expect(row(61)).not.toBeNull();
	expect(row(1)).toBeNull();
	fixture.destroy();
});

test('moves for a new current slide, not when the rest of a long deck arrives', () => {
	const { fixture, editor, activeIndex, list } = openRail(20);
	list.scrollTop = 1500;
	editor.setSlides(deck(80));
	fixture.detectChanges();
	expect(list.scrollTop).toBe(1500);
	activeIndex.set(1);
	fixture.detectChanges();
	expect(list.scrollTop).toBeLessThan(200);
	fixture.destroy();
});
