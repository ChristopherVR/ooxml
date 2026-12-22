/** Only the viewer's own commands ask about unsaved changes: the host decides what it hands over. */
import { TestBed } from '@angular/core/testing';
import { BrowserTestingModule, platformBrowserTesting } from '@angular/platform-browser/testing';
import { provideTranslateService } from '@ngx-translate/core';
import { PptxHandler } from 'pptx-viewer-core';
import { afterEach, beforeAll, expect, it } from 'vitest';

import { resolveViewerComponentResources } from './component-resources.test-support';
import { PowerPointViewerComponent } from './power-point-viewer.component';
import { declareSignalFields } from './signal-inputs.test-support';

beforeAll(async () => {
	declareSignalFields(PowerPointViewerComponent, import.meta.dirname);
	TestBed.initTestEnvironment(BrowserTestingModule, platformBrowserTesting());
	await resolveViewerComponentResources();
});

afterEach(() => {
	TestBed.resetTestingModule();
	document.body.replaceChildren();
	localStorage.clear();
});

async function deck(initialSlideCount: number): Promise<Uint8Array> {
	const { handler, data } = await PptxHandler.create({ initialSlideCount });
	try {
		return await handler.save(data.slides);
	} finally {
		handler.dispose();
	}
}

it('never asks a host that hands over other content', { timeout: 60_000 }, async () => {
	TestBed.configureTestingModule({ providers: [provideTranslateService()] });
	const fixture = TestBed.createComponent(PowerPointViewerComponent);
	const viewer = fixture.componentInstance;
	document.body.append(fixture.nativeElement as HTMLElement);
	const slideCount = async (count: number) => {
		for (let attempt = 0; attempt < 200 && viewer.getSlideCount() !== count; attempt += 1) {
			fixture.detectChanges();
			await fixture.whenStable();
			await new Promise((resolve) => setTimeout(resolve, 20));
		}
		expect(viewer.getSlideCount()).toBe(count);
	};
	fixture.componentRef.setInput('googleFonts', false);
	fixture.componentRef.setInput('canEditInput', true);
	fixture.componentRef.setInput('content', await deck(2));
	await slideCount(2);
	viewer.addSlide(0);
	await slideCount(3);
	expect(viewer.isDirty()).toBe(true);

	fixture.componentRef.setInput('content', await deck(5));
	await slideCount(5);
	expect(document.querySelector('office-ui-message-dialog')).toBeNull();
});
