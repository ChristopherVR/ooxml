/** A running show offers the media control bar when the deck keeps Show Media Controls on. */
import { signal, ViewChild } from '@angular/core';
import { TestBed } from '@angular/core/testing';
import { BrowserTestingModule, platformBrowserTesting } from '@angular/platform-browser/testing';
import { provideTranslateService } from '@ngx-translate/core';
import type { PptxElement } from 'pptx-viewer-core';
import { afterEach, beforeAll, beforeEach, describe, expect, it, vi } from 'vitest';

import { resolveViewerComponentResources } from './component-resources.test-support';
import { LoadContentService } from './load-content.service';
import { MediaRendererComponent } from './media-renderer.component';
import { declareSignalFields } from './signal-inputs.test-support';

beforeAll(async () => {
	declareSignalFields(MediaRendererComponent, import.meta.dirname);
	// Plain JIT does not see `viewChild()` either: declare the query as the Angular CLI does.
	ViewChild('mediaEl', { isSignal: true } as never)(MediaRendererComponent.prototype, 'mediaElRef');
	TestBed.initTestEnvironment(BrowserTestingModule, platformBrowserTesting());
	await resolveViewerComponentResources();
});

beforeEach(() => {
	vi.spyOn(HTMLMediaElement.prototype, 'play').mockResolvedValue();
	vi.spyOn(HTMLMediaElement.prototype, 'pause').mockImplementation(() => {});
});

afterEach(() => {
	TestBed.resetTestingModule();
	vi.restoreAllMocks();
});

const video = {
	type: 'media',
	id: 'v1',
	mediaType: 'video',
	mediaData: 'data:video/mp4;base64,AAAA',
	x: 0,
	y: 0,
	width: 100,
	height: 100,
} as unknown as PptxElement;

function present(showMediaControls: boolean | undefined): HTMLElement | null {
	TestBed.configureTestingModule({
		providers: [
			provideTranslateService(),
			{
				provide: LoadContentService,
				useValue: { presentationProperties: signal({ showMediaControls }) },
			},
		],
	});
	const fixture = TestBed.createComponent(MediaRendererComponent);
	fixture.componentRef.setInput('element', video);
	fixture.componentRef.setInput('interactive', false);
	fixture.componentRef.setInput('presenting', true);
	fixture.componentRef.setInput('selected', true);
	fixture.detectChanges();
	TestBed.tick();
	return (fixture.nativeElement as HTMLElement).querySelector<HTMLElement>('[data-pptx-media-bar]');
}

describe('show media controls (Angular)', () => {
	it('offers the bar in a show when the deck says nothing, at rest until hovered', () => {
		expect(present(undefined)?.hidden).toBe(true);
	});

	it('offers none when the deck turns the option off', () => {
		expect(present(false)).toBeNull();
	});
});
