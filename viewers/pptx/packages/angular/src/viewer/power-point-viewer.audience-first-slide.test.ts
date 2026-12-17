/**
 * The presenter answers the audience tab's `audience-ready` with its current slide, which can
 * arrive before the tab has parsed its own copy of the deck. Angular adopted that index into an
 * empty show (the overlay's `syncFromHost` drops it) and the load then reset the slide, so the
 * room saw slide 1 until the presenter moved on.
 */
import { TestBed } from '@angular/core/testing';
import type { ComponentFixture } from '@angular/core/testing';
import { By } from '@angular/platform-browser';
import { BrowserTestingModule, platformBrowserTesting } from '@angular/platform-browser/testing';
import { provideTranslateService } from '@ngx-translate/core';
import { PRESENTATION_MESSAGE_ORIGIN } from 'ooxml-ui/pptx';
import type { PresenterSessionChannel } from 'ooxml-ui/pptx';
import { PptxHandler } from 'pptx-viewer-core';
import { afterEach, beforeAll, describe, expect, it, vi } from 'vitest';

import { resolveViewerComponentResources } from './component-resources.test-support';
import { PowerPointViewerComponent } from './power-point-viewer.component';
import { PresentationOverlayComponent } from './presentation-overlay.component';
import { declareSignalFields } from './signal-inputs.test-support';

beforeAll(async () => {
	declareSignalFields(PowerPointViewerComponent, import.meta.dirname);
	TestBed.initTestEnvironment(BrowserTestingModule, platformBrowserTesting());
	await resolveViewerComponentResources();
});

afterEach(() => {
	TestBed.resetTestingModule();
	window.location.hash = '';
	document.body.replaceChildren();
	localStorage.clear();
	vi.restoreAllMocks();
});

async function sampleDeck(): Promise<Uint8Array> {
	const { handler, data } = await PptxHandler.create({ initialSlideCount: 3 });
	try {
		return await handler.save(data.slides);
	} finally {
		handler.dispose();
	}
}

type Viewer = ComponentFixture<PowerPointViewerComponent>;

async function settle(fixture: Viewer, done: () => boolean): Promise<void> {
	for (let attempt = 0; attempt < 200 && !done(); attempt += 1) {
		fixture.detectChanges();
		await fixture.whenStable();
		await new Promise((resolve) => {
			setTimeout(resolve, 20);
		});
	}
}

/** The slide the audience's show overlay is on (`-1` before it mounts). */
function shownIndex(fixture: Viewer): number {
	const overlay = fixture.debugElement.query(By.directive(PresentationOverlayComponent));
	const instance = overlay?.componentInstance as { currentIndex?: () => number } | undefined;
	return instance?.currentIndex?.() ?? -1;
}

describe('angular audience display first slide', { timeout: 60_000 }, () => {
	it('shows the presenter slide that arrived before the deck had parsed', async () => {
		window.location.hash = '#pptx-audience&nonce=first-1';
		const listeners: ((event: MessageEvent) => void)[] = [];
		const channel: PresenterSessionChannel = {
			postMessage: vi.fn(),
			addEventListener: (_type, listener) => {
				listeners.push(listener);
			},
			removeEventListener: vi.fn(),
			close: vi.fn(),
		};
		const deck = await sampleDeck();
		let releaseDeck: () => void = () => undefined;
		const deckReady = new Promise<void>((resolve) => {
			releaseDeck = resolve;
		});
		TestBed.configureTestingModule({ providers: [provideTranslateService()] });
		const fixture = TestBed.createComponent(PowerPointViewerComponent);
		document.body.append(fixture.nativeElement as HTMLElement);
		const loaded = vi.fn();
		fixture.componentInstance.load.subscribe(loaded);
		fixture.componentRef.setInput('googleFonts', false);
		fixture.componentRef.setInput('presenterSession', {
			loadDeck: async () => {
				await deckReady;
				return deck;
			},
			channel,
		});
		await settle(fixture, () => listeners.length > 0);

		for (const listener of listeners) {
			listener(
				new MessageEvent('message', {
					data: {
						origin: PRESENTATION_MESSAGE_ORIGIN,
						type: 'presenter-state',
						sessionId: 'first-1',
						snapshot: {
							slideIndex: 2,
							buildStep: 0,
							sequence: 1,
							blackout: 'none',
							paused: false,
							elapsedMs: 0,
						},
					},
				}),
			);
		}
		fixture.detectChanges();
		releaseDeck();
		await settle(fixture, () => loaded.mock.calls.length > 0 && shownIndex(fixture) === 2);
		expect(loaded).toHaveBeenCalledTimes(1);
		expect(shownIndex(fixture)).toBe(2);
	});
});
