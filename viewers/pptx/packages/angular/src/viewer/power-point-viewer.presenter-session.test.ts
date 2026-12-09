/**
 * Issue #897: the `presenterSession` input reaches the shared presenter-session controller on
 * both sides, so a viewer in an opaque-origin sandboxed frame can run an audience window over
 * the host's own transport.
 */
import { TestBed } from '@angular/core/testing';
import type { ComponentFixture } from '@angular/core/testing';
import { BrowserTestingModule, platformBrowserTesting } from '@angular/platform-browser/testing';
import { provideTranslateService } from '@ngx-translate/core';
import type { PresenterSessionChannel } from 'ooxml-ui/pptx';
import { PptxHandler } from 'pptx-viewer-core';
import { afterEach, beforeAll, describe, expect, it, vi } from 'vitest';

import { resolveViewerComponentResources } from './component-resources.test-support';
import { PowerPointViewerComponent } from './power-point-viewer.component';
import { PresenterWindowService } from './presenter-window.service';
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
	const { handler, data } = await PptxHandler.create({ initialSlideCount: 2 });
	try {
		return await handler.save(data.slides);
	} finally {
		handler.dispose();
	}
}

function hostChannel(): PresenterSessionChannel & { posted: unknown[] } {
	const posted: unknown[] = [];
	return {
		posted,
		postMessage: (message) => void posted.push(message),
		addEventListener: vi.fn(),
		removeEventListener: vi.fn(),
		close: vi.fn(),
	};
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

describe('angular viewer presenterSession input', { timeout: 60_000 }, () => {
	it('audience: loads the deck through loadDeck and listens on the host channel', async () => {
		window.location.hash = '#pptx-audience&nonce=session-1';
		const deck = await sampleDeck();
		const loadDeck = vi.fn(async () => deck);
		const channel = hostChannel();
		TestBed.configureTestingModule({ providers: [provideTranslateService()] });
		const fixture = TestBed.createComponent(PowerPointViewerComponent);
		document.body.append(fixture.nativeElement as HTMLElement);
		const loaded = vi.fn();
		fixture.componentInstance.load.subscribe(loaded);
		fixture.componentRef.setInput('googleFonts', false);
		fixture.componentRef.setInput('presenterSession', { loadDeck, channel });
		await settle(fixture, () => loaded.mock.calls.length > 0);
		expect(loadDeck).toHaveBeenCalledWith('session-1');
		expect(loaded).toHaveBeenCalledTimes(1);
		expect(channel.addEventListener).toHaveBeenCalledWith('message', expect.any(Function));
		expect(channel.posted).toContainEqual(
			expect.objectContaining({ type: 'audience-ready', sessionId: 'session-1' }),
		);
	});

	it('presenter: hands the deck to storeDeck and reports a failed hand-off as an error', async () => {
		const popup = { closed: false, close: vi.fn(), location: { replace: vi.fn() } };
		popup.close.mockImplementation(() => {
			popup.closed = true;
		});
		vi.spyOn(window, 'open').mockReturnValue(popup as unknown as Window);
		const storeDeck = vi.fn(() => Promise.reject(new Error('no storage')));
		TestBed.configureTestingModule({ providers: [provideTranslateService()] });
		const fixture = TestBed.createComponent(PowerPointViewerComponent);
		const errors = vi.fn();
		fixture.componentInstance.error.subscribe(errors);
		fixture.componentRef.setInput('presenterSession', { storeDeck, channel: hostChannel() });
		fixture.detectChanges();
		const presenterWindow = TestBed.inject(PresenterWindowService);
		expect(presenterWindow.openAudienceWindow(new Uint8Array([1, 2]), 0)).toBe(true);
		await vi.waitFor(() => expect(errors).toHaveBeenCalled());
		expect(storeDeck).toHaveBeenCalledWith(expect.any(String), new Uint8Array([1, 2]), {
			audienceWindow: popup,
		});
		expect(errors).toHaveBeenCalledWith('pptx.presenter.audienceHandoffFailed');
		expect(popup.close).toHaveBeenCalled();
	});
});
