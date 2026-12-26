/** The slide show as the live changes of the presentation see it. */
import { TestBed } from '@angular/core/testing';
import { BrowserTestingModule, platformBrowserTesting } from '@angular/platform-browser/testing';
import type { RunningShow } from 'ooxml-ui/pptx';
import type { PptxSlide } from 'pptx-viewer-core';
import { afterEach, beforeAll, expect, it, vi } from 'vitest';

import { LiveDocumentService } from './live-document.service';
import { followLiveShow } from './live-show';
import { PresenterWindowService } from './presenter-window.service';
import { ViewerCustomShowsService } from './viewer-custom-shows.service';

beforeAll(() => {
	TestBed.initTestEnvironment(BrowserTestingModule, platformBrowserTesting());
});
afterEach(() => {
	TestBed.resetTestingModule();
});

const slide = (id: string) => ({ id, elements: [] }) as unknown as PptxSlide;

it('tells the audience window and the display about changed slides until the show ends', () => {
	let show: RunningShow | undefined;
	const end = vi.fn();
	const deckChanged = vi.fn();
	const followSlides = vi.fn();
	TestBed.configureTestingModule({
		providers: [
			{ provide: PresenterWindowService, useValue: { deckChanged } },
			{ provide: ViewerCustomShowsService, useValue: { followSlides } },
			{
				provide: LiveDocumentService,
				useValue: {
					controller: {
						startShow: (running: RunningShow) => {
							show = running;
							return end;
						},
					},
				},
			},
		],
	});
	const changing = vi.fn();
	TestBed.runInInjectionContext(() =>
		followLiveShow({ stage: () => null, slideId: () => 'a', changing }),
	);
	const change = {
		before: [slide('a')],
		now: [slide('b'), slide('a')],
		slideAt: (index: number) => index + 1,
		place: (index: number) => index + 1,
	};
	show!.changing(change);
	expect(deckChanged).toHaveBeenCalledWith(change.before, change.now);
	expect(changing).toHaveBeenCalledWith(change);
	expect(followSlides).toHaveBeenCalledWith(change.slideAt);
	TestBed.resetTestingModule();
	expect(end).toHaveBeenCalledOnce();
});
