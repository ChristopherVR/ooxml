/**
 * Issue #1138: an audience display mirrors the presenter. Its stage click only
 * returns it to fullscreen and never advances or runs an action, and the show
 * overlay maps the shared `slideShowChrome` descriptor: no show toolbar, touch
 * controls or menu, an inert end screen without "click to exit", and the
 * audience class and attribute on its root.
 *
 * The overlay template is checked as text, like the other template-wiring
 * tests of this package: the rules themselves are covered by the shared
 * `slide-show-chrome.test.ts`, and this pins that the template reads them.
 */
import { existsSync, readFileSync } from 'node:fs';
import { resolve } from 'node:path';

import type { PptxSlide } from 'pptx-viewer-core';
import { afterEach, describe, expect, it, vi } from 'vitest';

import type { AnimationPlaybackService } from './animation-playback.service';
import type { PresentationAnnotationsService } from './presentation-annotations.service';
import { PresentationInputController } from './presentation-input-controller';
import type { PresentationInputDeps } from './presentation-input-controller';
import type { PresentationShowNavigator } from './presentation-show-navigator';

const template = readFileSync(
	[
		'src/viewer/presentation-overlay.component.html',
		'packages/angular/src/viewer/presentation-overlay.component.html',
	]
		.map((candidate) => resolve(process.cwd(), candidate))
		.find((candidate) => existsSync(candidate))!,
	'utf8',
);

function makeController(): {
	controller: PresentationInputController;
	navigator: PresentationShowNavigator;
	requestFullscreen: ReturnType<typeof vi.fn>;
} {
	const slide = { id: 's1', rId: 'rId1', slideNumber: 1, elements: [] } as unknown as PptxSlide;
	const navigator = {
		goToSlide: vi.fn(),
		navigate: vi.fn(),
		goToLastViewed: vi.fn(),
	} as unknown as PresentationShowNavigator;
	const requestFullscreen = vi.fn().mockResolvedValue(undefined);
	const root = Object.assign(document.createElement('div'), { requestFullscreen });
	const deps: PresentationInputDeps = {
		slides: () => [slide],
		currentSlide: () => slide,
		root: () => root,
		navigator,
		playback: {
			advance: () => false,
			isComplete: () => true,
			interactiveTriggerShapeIds: () => new Set<string>(),
			handleInteractiveShapeClick: () => false,
		} as unknown as AnimationPlaybackService,
		annotations: { tool: () => 'none' } as unknown as PresentationAnnotationsService,
		presenterWindow: {} as PresentationInputDeps['presenterWindow'],
		toggleInkMarkup: () => undefined,
		toggleSubtitles: () => undefined,
		toggleChrome: () => undefined,
		showAllSlides: () => undefined,
		requestClose: () => undefined,
	};
	return { controller: new PresentationInputController(deps), navigator, requestFullscreen };
}

function clickStage(controller: PresentationInputController): void {
	const target = document.createElement('div');
	document.body.appendChild(target);
	controller.handleBodyClick({ button: 0, target } as unknown as MouseEvent);
}

afterEach(() => {
	window.history.replaceState(null, '', window.location.pathname);
	document.body.replaceChildren();
});

describe('audience display stage input', () => {
	it('advances on a stage click in an ordinary show', () => {
		const { controller, navigator } = makeController();
		clickStage(controller);
		expect(navigator.navigate).toHaveBeenCalledWith('next');
	});

	it('only returns to fullscreen on a stage click in an audience display', () => {
		window.history.replaceState(null, '', '#pptx-audience&nonce=audience-test');
		const { controller, navigator, requestFullscreen } = makeController();
		clickStage(controller);
		expect(requestFullscreen).toHaveBeenCalledOnce();
		expect(navigator.navigate).not.toHaveBeenCalled();
	});
});

describe('presentation overlay template maps slideShowChrome', () => {
	it('marks the show root of an audience display', () => {
		expect(template).toContain('[class.pptx-audience]="showChrome.audience"');
		expect(template).toContain('[attr.data-pptx-audience]="showChrome.audience ? \'\' : null"');
	});

	it('gates the touch controls and the show toolbar', () => {
		expect(template).toMatch(
			/@if \(showChrome\.touchControls\) \{\s*<!--[^>]*-->\s*<button[^>]*pptx-ng-presentation-close/u,
		);
		expect(template).toMatch(/@if \(showChrome\.toolbar\) \{\s*<pptx-presentation-toolbar/u);
	});

	it('words and disables the end screen by role', () => {
		expect(template).toContain('[disabled]="!showChrome.endScreenExits"');
		expect(template).toContain('{{ showChrome.endScreenLabelKey | translate }}');
		expect(template).not.toContain("'pptx.presentation.endOfSlideShow' | translate");
	});

	it('runs local captions only outside an audience display', () => {
		expect(template).toContain('[visible]="showChrome.localCaptions && subtitlesVisible()"');
	});
});
