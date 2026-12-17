/**
 * The phone presenter console draws. It had no ink capture at all, so a
 * presenter on a phone could arm nothing and the audience display had nothing
 * to mirror. It now carries the desktop strip's ink tools and captures on its
 * slide through the shared `createPresenterInkInput` (`presenterConsoleInk`),
 * into the presenter session the audience window mirrors.
 *
 * No component TestBed (see `vitest.config.ts`): the component is instantiated
 * in an injector parented on the TestBed injector (its size effects need the
 * scheduler) with the session and translations stubbed, and the template wiring
 * is checked as text, like this package's other specs.
 *
 * The slide also fits the phone: it was sized by the canvas auto-fit inside a
 * `max-width: 640px` box, and now takes the box the shared
 * `mobilePresenterLayout` fits to the measured pane with the deck's aspect,
 * drawing the canvas at that scale. The sizes a phone reports stand in for the
 * shared `observeViewportClientSize`.
 */
import { dirname } from 'node:path';
import { fileURLToPath } from 'node:url';

import { ElementRef, Injector, runInInjectionContext, signal } from '@angular/core';
import type { WritableSignal } from '@angular/core';
import { TestBed } from '@angular/core/testing';
import { BrowserTestingModule, platformBrowserTesting } from '@angular/platform-browser/testing';
import { TranslateService } from '@ngx-translate/core';
import {
	createInitialPresentationSnapshot,
	MOBILE_PRESENTER_INK_CONTROLS,
	MOBILE_PRESENTER_MAIN_PADDING,
	PRESENTATION_PEN_WIDTH,
} from 'ooxml-ui/pptx';
import type {
	CanvasSize,
	MobilePresenterLayout,
	PresentationSnapshot,
	PresenterConsoleViewState,
	ViewportClientSize,
} from 'ooxml-ui/pptx';
import { Subject } from 'rxjs';
import { afterEach, beforeAll, describe, expect, it, vi } from 'vitest';

import { componentSource } from './component-source.test-support';
import { MobilePresenterViewComponent } from './mobile-presenter-view.component';
import { PresenterWindowService } from './presenter-window.service';

const SOURCE = componentSource(
	dirname(fileURLToPath(import.meta.url)),
	'mobile-presenter-view.component.ts',
);

const measured = vi.hoisted(() => ({
	host: { width: 0, height: 0 },
	pane: { width: 0, height: 0 },
}));

vi.mock(import('ooxml-ui/pptx'), async (importOriginal) => {
	const actual = await importOriginal();
	return {
		...actual,
		observeViewportClientSize: (
			element: HTMLElement,
			onSize: (size: ViewportClientSize) => void,
		) => {
			onSize(element.classList.contains('pptx-ng-mpresenter-main') ? measured.pane : measured.host);
			return () => undefined;
		},
	};
});

beforeAll(() => {
	try {
		TestBed.initTestEnvironment(BrowserTestingModule, platformBrowserTesting());
	} catch {
		// Already initialised by another spec in this worker.
	}
});

interface PhoneConsole {
	ink: { down(event: PointerEvent): void; move(event: PointerEvent): void; up(): void };
	inkTools(): PresenterConsoleViewState;
	onInkTool(event: Event): void;
	canvasSize: () => CanvasSize;
	layout(): MobilePresenterLayout;
	slideBoxStyle(): { width: string; height: string };
	mainRef: () => ElementRef<HTMLElement> | undefined;
}

const injectors: Injector[] = [];

function mountConsole(
	initial: PresentationSnapshot,
	main?: { host: ViewportClientSize; pane: ViewportClientSize },
) {
	let snapshot = initial;
	const session = {
		snapshot: () => snapshot,
		updateSnapshot: (patch: Partial<PresentationSnapshot>) => {
			snapshot = { ...snapshot, ...patch };
		},
	};
	const translate = {
		onLangChange: new Subject(),
		onTranslationChange: new Subject(),
		instant: (key: string) => `t:${key}`,
	};
	const pane = document.createElement('div');
	pane.className = 'pptx-ng-mpresenter-main';
	const paneRef: WritableSignal<ElementRef<HTMLElement> | undefined> = signal(undefined);
	if (main) {
		measured.host = main.host;
		measured.pane = main.pane;
		paneRef.set(new ElementRef(pane));
	}
	const injector = Injector.create({
		parent: TestBed.inject(Injector),
		providers: [
			{ provide: PresenterWindowService, useValue: session },
			{ provide: TranslateService, useValue: translate },
			{ provide: ElementRef, useValue: new ElementRef(document.createElement('div')) },
		],
	});
	injectors.push(injector);
	const component = runInInjectionContext(injector, () => {
		const created = new MobilePresenterViewComponent() as unknown as PhoneConsole;
		// Inputs and the view query are signals; stand them in, as an unrendered
		// component has neither a bound input nor a rendered pane.
		Object.assign(created, {
			canvasSize: () => ({ width: 960, height: 540 }),
			mainRef: paneRef,
		});
		return created;
	});
	TestBed.tick();
	return { component, current: () => snapshot };
}

/** The slide box with the rendered slide stage inside it, as the template lays it out. */
function slideBox() {
	const pane = document.createElement('div');
	const slide = document.createElement('div');
	slide.className = 'pptx-ng-canvas-stage';
	pane.append(slide);
	document.body.append(pane);
	vi.spyOn(slide, 'getBoundingClientRect').mockReturnValue(
		DOMRect.fromRect({ x: 100, y: 50, width: 400, height: 200 }),
	);
	return (type: string, x: number, y: number, buttons = 1) => {
		const event = new PointerEvent(type, { clientX: x, clientY: y, buttons, pointerId: 1 });
		Object.defineProperty(event, 'currentTarget', { value: pane });
		return event;
	};
}

const armed = (tool: 'pen' | 'laser'): PresentationSnapshot => ({
	...createInitialPresentationSnapshot(),
	pointer: { tool, x: 0.5, y: 0.5, color: '#00ff00' },
});

afterEach(() => {
	for (const injector of injectors.splice(0)) {
		(injector as Injector & { destroy?: () => void }).destroy?.();
	}
	TestBed.resetTestingModule();
	document.body.replaceChildren();
	vi.restoreAllMocks();
});

describe('the phone presenter console ink', () => {
	it('draws a pen stroke measured against the slide', () => {
		const { component, current } = mountConsole(armed('pen'));
		const fire = slideBox();
		component.ink.down(fire('pointerdown', 200, 100));
		component.ink.move(fire('pointermove', 300, 150));
		component.ink.up();
		expect(current().inkStrokes).toHaveLength(1);
		expect(current().inkStrokes?.[0]).toMatchObject({
			tool: 'pen',
			color: '#00ff00',
			width: PRESENTATION_PEN_WIDTH,
			points: [
				{ x: 0.25, y: 0.25 },
				{ x: 0.5, y: 0.5 },
			],
		});
	});

	it('moves the laser in the session snapshot', () => {
		const { component, current } = mountConsole(armed('laser'));
		const fire = slideBox();
		component.ink.move(fire('pointermove', 200, 200, 0));
		expect(current().pointer).toMatchObject({ tool: 'laser', x: 0.25, y: 0.75 });
	});

	it('arms the tools from the desktop strip, limited to the ink tools', () => {
		const { component, current } = mountConsole(armed('pen'));
		const tools = component.inkTools();
		expect(tools.controls).toStrictEqual(MOBILE_PRESENTER_INK_CONTROLS);
		expect(tools.active).toStrictEqual(['pen']);
		expect(tools.translate?.('pptx.presentation.pen')).toBe('t:pptx.presentation.pen');
		const press = (id: string) =>
			component.onInkTool(new CustomEvent('presenter-console-request', { detail: { id } }));
		press('highlighter');
		expect(current().pointer).toMatchObject({ tool: 'highlighter', color: '#00ff00' });
		press('highlighter');
		expect(current().pointer?.tool).toBe('none');
	});

	it('binds the strip, the capture and the mirror in its template', () => {
		expect(SOURCE).toContain('<pptx-ui-presenter-console');
		expect(SOURCE).toContain('[state]="inkTools()"');
		expect(SOURCE).toContain('(presenter-console-request)="onInkTool($event)"');
		expect(SOURCE).toContain('(pointerdown)="ink.down($event)"');
		expect(SOURCE).toContain('(pointermove)="ink.move($event)"');
		expect(SOURCE).toContain('(pointerup)="ink.up()"');
		expect(SOURCE).toContain('(pointercancel)="ink.up()"');
		expect(SOURCE).toContain('<pptx-presentation-ink-mirror');
		expect(SOURCE).toContain('[snapshot]="presenterWindow.snapshot()"');
	});
});

describe('the phone presenter slide fit', () => {
	const PAD = MOBILE_PRESENTER_MAIN_PADDING * 2;
	const box = (component: PhoneConsole) => ({
		width: Number.parseFloat(component.slideBoxStyle().width),
		height: Number.parseFloat(component.slideBoxStyle().height),
	});

	it('fits a 360px-wide phone in portrait with the deck aspect', () => {
		const { component } = mountConsole(armed('pen'), {
			host: { width: 360, height: 740 },
			pane: { width: 360, height: 213 },
		});
		expect(component.layout().orientation).toBe('portrait');
		const { width, height } = box(component);
		expect(width).toBeCloseTo(360 - PAD);
		expect(width / height).toBeCloseTo(960 / 540);
		expect(component.layout().slide.scale).toBeCloseTo((360 - PAD) / 960);
	});

	it('fits the height in landscape, beside the notes', () => {
		const { component } = mountConsole(armed('pen'), {
			host: { width: 740, height: 360 },
			pane: { width: 600, height: 296 },
		});
		expect(component.layout().orientation).toBe('landscape');
		expect(component.layout().root.display).toBe('grid');
		const { width, height } = box(component);
		expect(height).toBeCloseTo(296 - PAD);
		expect(width).toBeLessThanOrEqual(600 - PAD);
		expect(width / height).toBeCloseTo(960 / 540);
	});

	it('draws the canvas at the fitted scale in the fitted box', () => {
		expect(SOURCE).toContain('[ngStyle]="slideBoxStyle()"');
		expect(SOURCE).toContain('[zoom]="layout().slide.scale"');
		expect(SOURCE).toContain('[autoFit]="false"');
		expect(SOURCE).toContain("'[style]': 'layout().root'");
		expect(SOURCE).not.toContain('max-width: 640px');
	});
});
