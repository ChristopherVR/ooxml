/**
 * The phone presenter console draws. It had no ink capture at all, so a
 * presenter on a phone could arm nothing and the audience display had nothing
 * to mirror. It now carries the desktop strip's ink tools and captures on its
 * slide through the shared `createPresenterInkInput` (`presenterConsoleInk`),
 * into the presenter session the audience window mirrors.
 *
 * No Angular TestBed (see `vitest.config.ts`): the component is instantiated in
 * an injection context with the session and translations stubbed, and the
 * template wiring is checked as text, like this package's other specs.
 */
import { dirname } from 'node:path';
import { fileURLToPath } from 'node:url';

import { Injector, runInInjectionContext } from '@angular/core';
import { TranslateService } from '@ngx-translate/core';
import {
	createInitialPresentationSnapshot,
	MOBILE_PRESENTER_INK_CONTROLS,
	PRESENTATION_PEN_WIDTH,
} from 'ooxml-ui/pptx';
import type { PresentationSnapshot, PresenterConsoleViewState } from 'ooxml-ui/pptx';
import { Subject } from 'rxjs';
import { afterEach, describe, expect, it, vi } from 'vitest';

import { componentSource } from './component-source.test-support';
import { MobilePresenterViewComponent } from './mobile-presenter-view.component';
import { PresenterWindowService } from './presenter-window.service';

const SOURCE = componentSource(
	dirname(fileURLToPath(import.meta.url)),
	'mobile-presenter-view.component.ts',
);

interface PhoneConsole {
	ink: { down(event: PointerEvent): void; move(event: PointerEvent): void; up(): void };
	inkTools(): PresenterConsoleViewState;
	onInkTool(event: Event): void;
}

function mountConsole(initial: PresentationSnapshot) {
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
	const component = runInInjectionContext(
		Injector.create({
			providers: [
				{ provide: PresenterWindowService, useValue: session },
				{ provide: TranslateService, useValue: translate },
			],
		}),
		() => new MobilePresenterViewComponent(),
	) as unknown as PhoneConsole;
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
