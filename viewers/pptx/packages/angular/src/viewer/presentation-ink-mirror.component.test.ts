/**
 * presentation-ink-mirror.component.test.ts: the presenter's ink and laser
 * mirrored onto the audience display (and the console's own pane), Angular.
 *
 * No Angular TestBed (see `vitest.config.ts`): the component is instantiated
 * directly with its inputs stubbed as signals; the templates are checked as
 * text, like this package's other template-wiring tests. The snapshot holds
 * fractions of the SLIDE, so the mirror must sit in the slide box: over the
 * letterboxed display it put the dot beside what the presenter pointed at.
 */
import { existsSync, readFileSync } from 'node:fs';
import { resolve } from 'node:path';

import { Injector, runInInjectionContext, signal } from '@angular/core';
import type { InputSignal } from '@angular/core';
import {
	createInitialPresentationSnapshot,
	LASER_POINTER_DOT_SIZE_PX,
	PRESENTATION_PEN_WIDTH,
	PRESENTER_MIRROR_Z,
} from 'ooxml-ui/pptx';
import type { PresentationSnapshot } from 'ooxml-ui/pptx';
import { describe, expect, it, vi } from 'vitest';

import { PresentationInkMirrorComponent } from './presentation-ink-mirror.component';
import { fitZoom, presentationStageStyle } from './presentation-overlay-helpers';
import { presenterConsoleInk } from './presenter-view-helpers';

function template(name: string): string {
	return readFileSync(
		[`src/viewer/${name}`, `packages/angular/src/viewer/${name}`]
			.map((candidate) => resolve(process.cwd(), candidate))
			.find((candidate) => existsSync(candidate))!,
		'utf8',
	);
}

function createMirror(snapshot: PresentationSnapshot, counterScale = 1) {
	const mirror = runInInjectionContext(
		Injector.create({ providers: [] }),
		() => new PresentationInkMirrorComponent(),
	);
	Object.assign(mirror, {
		snapshot: signal(snapshot) as unknown as InputSignal<PresentationSnapshot>,
		counterScale: signal(counterScale) as unknown as InputSignal<number>,
	});
	return mirror as unknown as {
		mirror: () => { paths: readonly { d: string; strokeWidth: number }[] };
		laserStyle: () => Record<string, string> | null;
		layerStyle: Record<string, string>;
	};
}

const pen = {
	id: 'a',
	slideIndex: 0,
	tool: 'pen' as const,
	color: '#000',
	width: 4,
	points: [
		{ x: 0, y: 0 },
		{ x: 1, y: 1 },
	],
};

describe('presentationInkMirrorComponent', () => {
	it('draws the snapshot ink in the stretched box and the laser as a fixed-size dot', () => {
		const mirror = createMirror({
			...createInitialPresentationSnapshot(),
			inkStrokes: [pen],
			pointer: { tool: 'laser', x: 0.25, y: 0.75, color: '#ef4444' },
		});
		expect(mirror.mirror().paths).toEqual([
			expect.objectContaining({ d: 'M 0 0 L 100 100', strokeWidth: 4 }),
		]);
		const laser = mirror.laserStyle()!;
		expect(laser['width']).toBe(`${LASER_POINTER_DOT_SIZE_PX}px`);
		expect(laser['left']).toBe('25%');
		expect(laser['top']).toBe('75%');
		expect(laser['transform']).toBeUndefined();
		expect(mirror.layerStyle['zIndex']).toBe(String(PRESENTER_MIRROR_Z));
	});

	it('keeps the laser its screen size inside a scaled slide canvas', () => {
		const mirror = createMirror(
			{
				...createInitialPresentationSnapshot(),
				pointer: { tool: 'laser', x: 0.5, y: 0.5, color: '#ef4444' },
			},
			0.5,
		);
		expect(mirror.laserStyle()?.['transform']).toBe('scale(2)');
	});

	it('mounts inside the show stage (the slide box), not over the letterboxed display', () => {
		const html = template('presentation-overlay.component.html');
		const stageStart = html.indexOf('#stage');
		const stageEnd = html.indexOf('@if (presenterWindow.snapshot().blackout', stageStart);
		const mirrorAt = html.indexOf('<pptx-presentation-ink-mirror');
		expect(mirrorAt).toBeGreaterThan(stageStart);
		expect(mirrorAt).toBeLessThan(stageEnd);
		expect(html).not.toContain('data-pptx-laser');
	});

	it('letterboxes the stage that holds the mirror on a display of another aspect', () => {
		const canvas = { width: 1280, height: 720 };
		const style = presentationStageStyle(canvas, fitZoom(1280, 720, 1000, 1000), 1000, 1000);
		expect(Number.parseFloat(style['top']!)).toBeGreaterThan(0);
		expect(Number.parseFloat(style['height']!)).toBeLessThan(1000);
		expect(style['width']).toBe('1000px');
	});

	it('is projected into the presenter console slide canvas', () => {
		const html = template('presenter-view.component.html');
		expect(html).toMatch(
			/<pptx-slide-canvas\s+#currentCanvas[^]*?<pptx-presentation-ink-mirror[^]*?\[counterScale\]="currentCanvas\.effectiveScalePublic\(\)"/u,
		);
		expect(html).toContain('(pointerdown)="ink.down($event)"');
	});
});

describe('presenterConsoleInk', () => {
	it('draws in fractions of the rendered slide, not the padded pane', () => {
		let snapshot: PresentationSnapshot = {
			...createInitialPresentationSnapshot(),
			pointer: { tool: 'pen', x: 0.5, y: 0.5, color: '#00f' },
		};
		const ink = presenterConsoleInk({
			snapshot: () => snapshot,
			updateSnapshot: (patch) => {
				snapshot = { ...snapshot, ...patch };
			},
		});
		const pane = document.createElement('div');
		const slide = document.createElement('div');
		slide.className = 'pptx-ng-canvas-stage';
		pane.append(slide);
		document.body.append(pane);
		vi.spyOn(slide, 'getBoundingClientRect').mockReturnValue(
			DOMRect.fromRect({ x: 50, y: 100, width: 400, height: 225 }),
		);
		const fire = (type: string, x: number, y: number) => {
			const event = new PointerEvent(type, { clientX: x, clientY: y, buttons: 1 });
			Object.defineProperty(event, 'currentTarget', { value: pane });
			return event;
		};
		ink.down(fire('pointerdown', 150, 100));
		ink.move(fire('pointermove', 250, 212.5));
		ink.up();
		expect(snapshot.inkStrokes?.[0]).toMatchObject({
			width: PRESENTATION_PEN_WIDTH,
			points: [
				{ x: 0.25, y: 0 },
				{ x: 0.5, y: 0.5 },
			],
		});
		pane.remove();
	});
});
