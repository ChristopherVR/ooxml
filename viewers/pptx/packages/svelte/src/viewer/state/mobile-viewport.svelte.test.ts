import { existsSync, readFileSync } from 'node:fs';
import { resolve } from 'node:path';

import { flushSync } from 'svelte';
import { afterEach, describe, expect, it, vi } from 'vitest';

import { useMobileViewport } from './mobile-viewport.svelte';
import type { MobileViewport } from './mobile-viewport.svelte';

/**
 * The presenter overlays choose the phone console by the viewport rule every
 * binding switches on (shared `isMobileViewport`).
 */
const cleanups: Array<() => void> = [];
afterEach(() => {
	for (const cleanup of cleanups.splice(0)) {
		cleanup();
	}
	vi.unstubAllGlobals();
	window.dispatchEvent(new Event('resize'));
});

function track(): MobileViewport {
	let viewport: MobileViewport | undefined;
	cleanups.push(
		$effect.root(() => {
			viewport = useMobileViewport();
		}),
	);
	flushSync();
	return viewport!;
}

describe('useMobileViewport', () => {
	it('reports a 412px phone and follows the window to a desktop width', () => {
		vi.stubGlobal('innerWidth', 412);
		vi.stubGlobal('innerHeight', 839);
		const viewport = track();
		expect(viewport.isMobile).toBeTruthy();
		vi.stubGlobal('innerWidth', 1440);
		vi.stubGlobal('innerHeight', 900);
		window.dispatchEvent(new Event('resize'));
		flushSync();
		expect(viewport.isMobile).toBeFalsy();
	});

	it('mounts the phone console in place of the split-screen one on a phone', () => {
		const source = readFileSync(
			[
				'src/viewer/components/PresentationOverlays.svelte',
				'packages/svelte/src/viewer/components/PresentationOverlays.svelte',
			]
				.map((candidate) => resolve(process.cwd(), candidate))
				.find((candidate) => existsSync(candidate))!,
			'utf8',
		);
		expect(source).toMatch(
			/\{#if vm\.presenterMode && viewport\.isMobile\}\s*<MobilePresenterView/u,
		);
	});
});
