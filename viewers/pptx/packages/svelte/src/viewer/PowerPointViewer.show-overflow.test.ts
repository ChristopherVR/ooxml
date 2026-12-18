import { existsSync, readFileSync } from 'node:fs';
import { resolve } from 'node:path';

import { describe, expect, it } from 'vitest';

/**
 * A running show must never scroll sideways. The viewer root is `overflow: hidden`
 * while editing, which is still a scroll container: when the show toolbar was wider
 * than a phone, focusing its Presenter View button scrolled the whole show off the
 * left edge. The full-screen (show) state clips instead. Svelte's scoped styles do not
 * reach the test DOM, so this reads the rule itself.
 */
const source = readFileSync(
	['src/viewer/PowerPointViewer.svelte', 'packages/svelte/src/viewer/PowerPointViewer.svelte']
		.map((candidate) => resolve(process.cwd(), candidate))
		.find((candidate) => existsSync(candidate))!,
	'utf8',
);

describe('viewer show overflow', () => {
	it('clips the full-screen show, after the editing rule so it wins', () => {
		const viewer = source.indexOf('.pptx-svelte-viewer {');
		const show = source.indexOf('.pptx-svelte-fullscreen {');
		expect(viewer).toBeGreaterThanOrEqual(0);
		expect(show).toBeGreaterThan(viewer);
		expect(source.slice(show, source.indexOf('}', show))).toContain('overflow: clip;');
	});
});
