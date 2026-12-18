import { existsSync, readFileSync } from 'node:fs';
import { resolve } from 'node:path';

import { describe, expect, it } from 'vitest';

/**
 * A running show must never scroll sideways. The viewer's measured container is
 * `overflow-hidden`, which is still a scroll container: when the show toolbar was wider
 * than a phone, focusing its Presenter View button could scroll the whole show off the
 * left edge. While presenting the container clips instead. The full viewer is too heavy
 * to mount for one style, so this pins the binding in its source.
 */
const source = readFileSync(
	['src/viewer/PowerPointViewer.tsx', 'packages/react/src/viewer/PowerPointViewer.tsx']
		.map((candidate) => resolve(process.cwd(), candidate))
		.find((candidate) => existsSync(candidate))!,
	'utf8',
);

describe('viewer show overflow', () => {
	it('clips the measured container while presenting', () => {
		const container = source.indexOf('ref={containerRef}');
		expect(container).toBeGreaterThanOrEqual(0);
		const tag = source.slice(container, source.indexOf('>', source.indexOf('style=', container)));
		expect(tag).toContain("style={mode === 'present' ? { overflow: 'clip' } : undefined}");
	});
});
