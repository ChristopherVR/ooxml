import { existsSync, readFileSync } from 'node:fs';
import { resolve } from 'node:path';

import { describe, expect, it } from 'vitest';

/**
 * The show must never scroll sideways. `overflow: hidden` is still a scroll container:
 * when the show toolbar was wider than a phone, focusing its Presenter View button could
 * scroll the whole show off the left edge. Both the host and the root clip instead.
 */
const css = readFileSync(
	[
		'src/viewer/presentation-overlay.component.css',
		'packages/angular/src/viewer/presentation-overlay.component.css',
	]
		.map((candidate) => resolve(process.cwd(), candidate))
		.find((candidate) => existsSync(candidate))!,
	'utf8',
);

describe('presentation overlay overflow', () => {
	it.each([':host', '.pptx-ng-presentation-root'])('%s clips rather than scrolls', (selector) => {
		const start = css.indexOf(`${selector} {`);
		const rule = css.slice(start, css.indexOf('\n}', start));

		expect(start).toBeGreaterThanOrEqual(0);
		expect(rule).toContain('overflow: clip;');
		expect(rule).not.toMatch(/overflow: hidden/u);
	});
});
