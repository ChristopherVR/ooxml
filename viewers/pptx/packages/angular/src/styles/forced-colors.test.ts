import { readFileSync } from 'node:fs';
import path from 'node:path';

import { describe, expect, it } from 'vitest';

const css = readFileSync(path.join(import.meta.dirname, 'theme.css'), 'utf8');

describe('angular theme.css in forced colours', () => {
	it('preserves authored shape fills on the slide stage in forced colours', () => {
		const forced = css.slice(css.indexOf('@media (forced-colors: active)'));
		const rule =
			/:where\(\.pptx-ng-viewer\) :is\(\[aria-roledescription='slide'\], \.pptx-ng-canvas-stage\) \{([^}]*)\}/u.exec(
				forced,
			)?.[1];
		expect(rule).toContain('forced-color-adjust: none;');
	});
});
