import { readFileSync } from 'node:fs';
import path from 'node:path';

import { describe, expect, it } from 'vitest';

const css = readFileSync(path.join(import.meta.dirname, 'theme.css'), 'utf8');

describe('vue theme.css in forced colours', () => {
	it('gives everything drawn on the accent, icons included, the matching system pair', () => {
		// The browser paints a background behind text only: an icon in CanvasText on a Highlight
		// fill (the send and pick buttons of the AI panel) could not be made out.
		const forced = css.slice(css.indexOf('@media (forced-colors: active)'));
		const rule =
			/:where\(\.pptx-vue-viewer\) \.bg-primary:is\(\.text-primary-foreground, \.text-white\) \{([^}]*)\}/u.exec(
				forced,
			)?.[1];
		expect(rule).toContain('forced-color-adjust: none;');
		expect(rule).toContain('background: Highlight !important;');
		expect(rule).toContain('color: HighlightText !important;');
	});

	it('preserves authored shape fills on the slide stage in forced colours', () => {
		const forced = css.slice(css.indexOf('@media (forced-colors: active)'));
		const rule =
			/:where\(\.pptx-vue-viewer\)\s*:is\(\[aria-roledescription='slide'\], \[data-pptx-slide-frame\], \.pptx-vue-slide-stage\) \{([^}]*)\}/u.exec(
				forced,
			)?.[1];
		expect(rule).toContain('forced-color-adjust: none;');
	});
});
