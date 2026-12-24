import { readFileSync } from 'node:fs';
import path from 'node:path';

import { describe, expect, it } from 'vitest';

const css = readFileSync(path.join(import.meta.dirname, 'theme.css'), 'utf8');

describe('react theme.css in forced colours', () => {
	it('gives everything drawn on the accent, icons included, the matching system pair', () => {
		// The browser paints a background behind text only: an icon in CanvasText on a Highlight
		// fill (the send and pick buttons of the AI panel) could not be made out.
		const forced = css.slice(css.indexOf('@media (forced-colors: active)'));
		const rule =
			/:where\(\[data-pptx-viewer\]\) \.bg-primary:is\(\.text-primary-foreground, \.text-white\) \{([^}]*)\}/u.exec(
				forced,
			)?.[1];
		expect(rule).toContain('forced-color-adjust: none;');
		expect(rule).toContain('background: Highlight !important;');
		expect(rule).toContain('color: HighlightText !important;');
	});

	it('leaves the text of a slide inside a selected tile its own colours', () => {
		const selector = /[^{}]*(?=\{\s*color: inherit !important;)/u
			.exec(css.slice(css.indexOf('@media (forced-colors: active)')))?.[0]
			.replace(/\s+/gu, ' ');
		expect(selector).toContain(
			"*:not([style*='forced-color-adjust'], [style*='forced-color-adjust'] *)",
		);
	});
});
