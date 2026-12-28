import { readFileSync } from 'node:fs';
import path from 'node:path';

import { describe, expect, it } from 'vitest';

const source = readFileSync(path.join(import.meta.dirname, 'ViewerGlobalStyles.svelte'), 'utf8');

describe('svelte viewer styles in forced colours', () => {
	it('gives the accent buttons of the AI and review panels the matching system pair', () => {
		// The browser paints a background behind text only: an icon in CanvasText on a Highlight
		// fill (the send and pick buttons of the AI panel) could not be made out.
		const forced = source
			.slice(source.indexOf('@media (forced-colors: active)'))
			// One line per selector, wherever the formatter breaks it.
			.replace(/\s+/gu, ' ')
			.replace(/\( | \)/gu, (match) => match.trim());
		const [selector, body] =
			/:global\((\.pptx-svelte-viewer :is\(\.pptx-svelte-ai-send[^{]*)\) \{([^}]*)\}/u
				.exec(forced)!
				.slice(1);
		for (const name of [
			'.pptx-svelte-ai-send.is-ready',
			'.pptx-svelte-ai-focus-btn.is-active',
			'.pptx-svelte-ai-proposal-btn.is-accept',
			'.pptx-svelte-review-heading button',
			'.pptx-svelte-comments-compose button',
			'.pptx-svelte-comment-reply-submit',
		])
			expect(selector).toContain(name);
		expect(body).toContain('forced-color-adjust: none;');
		expect(body).toContain('background: Highlight !important;');
		expect(body).toContain('color: HighlightText !important;');
	});

	it('leaves the text of a slide inside a selected tile its own colours', () => {
		const selector = /[^{}]*(?=\{\s*color: inherit !important;)/u
			.exec(source.slice(source.indexOf('@media (forced-colors: active)')))?.[0]
			.replace(/\s+/gu, ' ');
		expect(selector).toContain(
			"*:not([style*='forced-color-adjust'], [style*='forced-color-adjust'] *)",
		);
	});
});
