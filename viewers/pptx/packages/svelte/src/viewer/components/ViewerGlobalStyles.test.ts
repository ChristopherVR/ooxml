import { readFileSync } from 'node:fs';
import path from 'node:path';

import { describe, expect, it } from 'vitest';

const source = readFileSync(path.join(import.meta.dirname, 'ViewerGlobalStyles.svelte'), 'utf8');

describe('svelte viewer styles in forced colours', () => {
	it('gives the accent buttons of the AI and review panels the matching system pair', () => {
		// The browser paints a background behind text only: an icon in CanvasText on a Highlight
		// fill (the send and pick buttons of the AI panel) could not be made out.
		const forced = source.slice(source.indexOf('@media (forced-colors: active)'));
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
});
