import { existsSync, readFileSync } from 'node:fs';
import { resolve } from 'node:path';

import { describe, expect, it } from 'vitest';

/**
 * The show root must never scroll sideways. `overflow: hidden` is still a scroll
 * container: when the show toolbar was wider than a phone, focusing its Presenter View
 * button scrolled the whole show off the left edge. Scoped SFC styles do not reach the
 * test DOM, so this reads the rule itself.
 */
const source = readFileSync(
	[
		'src/viewer/components/PresentationMode.vue',
		'packages/vue/src/viewer/components/PresentationMode.vue',
	]
		.map((candidate) => resolve(process.cwd(), candidate))
		.find((candidate) => existsSync(candidate))!,
	'utf8',
);

describe('presentation mode root overflow', () => {
	it('clips the show rather than letting it scroll', () => {
		const rule = /\n\.pptx-vue-presentation \{([^}]*)\}/u.exec(source)?.[1] ?? '';

		expect(rule).toContain('overflow: clip;');
		expect(rule).not.toContain('overflow: hidden');
	});
});
