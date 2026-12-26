import type { InlineProofingOptions } from 'ooxml-ui/pptx';
import { flushSync } from 'svelte';
import { afterEach, describe, expect, it, vi } from 'vitest';

import { useInlineProofing } from './inline-proofing.svelte';

const detach = vi.hoisted(() => vi.fn());
const attach = vi.hoisted(() => vi.fn(() => detach));
vi.mock('ooxml-ui/pptx', async (load) => ({
	...(await load<typeof import('ooxml-ui/pptx')>()),
	attachInlineProofing: attach,
}));

afterEach(() => vi.clearAllMocks());

describe('Svelte inline proofing wiring', () => {
	it('attaches to the viewer root and lets go of it with the viewer', () => {
		const options = {} as InlineProofingOptions;
		const root = document.createElement('div');
		const stop = $effect.root(() => useInlineProofing(() => root, options));
		flushSync();
		expect(attach).toHaveBeenCalledExactlyOnceWith(root, options);
		stop();
		expect(detach).toHaveBeenCalledOnce();
	});
});
