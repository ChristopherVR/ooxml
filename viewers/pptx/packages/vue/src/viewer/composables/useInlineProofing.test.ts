import type { InlineProofingOptions } from 'ooxml-ui/pptx';
import { afterEach, describe, expect, it, vi } from 'vitest';
import { effectScope, shallowRef } from 'vue';

import { useInlineProofing } from './useInlineProofing';

const detach = vi.hoisted(() => vi.fn());
const attach = vi.hoisted(() => vi.fn(() => detach));
vi.mock('ooxml-ui/pptx', async (load) => ({
	...(await load<typeof import('ooxml-ui/pptx')>()),
	attachInlineProofing: attach,
}));

afterEach(() => vi.clearAllMocks());

describe('Vue inline proofing wiring', () => {
	it('follows the viewer root and lets go of it with the viewer', () => {
		const options = {} as InlineProofingOptions;
		const root = shallowRef<HTMLElement | null>(null);
		const scope = effectScope();
		scope.run(() => useInlineProofing(root, options));
		expect(attach).not.toHaveBeenCalled();
		root.value = document.createElement('div');
		expect(attach).toHaveBeenCalledExactlyOnceWith(root.value, options);
		scope.stop();
		expect(detach).toHaveBeenCalledOnce();
	});
});
