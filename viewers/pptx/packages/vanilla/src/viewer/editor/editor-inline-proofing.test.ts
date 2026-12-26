import { DEFAULT_VIEWER_OPTIONS, resolveCustomization } from 'ooxml-ui/pptx';
import type { InlineProofingOptions } from 'ooxml-ui/pptx';
import { afterEach, describe, expect, it, vi } from 'vitest';

import type { Store, ViewerState } from '../state';
import { attachCanvasInlineProofing } from './editor-inline-proofing';

const detach = vi.hoisted(() => vi.fn());
const attach = vi.hoisted(() =>
	vi.fn((_root: HTMLElement, _options: InlineProofingOptions) => detach),
);
vi.mock('ooxml-ui/pptx', async (load) => ({
	...(await load<typeof import('ooxml-ui/pptx')>()),
	attachInlineProofing: attach,
}));

afterEach(() => vi.clearAllMocks());

describe('Vanilla inline proofing wiring', () => {
	it('reads the edited element, the services and the switch when they are asked for', () => {
		const element = { id: 'tb1', type: 'text' };
		const state = {
			slides: [{ id: 's1', elements: [element] }],
			currentSlide: 0,
			editTemplateMode: false,
			templateElementsBySlideId: {},
		} as unknown as ViewerState;
		let id: string | null = null;
		let customization = resolveCustomization(undefined);
		const root = document.createElement('div');
		const stop = attachCanvasInlineProofing(root, {
			store: { get: () => state } as unknown as Store<ViewerState>,
			inlineElementId: () => id,
			getHandler: () => null,
			getTranslator: () => (key) => key,
			getCustomization: () => customization,
			getProofingOptions: () => DEFAULT_VIEWER_OPTIONS.proofing,
		});
		const options = attach.mock.calls[0]![1];
		expect(attach.mock.calls[0]![0]).toBe(root);
		expect(options.getEditingElement()).toBeNull();
		id = 'tb1';
		expect(options.getEditingElement()).toBe(element);
		customization = resolveCustomization({ proofing: { asYouType: true } });
		expect(options.getProviders().asYouType).toBe(true);
		expect(options.getOptions()).toBe(DEFAULT_VIEWER_OPTIONS.proofing);
		stop();
		expect(detach).toHaveBeenCalledOnce();
	});
});
