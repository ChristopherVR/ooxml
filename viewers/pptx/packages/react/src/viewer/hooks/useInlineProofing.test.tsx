// @vitest-environment happy-dom
import { DEFAULT_VIEWER_OPTIONS, resolveCustomization } from 'ooxml-ui/pptx';
import type { InlineProofingOptions, ViewerOptionsStore } from 'ooxml-ui/pptx';
import type { PptxElement } from 'pptx-viewer-core';
import React, { act } from 'react';
import { createRoot } from 'react-dom/client';
import { afterEach, describe, expect, it } from 'vitest';

import { useInlineProofing } from './useInlineProofing';
import type { InlineProofingInput } from './useInlineProofing';

const element = { id: 'tb1', type: 'text' } as unknown as PptxElement;
const optionsStore = {
	getOptions: () => DEFAULT_VIEWER_OPTIONS,
} as unknown as ViewerOptionsStore;

describe('React inline proofing wiring', () => {
	afterEach(() => document.body.replaceChildren());

	it('keeps one set of options over renders and reads the latest services from it', () => {
		(globalThis as { IS_REACT_ACT_ENVIRONMENT?: boolean }).IS_REACT_ACT_ENVIRONMENT = true;
		const seen: (InlineProofingOptions | undefined)[] = [];
		function Probe(props: InlineProofingInput): null {
			seen.push(useInlineProofing(props));
			return null;
		}
		const host = document.createElement('div');
		document.body.append(host);
		const root = createRoot(host);
		const base = { getEditingElement: () => element, handlerRef: undefined };
		act(() => root.render(<Probe {...base} />));
		expect(seen.at(-1)).toBeUndefined();
		act(() => root.render(<Probe {...base} optionsStore={optionsStore} />));
		const options = seen.at(-1)!;
		expect(options.getProviders()).toEqual({});
		const customization = resolveCustomization({ proofing: { asYouType: true } });
		act(() =>
			root.render(<Probe {...base} optionsStore={optionsStore} customization={customization} />),
		);
		expect(seen.at(-1)).toBe(options);
		expect(options.getProviders().asYouType).toBe(true);
		expect(options.getEditingElement()).toBe(element);
		expect(options.getOptions()).toBe(DEFAULT_VIEWER_OPTIONS.proofing);
		act(() => root.unmount());
	});
});
