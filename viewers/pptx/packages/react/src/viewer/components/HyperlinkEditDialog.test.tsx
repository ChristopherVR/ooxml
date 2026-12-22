// @vitest-environment happy-dom
import { registerPptxWebControls, resolveCustomization } from 'ooxml-ui/pptx';
import type { DialogFooterRequestEvent, ViewerCustomization } from 'ooxml-ui/pptx';
import React, { act } from 'react';
import { createRoot } from 'react-dom/client';
import type { Root } from 'react-dom/client';
import { afterEach, beforeEach, expect, it, vi } from 'vitest';

import { HyperlinkEditDialog } from './HyperlinkEditDialog';
import { ViewerCustomizationContext } from './viewer-customization-context';

let container: HTMLDivElement;
let root: Root;
const onConfirm = vi.fn();
const onCancel = vi.fn();

beforeEach(() => {
	globalThis.IS_REACT_ACT_ENVIRONMENT = true;
	registerPptxWebControls();
	container = document.createElement('div');
	document.body.append(container);
	root = createRoot(container);
});
afterEach(() => {
	act(() => root.unmount());
	container.remove();
	vi.clearAllMocks();
	globalThis.IS_REACT_ACT_ENVIRONMENT = false;
});

function render(
	open: boolean,
	initialUrl: string,
	dialogHooks?: ViewerCustomization['dialogHooks'],
) {
	const resolved = resolveCustomization(dialogHooks && { dialogHooks });
	act(() =>
		root.render(
			<ViewerCustomizationContext.Provider value={resolved}>
				<HyperlinkEditDialog
					open={open}
					initialUrl={initialUrl}
					slideCount={2}
					onConfirm={onConfirm}
					onCancel={onCancel}
				/>
			</ViewerCustomizationContext.Provider>,
		),
	);
}

const confirm = () =>
	act(() => {
		const event: DialogFooterRequestEvent = new CustomEvent('dialog-footer-request', {
			detail: { id: 'apply' },
			bubbles: true,
		});
		container.querySelector('pptx-ui-dialog-footer')!.dispatchEvent(event);
	});
const address = () => container.querySelector<HTMLInputElement>('input')!.value;

it('starts each opening from the link the element has then', () => {
	render(false, '');
	render(true, 'https://one.test');
	expect(address()).toBe('https://one.test');
	render(false, 'https://one.test');
	render(true, 'https://two.test');
	expect(address()).toBe('https://two.test');
});

it('stays open with the message of a host that refuses the link', () => {
	render(true, 'https://one.test', { hyperlink: { validate: () => 'Only company links' } });
	confirm();
	expect(container.querySelector('[role="alert"]')!.textContent).toBe('Only company links');
	expect(onConfirm).not.toHaveBeenCalled();
});

it('applies what the host made of the link, or leaves it to the host', () => {
	render(true, 'https://one.test', {
		hyperlink: { apply: ({ url }) => ({ url: `${url}/checked` }) },
	});
	confirm();
	expect(onConfirm.mock.calls[0]![0]).toMatchObject({ url: 'https://one.test/checked' });
	render(true, 'https://one.test', { hyperlink: { apply: () => false } });
	confirm();
	expect(onConfirm).toHaveBeenCalledOnce();
	expect(onCancel).toHaveBeenCalledOnce();
});
