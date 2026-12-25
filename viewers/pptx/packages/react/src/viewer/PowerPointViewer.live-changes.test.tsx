// @vitest-environment happy-dom
/** Live changes of the open file, through the real `PowerPointViewer`. */
import JSZip from 'jszip';
import { translationsEn } from 'ooxml-ui/pptx/i18n';
import React, { act, createRef } from 'react';
import { createRoot } from 'react-dom/client';
import { afterAll, beforeAll, vi } from 'vitest';

import { describeLiveChanges } from '../../../shared/test-utils/live-changes-contract.mjs';

// oxlint-disable-next-line prefer-ending-with-an-expect
vi.mock<typeof import('react-i18next')>(import('react-i18next'), () => ({
	useTranslation: () => ({
		t: (key: string) => translationsEn[key] ?? key,
		i18n: {
			language: 'en',
			languages: ['en'],
			options: { resources: { en: {} } },
			changeLanguage: () => Promise.resolve(),
		},
	}),
}));

const { createModifyVerifier, PptxHandler } = await import('pptx-viewer-core');
const { PowerPointViewer } = await import('../index');
type ViewerHandle = import('../index').PowerPointViewerHandle;

beforeAll(() => {
	globalThis.IS_REACT_ACT_ENVIRONMENT = true;
	window.happyDOM?.setViewport({ width: 1600, height: 950 });
});
afterAll(() => {
	globalThis.IS_REACT_ACT_ENVIRONMENT = false;
});

describeLiveChanges({
	Handler: PptxHandler,
	JSZip,
	createModifyVerifier,
	settle: () =>
		act(async () => {
			await new Promise((resolve) => setTimeout(resolve, 20));
		}),
	async mount(options) {
		const root = document.createElement('div');
		document.body.append(root);
		const react = createRoot(root);
		const ref = createRef<ViewerHandle>();
		let props = options;
		const update = (next: Partial<typeof options>) => {
			props = { ...props, ...next };
			return act(async () => react.render(<PowerPointViewer ref={ref} {...props} />));
		};
		await update({});
		return {
			api: () => ref.current,
			root,
			update,
			unmount() {
				act(() => react.unmount());
				root.remove();
			},
		};
	},
});
