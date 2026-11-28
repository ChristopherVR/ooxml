// @vitest-environment happy-dom
/**
 * `<PowerPointViewer fonts>` registers the host's files as faces in the document's
 * `FontFaceSet` (it used to inject a `<style data-pptx-user-fonts>` of URL-only rules), follows a
 * change of the prop, and removes its faces on unmount.
 */
import type { HostFont } from 'ooxml-ui/pptx';
import { translationsEn } from 'ooxml-ui/pptx/i18n';
import React, { act } from 'react';
import { createRoot } from 'react-dom/client';
import type { Root } from 'react-dom/client';
import { afterEach, beforeEach, expect, test, vi } from 'vitest';

import { fontBytes, installHostFontStubs } from './hooks/host-fonts.test-support';
import type { HostFontStubs } from './hooks/host-fonts.test-support';

vi.mock(import('react-i18next'), () => ({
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
const { PptxHandler } = await import('pptx-viewer-core');
const { PowerPointViewer } = await import('../index');

let stubs: HostFontStubs;
let container: HTMLDivElement;
let root: Root;
let deck: Uint8Array;
const hadActEnvironment = Object.hasOwn(globalThis, 'IS_REACT_ACT_ENVIRONMENT');
const previousActEnvironment = globalThis.IS_REACT_ACT_ENVIRONMENT;

beforeEach(async () => {
	globalThis.IS_REACT_ACT_ENVIRONMENT = true;
	stubs = installHostFontStubs();
	const { handler, data } = await PptxHandler.create({ initialSlideCount: 1 });
	deck = await handler.save(data.slides);
	handler.dispose();
	container = document.createElement('div');
	document.body.append(container);
	root = createRoot(container);
});

afterEach(async () => {
	await act(async () => root.unmount());
	container.remove();
	stubs.restore();
	if (hadActEnvironment) {
		globalThis.IS_REACT_ACT_ENVIRONMENT = previousActEnvironment;
	} else {
		delete globalThis.IS_REACT_ACT_ENVIRONMENT;
	}
});

async function render(fonts: readonly HostFont[]): Promise<void> {
	await act(async () => {
		root.render(<PowerPointViewer content={deck} fonts={fonts} googleFonts={false} />);
	});
}

test('registers the fonts prop as faces, follows changes and removes them on unmount', async () => {
	await render([
		{ family: 'Host Sans', data: fontBytes(1) },
		{ family: 'Host Url', src: 'data:font/ttf;base64,AAEAAA==' },
	]);
	await vi.waitFor(() => expect(stubs.fontSet.families()).toStrictEqual(['Host Sans', 'Host Url']));
	expect(document.querySelector('style[data-pptx-user-fonts]')).toBeNull();

	await render([{ family: 'Host Url', src: 'data:font/ttf;base64,AAEAAA==' }]);
	await vi.waitFor(() => expect(stubs.fontSet.families()).toStrictEqual(['Host Url']));
	expect(stubs.fontSet.deleted.map((face) => (face as { family: string }).family)).toStrictEqual([
		'Host Sans',
	]);

	await act(async () => root.unmount());
	expect(stubs.fontSet.size).toBe(0);
	root = createRoot(container);
});
