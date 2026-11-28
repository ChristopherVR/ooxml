// @vitest-environment happy-dom
/**
 * `useViewerBuildingBlocks({ fonts })`, as `PowerPointViewer`'s `fonts`: the faces are registered
 * before a loaded deck is shown (the load hands the controller to `prepareDeckWebfonts`, which
 * waits for it), the toolbar's font pickers offer the families, a change applies live, and
 * unmount removes the faces.
 */
import type { HostFont } from 'ooxml-ui/pptx';
import { PptxHandler } from 'pptx-viewer-core';
import React, { act } from 'react';
import { createRoot } from 'react-dom/client';
import type { Root } from 'react-dom/client';
import { afterEach, beforeAll, beforeEach, describe, expect, it, vi } from 'vitest';

import { fontBytes, installHostFontStubs } from './host-fonts.test-support';
import type { HostFontStubs } from './host-fonts.test-support';
import { useViewerBuildingBlocks } from './useViewerBuildingBlocks';
import type { ViewerBuildingBlocksResult } from './useViewerBuildingBlocks';

const webfonts = vi.hoisted(() => ({
	calls: [] as { hostFonts?: { ready: Promise<unknown> } | null }[],
}));
vi.mock(import('ooxml-ui/pptx'), async (original) => {
	const actual = await original();
	return {
		...actual,
		prepareDeckWebfonts: ((options: Parameters<typeof actual.prepareDeckWebfonts>[0]) => {
			webfonts.calls.push(options);
			return actual.prepareDeckWebfonts(options);
		}) as typeof actual.prepareDeckWebfonts,
	};
});

let deck: Uint8Array;
let stubs: HostFontStubs;
let root: Root;
let container: HTMLDivElement;
let latest: ViewerBuildingBlocksResult;
/** The host faces in the document at the first render that showed the loaded deck. */
let facesWhenShown: string[] | undefined;
const hadActEnvironment = Object.hasOwn(globalThis, 'IS_REACT_ACT_ENVIRONMENT');
const previousActEnvironment = globalThis.IS_REACT_ACT_ENVIRONMENT;

beforeAll(async () => {
	const { handler, data } = await PptxHandler.create({ initialSlideCount: 1 });
	deck = await handler.save(data.slides);
	handler.dispose();
});

function Harness(props: { content: Uint8Array | null; fonts?: readonly HostFont[] }) {
	// No Google Fonts: the host fonts are waited for with downloads off as well.
	latest = useViewerBuildingBlocks({
		content: props.content,
		fonts: props.fonts,
		googleFonts: false,
	});
	if (!latest.loading && latest.canvasProps.activeSlide && !facesWhenShown) {
		facesWhenShown = stubs.fontSet.families();
	}
	return <div />;
}

async function tick(): Promise<void> {
	await act(async () => {
		await new Promise((resolve) => {
			setTimeout(resolve, 0);
		});
	});
}

async function render(content: Uint8Array | null, fonts?: readonly HostFont[]): Promise<void> {
	await act(async () => root.render(<Harness content={content} fonts={fonts} />));
	await tick();
}

const sans: HostFont = { family: 'Host Sans', data: fontBytes(1) };
const serif: HostFont = { family: 'Host Serif', data: fontBytes(2) };

beforeEach(() => {
	globalThis.IS_REACT_ACT_ENVIRONMENT = true;
	stubs = installHostFontStubs();
	webfonts.calls = [];
	facesWhenShown = undefined;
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

describe('useViewerBuildingBlocks fonts', () => {
	it('registers the host fonts before the loaded deck is shown', async () => {
		await render(deck, [sans]);
		await vi.waitFor(
			async () => {
				await tick();
				expect(latest.loading).toBeFalsy();
				expect(latest.canvasProps.activeSlide).toBeDefined();
			},
			{ timeout: 10000 },
		);
		expect(latest.error).toBeNull();
		// The load handed the controller to the webfont step, which waits for it.
		expect(webfonts.calls.length).toBeGreaterThan(0);
		const hostFonts = webfonts.calls[0]?.hostFonts;
		expect(hostFonts).toBeTruthy();
		await expect(hostFonts?.ready).resolves.toMatchObject({ families: ['Host Sans'] });
		expect(facesWhenShown).toStrictEqual(['Host Sans']);
		expect(latest.toolbarProps.customFontFamilies).toStrictEqual(['Host Sans']);
	});

	it('applies a fonts change live and removes the faces on unmount', async () => {
		await render(null, [sans]);
		await vi.waitFor(() => expect(stubs.fontSet.families()).toStrictEqual(['Host Sans']));
		const [sansFace] = stubs.fontSet.added;

		await render(null, [serif]);
		await vi.waitFor(() => expect(stubs.fontSet.families()).toStrictEqual(['Host Serif']));
		expect(stubs.fontSet.deleted).toStrictEqual([sansFace]);
		await vi.waitFor(() =>
			expect(latest.toolbarProps.customFontFamilies).toStrictEqual(['Host Serif']),
		);

		await act(async () => root.unmount());
		expect(stubs.fontSet.size).toBe(0);
		root = createRoot(container);
	});
});
