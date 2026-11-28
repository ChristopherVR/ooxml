// @vitest-environment happy-dom
/**
 * `useHostFonts`: the host `fonts` prop becomes faces in the document's `FontFaceSet` (no
 * `<style>` element), an equal list registers nothing again, a change removes the faces it drops,
 * unmount removes the rest, and a StrictMode double mount leaves one registration.
 */
import type { HostFont } from 'ooxml-ui/pptx';
import React, { act, StrictMode, useRef } from 'react';
import { createRoot } from 'react-dom/client';
import type { Root } from 'react-dom/client';
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';

import { glyphOutlineFontCache } from '../utils/glyph-outline-cache';
import { fontBytes, installHostFontStubs } from './host-fonts.test-support';
import type { HostFontStubs } from './host-fonts.test-support';
import { useHostFonts } from './useHostFonts';
import type { HostFontsBinding } from './useHostFonts';

let stubs: HostFontStubs;
let root: Root;
let container: HTMLDivElement;
let latest: HostFontsBinding;
const hadActEnvironment = Object.hasOwn(globalThis, 'IS_REACT_ACT_ENVIRONMENT');
const previousActEnvironment = globalThis.IS_REACT_ACT_ENVIRONMENT;

function Harness({ fonts }: { fonts?: readonly HostFont[] }) {
	const rootRef = useRef<HTMLDivElement | null>(null);
	latest = useHostFonts(fonts, rootRef);
	return <div ref={rootRef} />;
}

async function settle(): Promise<void> {
	await act(async () => {
		await latest.hostFontsRef.current?.ready;
		await new Promise((resolve) => {
			setTimeout(resolve, 0);
		});
	});
}

async function render(fonts?: readonly HostFont[], strict = false): Promise<void> {
	await act(async () =>
		root.render(
			strict ? (
				<StrictMode>
					<Harness fonts={fonts} />
				</StrictMode>
			) : (
				<Harness fonts={fonts} />
			),
		),
	);
	await settle();
}

const sansBytes = fontBytes(1);
const serifBytes = fontBytes(2);

beforeEach(() => {
	globalThis.IS_REACT_ACT_ENVIRONMENT = true;
	stubs = installHostFontStubs();
	container = document.createElement('div');
	document.body.append(container);
	root = createRoot(container);
});

afterEach(async () => {
	await act(async () => root.unmount());
	container.remove();
	stubs.restore();
	vi.restoreAllMocks();
	if (hadActEnvironment) {
		globalThis.IS_REACT_ACT_ENVIRONMENT = previousActEnvironment;
	} else {
		delete globalThis.IS_REACT_ACT_ENVIRONMENT;
	}
});

describe('useHostFonts', () => {
	it('registers byte and URL fonts as faces and reports their families', async () => {
		await render([
			{ family: 'Host Sans', data: sansBytes },
			{ family: 'Host Url', src: 'data:font/ttf;base64,AAEAAA==' },
		]);
		expect(stubs.fontSet.families()).toStrictEqual(['Host Sans', 'Host Url']);
		expect(latest.families).toStrictEqual(['Host Sans', 'Host Url']);
		expect(document.querySelector('style[data-pptx-user-fonts]')).toBeNull();
	});

	it('ignores a new array of the same entries', async () => {
		await render([{ family: 'Host Sans', data: sansBytes }]);
		const families = latest.families;
		await render([{ family: 'Host Sans', data: sansBytes }]);
		expect(stubs.fontSet.added).toHaveLength(1);
		expect(stubs.fontSet.deleted).toHaveLength(0);
		expect(latest.families).toBe(families);
	});

	it('removes the faces a change drops, and the rest on unmount', async () => {
		await render([{ family: 'Host Sans', data: sansBytes }]);
		const [sans] = stubs.fontSet.added;
		await render([{ family: 'Host Serif', data: serifBytes }]);
		expect(stubs.fontSet.deleted).toStrictEqual([sans]);
		expect(stubs.fontSet.families()).toStrictEqual(['Host Serif']);
		expect(latest.families).toStrictEqual(['Host Serif']);

		await act(async () => root.unmount());
		expect(stubs.fontSet.size).toBe(0);
		root = createRoot(container);
	});

	it('keeps one registration through a StrictMode double mount', async () => {
		await render([{ family: 'Host Sans', data: sansBytes }], true);
		expect(stubs.fontSet.families()).toStrictEqual(['Host Sans']);
		expect(latest.families).toStrictEqual(['Host Sans']);
		expect(latest.hostFontsRef.current).not.toBeNull();

		await act(async () => root.unmount());
		expect(stubs.fontSet.size).toBe(0);
		root = createRoot(container);
	});

	it('gives the byte fonts to the WordArt glyph outline cache', async () => {
		const register = vi.spyOn(glyphOutlineFontCache, 'registerFontBytes').mockReturnValue(false);
		await render([{ family: 'Host Sans', data: sansBytes, bold: true }]);
		await vi.waitFor(() =>
			expect(register).toHaveBeenCalledWith('Host Sans', true, false, sansBytes),
		);
	});
});
