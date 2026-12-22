/** A save of a deck open in a shared session says so (`PptxHandlerSaveOptions.sharedSession`). */
import type { PptxHandler } from 'pptx-viewer-core';
import React from 'react';
import { renderToStaticMarkup } from 'react-dom/server';
import { describe, expect, it, vi } from 'vitest';

import { useSerialize } from './useSerialize';
import type { SerializeSlides, UseSerializeInput } from './useSerialize';

async function savedOptions(sharedSession: boolean | undefined): Promise<unknown> {
	const save = vi.fn().mockResolvedValue(new Uint8Array([1]));
	const input: UseSerializeInput = {
		slides: [],
		templateElementsBySlideId: {},
		activeSlideIndex: 0,
		canvasSize: { width: 960, height: 540 },
		guides: [],
		headerFooter: {},
		presentationProperties: {},
		customShows: [],
		sections: [],
		coreProperties: undefined,
		appProperties: undefined,
		customProperties: [],
		tagCollections: [],
		slideMasters: [],
		notesMaster: undefined,
		handoutMaster: undefined,
		handlerRef: { current: { save } as unknown as PptxHandler },
		inlineEditingElementIdRef: { current: null },
		inlineEditingTextRef: { current: '' },
		sharedSession,
	};
	const captured: { serialize?: SerializeSlides } = {};
	function Harness(): null {
		captured.serialize = useSerialize(input);
		return null;
	}
	renderToStaticMarkup(<Harness />);
	await captured.serialize!();
	return save.mock.calls[0]![1];
}

describe('useSerialize in a shared session', () => {
	it('passes the flag on, and leaves it out otherwise', async () => {
		expect(await savedOptions(true)).toMatchObject({ sharedSession: true });
		expect(await savedOptions(undefined)).not.toHaveProperty('sharedSession');
	});
});
