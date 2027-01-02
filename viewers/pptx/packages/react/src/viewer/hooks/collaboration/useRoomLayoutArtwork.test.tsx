// @vitest-environment happy-dom
import type { PptxElement, PptxSlide } from 'pptx-viewer-core';
import React, { act, useState } from 'react';
import type { Dispatch, SetStateAction } from 'react';
import { createRoot } from 'react-dom/client';
import { expect, it, vi } from 'vitest';

import { useRoomLayoutArtwork } from './useRoomLayoutArtwork';

const slide = (id: string, layoutPath: string): PptxSlide =>
	({ id, rId: id, slideNumber: 1, elements: [], layoutPath }) as PptxSlide;
const artwork = [{ id: 'layout-pic', type: 'picture' }] as unknown as PptxElement[];

it('reads the pictures of a layout that somebody gave a slide', async () => {
	const handlerRef = {
		current: {
			slideLayoutPath: () => undefined,
			followSlideLayout: vi.fn().mockResolvedValue(artwork),
		},
	};
	let setRoomSlides: Dispatch<SetStateAction<PptxSlide[]>> = () => {};
	let kept: Record<string, PptxElement[]> = {};
	function Probe(): null {
		const [slides, setSlides] = useState([slide('s1', 'one')]);
		const [templates, setTemplates] = useState<Record<string, PptxElement[]>>({});
		kept = templates;
		setRoomSlides = useRoomLayoutArtwork({
			slides,
			setSlides,
			templateElementsBySlideId: templates,
			handlerRef,
			updateTemplateElements: setTemplates,
		});
		return null;
	}
	const root = createRoot(document.createElement('div'));
	await act(async () => root.render(<Probe />));
	await act(async () => setRoomSlides([slide('s1', 'two'), slide('s2', 'one')]));
	await act(async () => vi.waitFor(() => expect(Object.keys(kept)).toStrictEqual(['s1', 's2'])));
	expect(handlerRef.current.followSlideLayout.mock.calls).toStrictEqual([
		['s1', 'two'],
		['s2', 'one'],
	]);
	// The layout came from the room: the slide has its path in this page's file from now on.
	const arrived = [{ id: 'layout-arrived', type: 'picture' }] as unknown as PptxElement[];
	handlerRef.current.followSlideLayout.mockResolvedValue(arrived);
	await act(async () => setRoomSlides([slide('s1', 'two'), slide('s2', 'here')]));
	await act(async () => vi.waitFor(() => expect(kept.s2).toStrictEqual(arrived)));
	expect(kept.s1).toStrictEqual(artwork);
	await act(async () => root.unmount());
});
