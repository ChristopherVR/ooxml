// @vitest-environment jsdom
import type { ImagePptxElement, MediaPptxElement, PptxSlide } from 'ooxml-core/pptx';
import { CAMERA_CLIP_EXTENSION } from 'ooxml-core/pptx/editor/render/slide-operations';
import { afterEach, expect, it, vi } from 'vitest';

import type { RecordTarget } from '../render/ribbon-record-commands';
import { openRecordDialog } from './ribbon-record-dialog';

const make = vi.hoisted(() => vi.fn());
vi.mock('./cameo-insert', () => ({ createCameoElement: make }));

afterEach(() => {
	document.body.replaceChildren();
	vi.clearAllMocks();
});

const clip = (id: string, width: number): MediaPptxElement => ({
	...{ id, type: 'media', mediaType: 'video', shapeType: 'ellipse' },
	...{ x: 10, y: 20, width, height: 100, extensionXml: [CAMERA_CLIP_EXTENSION] },
});
const slide = (number: number, elements: PptxSlide['elements']): PptxSlide => ({
	...{ id: `s${number}`, rId: `rId${number}`, slideNumber: number, elements },
});

it('turns the clips of all slides into Cameos of their own frame, in one step', async () => {
	let made = 0;
	make.mockImplementation(async (): Promise<ImagePptxElement> => {
		made += 1;
		return {
			...{ id: `cameo-${made}`, type: 'image', liveFeed: true, cropShape: 'ellipse' },
			...{ x: 0, y: 0, width: 1, height: 1 },
		};
	});
	const host = document.createElement('div');
	document.body.append(host);
	const commitSlides = vi.fn();
	const slides = [slide(1, [clip('a', 100)]), slide(2, []), slide(3, [clip('b', 200)])];
	const target: RecordTarget = {
		...{ slides, slideIndex: 0, canvasSize: { width: 800, height: 600 } },
		...{ insert: vi.fn(), commitSlides },
	};
	openRecordDialog(
		host,
		'record.manage.reset',
		() => target,
		(key) => key,
	);
	const buttons = [...host.querySelectorAll('office-ui-dialog button')];
	buttons
		.find(({ textContent }) => textContent === 'pptx.print.allSlides')!
		.dispatchEvent(new MouseEvent('click'));
	await vi.waitFor(() => expect(commitSlides).toHaveBeenCalledOnce());
	const [first, second, third] = commitSlides.mock.calls[0]![0] as PptxSlide[];
	expect(first!.elements).toMatchObject([{ liveFeed: true, shapeType: 'ellipse', width: 100 }]);
	expect(second).toBe(slides[1]);
	expect(third!.elements).toMatchObject([{ liveFeed: true, x: 10, width: 200 }]);
	expect(first!.elements[0]!.id).not.toBe(third!.elements[0]!.id);
	expect(make.mock.calls.map(([, , , frame]) => frame?.width)).toEqual([undefined, 100, 200]);
	await vi.waitFor(() => expect(host.querySelector('office-ui-dialog[open]')).toBeNull());
});
