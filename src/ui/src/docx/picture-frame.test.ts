// @vitest-environment jsdom
import { describe, expect, it, vi } from 'vitest';
import { PICTURE_FRAME_ID, pictureFrameSvg } from 'ooxml-core/docx';
import { pictureElement } from './print-picture';
import { pictureFrameElement, placePicture, resolvePictureParts } from './picture-frame';

const outline = {
	widthEmu: 38100,
	fill: {
		kind: 'solid' as const,
		color: { kind: 'srgb' as const, value: 'FF0000', transforms: [] },
	},
};

describe('picture frames', () => {
	it('fills the frame with the picture and strokes the border outside it', () => {
		const markup = pictureFrameSvg(
			{ outline, widthPx: 160, heightPx: 80 },
			undefined,
			PICTURE_FRAME_ID,
		)!;
		const svg = pictureFrameElement(
			document,
			markup,
			PICTURE_FRAME_ID,
			undefined,
			'blob:picture',
			160,
			80,
		)!;
		const fill = svg.querySelector('[data-picture-fill]')!.getAttribute('fill')!;
		const pattern = svg.querySelector(`pattern${fill.slice(4, -1)}`);
		expect(pattern?.querySelector('image')?.getAttribute('href')).toBe('blob:picture');
		const border = svg.querySelector('path[stroke]')!;
		expect(border.getAttribute('stroke')).toBe('#FF0000');
		expect(border.getAttribute('transform')).toBe('translate(-2 -2)');
		// Two frames of the same picture keep their own ids.
		const again = pictureFrameElement(document, markup, PICTURE_FRAME_ID, undefined, 'x', 1, 1)!;
		expect(again.innerHTML).not.toContain(`${PICTURE_FRAME_ID}-1-`);
	});

	it('turns a 3-D picture once its drawing code has loaded, and at once after that', async () => {
		const markup = pictureFrameSvg(
			{ outline, widthPx: 160, heightPx: 80 },
			undefined,
			PICTURE_FRAME_ID,
		)!;
		const draw = () =>
			pictureFrameElement(document, markup, PICTURE_FRAME_ID, undefined, 'blob:picture', 160, 80, {
				scene: { cameraPreset: 'perspectiveRelaxed' },
			})!;
		const first = draw();
		await vi.waitFor(() => expect(first.style.transform).toMatch(/matrix3d|rotate/));
		expect(draw().style.transform).toBe(first.style.transform);
	});

	it('draws a bordered picture in Print Layout in its frame', () => {
		const frameSvg = pictureFrameSvg(
			{ outline, widthPx: 160, heightPx: 80 },
			undefined,
			PICTURE_FRAME_ID,
		);
		const element = pictureElement(
			{
				partName: 'word/media/image1.png',
				contentType: 'image/png',
				widthPx: 160,
				heightPx: 80,
				...(frameSvg ? { frameSvg } : {}),
			},
			() => 'blob:picture',
		);
		expect(element.querySelector('svg.dve-picture-frame path[stroke="#FF0000"]')).not.toBeNull();
		expect(element.querySelector('img')).toBeNull();
	});

	it('points grouped pictures at their bytes, and drops the ones without', () => {
		const svg = new DOMParser().parseFromString(
			'<svg xmlns="http://www.w3.org/2000/svg"><image href="docx-part:word/media/image1.png"/><image href="docx-part:word/media/gone.png"/><image href="data:image/png;base64,AA"/></svg>',
			'image/svg+xml',
		).documentElement;
		resolvePictureParts(svg, (part, type) =>
			part.endsWith('image1.png') ? `blob:${type}` : undefined,
		);
		const hrefs = Array.from(svg.getElementsByTagName('image'), (image) =>
			image.getAttribute('href'),
		);
		expect(hrefs).toEqual(['blob:image/png', null, 'data:image/png;base64,AA']);
	});
});

describe('placePicture', () => {
	const node = (attrs: Record<string, unknown>) =>
		({ attrs: { widthPx: 100, heightPx: 50, ...attrs } }) as never;

	it('puts a Behind Text picture under the text and clears it when moved in line', () => {
		const dom = document.createElement('span');
		placePicture(
			dom,
			node({
				anchored: true,
				placement: JSON.stringify({ wrap: 'none', behindText: true, offsetXPx: 30, offsetYPx: 6 }),
			}),
		);
		expect(dom.className).toBe('dve-picture dve-float-absolute dve-float-behind');
		expect(dom.style.top).toBe('6px');
		placePicture(dom, node({ anchored: false }));
		expect(dom.className).toBe('dve-picture');
		expect(dom.style.cssText).toBe('');
	});

	it("keeps Word's effect extent around an inline picture", () => {
		const dom = document.createElement('span');
		placePicture(
			dom,
			node({ inlineEffectExtentPx: JSON.stringify({ left: 4, top: 4, right: 4, bottom: 3 }) }),
		);
		expect(dom.style.margin).toBe('4px 4px 3px');
	});
});
