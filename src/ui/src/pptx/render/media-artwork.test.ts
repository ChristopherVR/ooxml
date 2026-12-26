import type { MediaPptxElement } from 'ooxml-core/pptx';
import { expect, it } from 'vitest';

import { mediaArtworkClipPath, mediaFrameStyle } from './media-artwork';

const video: MediaPptxElement = {
	id: 'clip',
	type: 'media',
	mediaType: 'video',
	x: 0,
	y: 0,
	width: 160,
	height: 90,
};

it('clips media artwork to the preset silhouette outside fullscreen playback', () => {
	expect(mediaArtworkClipPath({ ...video, shapeType: 'rect' })).toBeUndefined();
	expect(mediaArtworkClipPath({ ...video, shapeType: 'ellipse' })).toBe('ellipse(50% 50%)');
	expect(mediaArtworkClipPath({ ...video, shapeType: 'hexagon' })).toBeTruthy();
	expect(mediaArtworkClipPath({ ...video, shapeType: 'ellipse' }, true)).toBeUndefined();
});

const pictureOf = (style: ReturnType<typeof mediaFrameStyle>): string =>
	decodeURIComponent(/svg\+xml,([^"]+)/u.exec(String(style?.background))?.[1] ?? '');

it('draws the outline and the shadow of a video in a layer that leaves the video free', () => {
	expect(mediaFrameStyle(video)).toBeUndefined();
	const framed = {
		...{ ...video, shapeType: 'ellipse' },
		shapeStyle: {
			...{ strokeColor: '#FF0000', strokeWidth: 4, shadowColor: '#000000', shadowOpacity: 0.5 },
			...{ shadowBlur: 8, shadowOffsetX: 3, shadowOffsetY: 4 },
		},
	};
	const style = mediaFrameStyle(framed);
	// The line, twice the blur and the distance of the shadow.
	expect(style).toMatchObject({ inset: '-25px', pointerEvents: 'none' });
	const svg = pictureOf(style);
	expect(svg).toContain('viewBox="-25 -25 210 140"');
	expect(svg).toContain('stroke-width="4"');
	expect(svg).toMatch(/mask="url\(#m\)".+filter:drop-shadow/u);
	const line = mediaFrameStyle({
		...framed,
		shapeStyle: { strokeColor: '#FF0000', strokeWidth: 4 },
	});
	expect(pictureOf(line)).not.toContain('<mask');
	const { strokeColor: _color, strokeWidth: _width, ...shadow } = framed.shapeStyle;
	const bare = pictureOf(mediaFrameStyle({ ...framed, shapeType: 'rect', shapeStyle: shadow }));
	expect(bare).toContain('<mask');
	expect(bare).not.toContain('stroke-width');
	expect(mediaFrameStyle(framed, true)).toBeUndefined();
	expect(mediaFrameStyle({ ...framed, mediaType: 'audio' })).toBeUndefined();
});
