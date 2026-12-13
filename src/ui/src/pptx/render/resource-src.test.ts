import { describe, expect, it } from 'vitest';

import {
	captionTrackSrc,
	isSafeCaptionSrc,
	isSafeImageSrc,
	isSafeMediaSrc,
	mediaElementSrc,
	model3dPosterSrc,
} from './resource-src';

const UNSAFE = [
	undefined,
	'',
	'javascript:',
	' javascript:',
	'JaVaScRiPt:',
	'java\tscript:',
	'vbscript:',
	'data:text/html,<p>',
	'data:image/svg+xml',
	'//pictures.test/a.png',
	' https://pictures.test/a.png',
	'ppt/media/image1.png',
	'blob: x',
	'file:///c:/a.png',
];

describe('resource sources', () => {
	it('allows the pictures, clips and captions a surface makes or links', () => {
		for (const src of [
			'data:image/png;base64,AA==',
			'blob:https://app.test/1',
			'https://pictures.test/a.png',
		])
			expect(isSafeImageSrc(src)).toBe(true);
		for (const src of [
			'data:video/mp4;base64,AA==',
			'data:audio/mpeg;base64,AA==',
			'blob:null/1',
			'http://clips.test/a.mp4',
		])
			expect(isSafeMediaSrc(src)).toBe(true);
		for (const src of [
			'data:text/vtt;charset=utf-8,WEBVTT',
			'blob:https://app.test/2',
			'https://clips.test/a.vtt',
		])
			expect(isSafeCaptionSrc(src)).toBe(true);
	});

	it('refuses script schemes, other data types, scheme-relative addresses and package paths', () => {
		for (const src of UNSAFE) {
			expect(isSafeImageSrc(src)).toBe(false);
			expect(isSafeMediaSrc(src)).toBe(false);
			expect(isSafeCaptionSrc(src)).toBe(false);
		}
		expect(isSafeImageSrc('data:video/mp4;base64,AA==')).toBe(false);
		expect(isSafeMediaSrc('data:application/pdf;base64,AA==')).toBe(false);
		expect(isSafeCaptionSrc('data:image/png;base64,AA==')).toBe(false);
	});

	it('resolves element sources through the same checks', () => {
		const clip = 'data:video/mp4;base64,AA==';
		expect(
			mediaElementSrc({ mediaData: 'javascript:', mediaPath: 'm' }, new Map([['m', clip]])),
		).toBe(clip);
		expect(mediaElementSrc({ mediaPath: 'm' }, new Map([['m', 'javascript:']]))).toBeUndefined();
		const png = 'data:image/png;base64,AA==';
		expect(model3dPosterSrc({ posterImage: '//x.test/p.png', imageData: png })).toBe(png);
		expect(captionTrackSrc({ src: 'javascript:', content: 'WEBVTT' })).toBe(
			'data:text/vtt;charset=utf-8,WEBVTT',
		);
		expect(captionTrackSrc({ src: 'javascript:' })).toBeUndefined();
	});
});
