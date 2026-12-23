import type { PptxElement, PptxSlide } from 'ooxml-core/pptx';
import { describe, expect, it } from 'vitest';

import { DEFAULT_SLIDE_BACKGROUND, getSlideBackgroundStyle } from './slide-background';

function slide(overrides: Partial<PptxSlide>): PptxSlide {
	return { id: 'slide1', rId: 'rId1', slideNumber: 1, elements: [], ...overrides };
}

describe('getSlideBackgroundStyle', () => {
	it('renders a preset pattern over its background colour', () => {
		const style = getSlideBackgroundStyle(
			slide({
				backgroundColor: '#FF0000',
				backgroundPattern: { preset: 'pct10', fgColor: '#FF0000', bgColor: '#00FF00' },
			}),
		);

		expect(style['background-color']).toBe('#00FF00');
		expect(style['background-image']).toContain('data:image/svg+xml');
		expect(style['background-image']).toContain('%23FF0000');
		expect(style['background-image']).toContain('%2300FF00');
		expect(style['background-repeat']).toBe('repeat');
	});

	it('keeps the flat fallback for an unknown pattern preset', () => {
		const style = getSlideBackgroundStyle(
			slide({
				backgroundPattern: { preset: 'futurePattern', bgColor: '#123456' },
			}),
		);

		expect(style['background-color']).toBe('#123456');
		expect(style['background-image']).toBeUndefined();
	});

	it('gives an image fill precedence over a gradient', () => {
		const style = getSlideBackgroundStyle(
			slide({
				backgroundImage: 'data:image/png;base64,AAA',
				backgroundGradient: 'linear-gradient(#000, #fff)',
			}),
		);

		expect(style['background-image']).toBe('url("data:image/png;base64,AAA")');
	});

	it('paints one picture, and no gradient that is not one', () => {
		const picture = getSlideBackgroundStyle(
			slide({ backgroundImage: 'data:image/png;base64,AA) , url(https://example.test/b.png' }),
		)['background-image'];
		expect(picture).toMatch(/^url\("[^"]*"\)$/u);
		const style = getSlideBackgroundStyle(
			slide({
				backgroundImage: 'data:text/html,<p>',
				backgroundGradient: 'linear-gradient(#000, #fff), url(https://example.test/a.png)',
				backgroundColor: '#123456',
			}),
		);
		expect(style['background-image']).toBeUndefined();
		expect(style['background-color']).toBe('#123456');
	});

	it.each([
		[0, 'none'],
		[
			50,
			'linear-gradient(rgba(18, 52, 86, 0.5), rgba(18, 52, 86, 0.5)), url("data:image/png;base64,AAA")',
		],
		[100, 'url("data:image/png;base64,AAA")'],
	] as const)(
		'composites a fixed picture opacity (%i%%) over the stage color',
		(amount, expected) => {
			const style = getSlideBackgroundStyle(
				slide({
					backgroundColor: '#123456',
					backgroundImage: 'data:image/png;base64,AAA',
					backgroundImageProperties: {
						imageEffects: { alphaModFix: amount },
						fillRectLeft: 0.2,
					},
				}),
				{ widthPx: 960, heightPx: 540 },
			);
			expect(style['background-image']).toBe(expected);
			expect(style['--pptx-slide-bg-image']).toBe(expected);
			expect(style['background-color']).toBe('#123456');
			expect(style['background-size']).toBe('80% 100%');
			expect(style['--pptx-slide-bg-size']).toBe('768px 540px');
		},
	);

	it.each([
		{ imageEffects: { alphaModFix: Number.NaN } },
		{ imageEffects: { alphaModFix: -5 } },
		{ imageEffects: { alphaModFix: 125 } },
		{ imageEffects: { alphaModFix: 50, alphaInv: {} } },
	])('leaves unsupported picture effects unchanged: %j', (properties) => {
		const style = getSlideBackgroundStyle(
			slide({
				backgroundImage: 'data:image/png;base64,AAA',
				backgroundImageProperties: properties,
			}),
		);
		expect(style['background-image']).toBe('url("data:image/png;base64,AAA")');
	});

	it('maps the selected source rectangle into the full slide rather than showing uncropped image edges', () => {
		const style = getSlideBackgroundStyle(
			slide({
				backgroundImage: 'data:image/png;base64,AAA',
				backgroundImageProperties: { cropLeft: 0.25, cropTop: 0.25, cropBottom: 0.25 },
			}),
			{ widthPx: 960, heightPx: 540 },
		);

		expect(style['background-size']).toBe('133.33333333333334% 200%');
		expect(style['background-position']).toBe('100% 50%');
		expect(style['--pptx-slide-bg-size']).toBe('1280px 1080px');
		expect(style['--pptx-slide-bg-x']).toBe('-320px');
		expect(style['--pptx-slide-bg-y']).toBe('-270px');
	});

	it('shows source outsets as margins and keeps the remaining source crop', () => {
		const style = getSlideBackgroundStyle(
			slide({
				backgroundImage: 'data:image/png;base64,AAA',
				backgroundImageProperties: { cropLeft: -0.25, cropRight: -0.25, cropBottom: 0.5 },
			}),
			{ widthPx: 960, heightPx: 540 },
		);

		expect(style['background-size']).toBe('66.66666666666667% 200%');
		expect(style['background-position']).toBe('50% 0%');
		expect(style['background-repeat']).toBe('no-repeat');
		expect(style['--pptx-slide-bg-size']).toBe('640px 1080px');
		expect(style['--pptx-slide-bg-x']).toBe('160px');
	});

	it('shifts a full-size source rectangle in slide lengths when the insets cancel', () => {
		const shifted = slide({
			backgroundImage: 'data:image/png;base64,AAA',
			backgroundImageProperties: {
				cropLeft: -0.25,
				cropRight: 0.25,
				cropTop: 0.25,
				cropBottom: -0.25,
			},
		});
		const style = getSlideBackgroundStyle(shifted, { widthPx: 960, heightPx: 540 });
		expect(style['background-size']).toBe('100% 100%');
		expect(style['background-position']).toBe('240px -135px');
		expect(style['--pptx-slide-bg-x']).toBe('240px');
		expect(style['--pptx-slide-bg-y']).toBe('-135px');
		expect(getSlideBackgroundStyle(shifted)['background-position']).toBeUndefined();
	});

	it('composes a source crop with a destination that covers the slide', () => {
		const style = getSlideBackgroundStyle(
			slide({
				backgroundImage: 'data:image/png;base64,AAA',
				backgroundImageProperties: {
					cropLeft: 0.25,
					cropRight: 0.25,
					cropTop: 0.25,
					cropBottom: 0.25,
					fillRectLeft: -0.25,
					fillRectRight: -0.25,
					fillRectTop: -0.25,
					fillRectBottom: -0.25,
				},
			}),
			{ widthPx: 960, heightPx: 540 },
		);
		expect(style['background-size']).toBe('300% 300%');
		expect(style['background-position']).toBe('50% 50%');
		expect(style['--pptx-slide-bg-size']).toBe('2880px 1620px');
		expect(style['--pptx-slide-bg-x']).toBe('-960px');
		expect(style['--pptx-slide-bg-y']).toBe('-540px');
	});

	it('places a stretched picture in the signed destination without filling the uncovered slide', () => {
		const style = getSlideBackgroundStyle(
			slide({
				backgroundImage: 'data:image/png;base64,AAA',
				backgroundImageProperties: {
					fillRectLeft: 0.2,
					fillRectRight: 0.1,
					fillRectTop: -0.25,
					fillRectBottom: 0.15,
				},
			}),
			{ widthPx: 960, heightPx: 540 },
		);

		expect(style['background-color']).toBe(DEFAULT_SLIDE_BACKGROUND);
		expect(style['background-size']).toBe('70% 110%');
		expect(style['background-position']).toBe('66.666667% 250%');
		expect(style['background-repeat']).toBe('no-repeat');
		expect(style['--pptx-slide-bg-size']).toBe('672px 594px');
		expect(style['--pptx-slide-bg-x']).toBe('192px');
		expect(style['--pptx-slide-bg-y']).toBe('-135px');
	});

	it('places a full-size shifted picture with slide-relative lengths, not percentages', () => {
		const shifted = slide({
			backgroundImage: 'data:image/png;base64,AAA',
			backgroundImageProperties: {
				fillRectLeft: 0.25,
				fillRectRight: -0.25,
				fillRectTop: -0.2,
				fillRectBottom: 0.2,
			},
		});
		const style = getSlideBackgroundStyle(shifted, { widthPx: 960, heightPx: 540 });

		expect(style['background-size']).toBe('100% 100%');
		expect(style['background-position']).toBe('240px -108px');
		expect(style['--pptx-slide-bg-x']).toBe('240px');
		expect(style['--pptx-slide-bg-y']).toBe('-108px');
		expect(getSlideBackgroundStyle(shifted)['background-position']).toBeUndefined();
		expect(
			getSlideBackgroundStyle(shifted, { widthPx: Number.NaN, heightPx: 540 })[
				'background-position'
			],
		).toBeUndefined();
	});

	it.each([
		{ cropLeft: 0.99, fillRectLeft: -1, fillRectRight: -1 },
		{ cropLeft: -1.1 },
		{ cropLeft: 0.8, cropRight: 0.3 },
		{ cropLeft: Number.NaN },
		{ fillRectLeft: 0.6, fillRectRight: 0.5 },
		{ fillRectTop: Number.NaN },
	])('keeps the existing fallback for unsupported or invalid crop geometry: %j', (properties) => {
		const style = getSlideBackgroundStyle(
			slide({
				backgroundImage: 'data:image/png;base64,AAA',
				backgroundImageProperties: properties,
			}),
			{ widthPx: 960, heightPx: 540 },
		);
		expect(style['background-size']).toBe('100% 100%');
		expect(style['background-position']).toBeUndefined();
		expect(style['--pptx-slide-bg-x']).toBe('0px');
	});

	it('covers what a crop cuts away inside a smaller destination', () => {
		const style = getSlideBackgroundStyle(
			slide({
				backgroundColor: '#112233',
				backgroundImage: 'data:image/png;base64,AAA',
				backgroundImageProperties: { cropLeft: 0.25, cropRight: 0.25, fillRectLeft: 0.5 },
			}),
			{ widthPx: 960, heightPx: 540 },
		);
		// Half a slide shows half the picture, so the picture is one slide wide, from a quarter on.
		// The right edge is cut off by the slide itself.
		expect(style['background-size']).toBe('100% 100%');
		expect(style['background-position']).toBe('240px 0%');
		expect(style['background-image']).toBe(
			'linear-gradient(to right, #112233 25%, transparent 25%, transparent 100%, #112233 100%), ' +
				'url("data:image/png;base64,AAA")',
		);
		expect(style['--pptx-slide-bg-image']).toBe(style['background-image']);
		expect(style['--pptx-slide-bg-x']).toBe('240px');
	});

	it('places a padded source in a moved destination without a cover', () => {
		const style = getSlideBackgroundStyle(
			slide({
				backgroundImage: 'data:image/png;base64,AAA',
				backgroundImageProperties: { cropLeft: -0.25, cropRight: -0.25, fillRectTop: 0.5 },
			}),
			{ widthPx: 960, heightPx: 540 },
		);
		expect(style['background-image']).toBe('url("data:image/png;base64,AAA")');
		expect(style['background-size']).toBe('66.666667% 50%');
		expect(style['background-position']).toBe('50% 100%');
	});

	it('repeats a tiled picture at its own size before that size is known', () => {
		const tiled = (properties: object) =>
			getSlideBackgroundStyle(
				slide({
					backgroundImage: 'data:image/png;base64,TILE',
					backgroundImageProperties: properties,
				}),
				{ widthPx: 960, heightPx: 540 },
			);
		const plain = tiled({ tileScaleX: 1, tileScaleY: 1, tileOffsetX: 12, tileAlignment: 'tl' });
		expect(plain['background-image']).toBe('url("data:image/png;base64,TILE")');
		expect(plain['background-size']).toBe('auto');
		expect(plain['background-position']).toBe('12px 0%');
		expect(plain['background-repeat']).toBe('repeat');
		expect(plain['--pptx-slide-bg-repeat']).toBe('repeat');
		expect(plain['--pptx-slide-bg-x']).toBe('12px');
		expect(tiled({ tileScaleX: 0.5, tileScaleY: 0.5 })['background-image']).toBe(
			'image-set(url("data:image/png;base64,TILE") 2x)',
		);
		expect(
			tiled({ tileScaleX: 1, tileScaleY: 1, imageEffects: { alphaModFix: 50 } })[
				'background-image'
			],
		).toMatch(/^linear-gradient\(.*, url\(/u);
		expect(tiled({ tileScaleX: 0, tileScaleY: Number.NaN })['background-size']).toBe('100% 100%');
	});

	it('gives a gradient precedence over a pattern', () => {
		const gradient = 'linear-gradient(#000, #fff)';
		const style = getSlideBackgroundStyle(
			slide({
				backgroundGradient: gradient,
				backgroundPattern: { preset: 'pct50', fgColor: '#000000', bgColor: '#FFFFFF' },
			}),
		);

		expect(style['background-image']).toBe(gradient);
	});

	it('anchors the gradient on the title placeholder as a rect-path gradient when shadeToTitle is set and the caller supplies a slide size', () => {
		// COM-measured against real PowerPoint (background-shade-to-title.ts):
		// `shadeToTitle` anchors the gradient on the title placeholder's bounds
		// as a rectangular path gradient; it does NOT recolour toward the
		// title's text colour despite the attribute's name.
		const title: PptxElement = {
			id: 'title1',
			type: 'text',
			x: 0,
			y: 0,
			width: 100,
			height: 50,
			text: 'Title',
			placeholderType: 'title',
			textSegments: [{ text: 'Title', style: { color: '#FF0000' } }],
		} as unknown as PptxElement;

		const gradient = 'linear-gradient(90.00deg, #000000 0%, #FFFFFF 100%)';
		const style = getSlideBackgroundStyle(
			slide({
				backgroundGradient: gradient,
				backgroundShadeToTitle: true,
				elements: [title],
			}),
			{ widthPx: 960, heightPx: 540 },
		);

		expect(style['background-image']).not.toBe(gradient);
		expect(style['background-image']).toMatch(/^url\("data:image\/svg\+xml,/u);
	});

	it('leaves the gradient untouched when shadeToTitle is unset', () => {
		const gradient = 'linear-gradient(90.00deg, #000000 0%, #FFFFFF 100%)';
		const style = getSlideBackgroundStyle(slide({ backgroundGradient: gradient }), {
			widthPx: 960,
			heightPx: 540,
		});
		expect(style['background-image']).toBe(gradient);
	});

	it('leaves the gradient untouched when shadeToTitle is set but there is no title placeholder', () => {
		const gradient = 'linear-gradient(90.00deg, #000000 0%, #FFFFFF 100%)';
		const style = getSlideBackgroundStyle(
			slide({ backgroundGradient: gradient, backgroundShadeToTitle: true, elements: [] }),
			{ widthPx: 960, heightPx: 540 },
		);
		expect(style['background-image']).toBe(gradient);
	});

	it('leaves the gradient untouched when shadeToTitle is set but the caller supplies no slide size', () => {
		const gradient = 'linear-gradient(90.00deg, #000000 0%, #FFFFFF 100%)';
		const title: PptxElement = {
			id: 'title1',
			type: 'text',
			x: 0,
			y: 0,
			width: 100,
			height: 50,
			placeholderType: 'title',
		} as unknown as PptxElement;
		const style = getSlideBackgroundStyle(
			slide({ backgroundGradient: gradient, backgroundShadeToTitle: true, elements: [title] }),
		);
		expect(style['background-image']).toBe(gradient);
	});
});
