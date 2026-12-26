import { describe, expect, it } from 'vitest';
import {
	chartBodyOrientation,
	chartTextOrientation,
	chartTitleOrientation,
	turnedBoxSize,
} from './text-orientation';

const body = (attributes: string) => ({
	text: 'x',
	paragraphs: [],
	sourceXml: `<a:bodyPr ${attributes}/><a:p><a:r><a:t>x</a:t></a:r></a:p>`,
});

describe('chart text orientation', () => {
	it('keeps the automatic orientation when the text body does not choose one', () => {
		expect(chartTextOrientation(undefined, undefined)).toBeUndefined();
		expect(chartTextOrientation(undefined, 'horz')).toBeUndefined();
		// Office writes rot="-60000000" for an automatic angle.
		expect(chartTextOrientation(-1000, 'horz')).toBeUndefined();
		expect(chartBodyOrientation(body('anchor="ctr" vertOverflow="clip"'))).toBeUndefined();
	});

	it.each([
		[0, 'horz', 0],
		[-90, 'horz', -90],
		[-45, undefined, -45],
		[0, 'vert', 90],
		[undefined, 'vert270', -90],
		[undefined, 'eaVert', 90],
		[90, 'vert', 180],
		[270, undefined, -90],
	])('turns rot %s with vert %s by %s degrees', (rotation, vertical, angle) => {
		expect(chartTextOrientation(rotation, vertical)).toEqual({ angle });
	});

	it('stacks the letters of WordArt vertical text', () => {
		expect(chartTextOrientation(0, 'wordArtVert')).toEqual({ angle: 0, stacked: 'ltr' });
		expect(chartTextOrientation(undefined, 'wordArtVertRtl')).toEqual({ angle: 0, stacked: 'rtl' });
	});

	it('reads the rich text of a title before its text properties', () => {
		const txPr = body('rot="-2700000"');
		expect(chartTitleOrientation({ txPr })).toEqual({ angle: -45 });
		expect(chartTitleOrientation({ tx: { rich: body('rot="0"') }, txPr })).toEqual({ angle: 0 });
		expect(chartTitleOrientation({ tx: { rich: body('') }, txPr })).toEqual({ angle: -45 });
	});

	it('measures the upright box of turned text', () => {
		expect(turnedBoxSize(100, 20, 0)).toEqual({ width: 100, height: 20 });
		expect(turnedBoxSize(100, 20, -90)).toEqual({ width: 20, height: 100 });
		const slanted = turnedBoxSize(100, 20, 45);
		expect(slanted.width).toBeCloseTo(84.85, 2);
		expect(slanted.height).toBeCloseTo(84.85, 2);
	});
});
