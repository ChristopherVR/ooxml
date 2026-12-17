import { describe, expect, it } from 'vitest';

import {
	buildStrokePathD,
	cursorForTool,
	LASER_POINTER_DOT_SIZE_PX,
	laserPointerDotStyle,
} from './annotation-overlay';

describe('buildStrokePathD', () => {
	it('returns an empty string for no points', () => {
		expect(buildStrokePathD([])).toBe('');
	});

	it('builds a single M command for one point', () => {
		expect(buildStrokePathD([{ x: 3, y: 4 }])).toBe('M 3 4');
	});

	it('builds M followed by L commands for a polyline', () => {
		expect(
			buildStrokePathD([
				{ x: 0, y: 0 },
				{ x: 10, y: 5 },
				{ x: 20, y: 15 },
			]),
		).toBe('M 0 0 L 10 5 L 20 15');
	});
});

describe('cursorForTool', () => {
	it('hides the native cursor for the laser tool', () => {
		expect(cursorForTool('laser')).toBe('none');
	});

	it('uses a crosshair for pen, highlighter, and eraser', () => {
		expect(cursorForTool('pen')).toBe('crosshair');
		expect(cursorForTool('highlighter')).toBe('crosshair');
		expect(cursorForTool('eraser')).toBe('crosshair');
	});

	it('falls back to the default cursor for "none"', () => {
		expect(cursorForTool('none')).toBe('default');
	});
});

describe('laserPointerDotStyle', () => {
	it('is a fixed-size round dot centred on a fractional position', () => {
		expect(laserPointerDotStyle({ x: 0.25, y: 0.5 })).toStrictEqual({
			position: 'absolute',
			left: '25%',
			top: '50%',
			width: `${LASER_POINTER_DOT_SIZE_PX}px`,
			height: `${LASER_POINTER_DOT_SIZE_PX}px`,
			marginLeft: `${-LASER_POINTER_DOT_SIZE_PX / 2}px`,
			marginTop: `${-LASER_POINTER_DOT_SIZE_PX / 2}px`,
			borderRadius: '50%',
			background: '#ef4444',
			boxShadow: expect.stringMatching(/px/),
			pointerEvents: 'none',
		});
	});

	it('places the dot in pixels when asked', () => {
		const style = laserPointerDotStyle({ x: 120, y: 45 }, 'px');

		expect(style.left).toBe('120px');
		expect(style.top).toBe('45px');
	});

	it('keeps the same pixel size wherever it is placed (no slide-relative size)', () => {
		const a = laserPointerDotStyle({ x: 0, y: 0 });
		const b = laserPointerDotStyle({ x: 1600, y: 900 }, 'px');

		expect(a.width).toBe(a.height);
		expect(a.width).toBe(b.width);
		expect(a.width).toMatch(/^\d+px$/);
		expect(LASER_POINTER_DOT_SIZE_PX).toBeLessThanOrEqual(24);
	});
});
