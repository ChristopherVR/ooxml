import { describe, expect, it } from 'vitest';

import { placePopup } from './popup-placement';

const VIEW = { viewportWidth: 1024, viewportHeight: 768 };

describe('placePopup', () => {
	it('hangs below the trigger when it fits', () => {
		const placed = placePopup({
			anchor: { left: 100, top: 100, bottom: 130 },
			width: 200,
			height: 300,
			...VIEW,
		});
		expect(placed).toStrictEqual({ left: 100, top: 134, maxHeight: null, side: 'below' });
	});

	it('caps its height below the trigger instead of sliding up over it', () => {
		const placed = placePopup({
			anchor: { left: 100, top: 100, bottom: 130 },
			width: 200,
			height: 900,
			...VIEW,
		});
		expect(placed.side).toBe('below');
		expect(placed.top).toBe(134);
		expect(placed.maxHeight).toBe(768 - 130 - 4 - 8);
		expect(placed.top).toBeGreaterThan(130);
	});

	it('flips above a trigger near the bottom of the window', () => {
		const placed = placePopup({
			anchor: { left: 900, top: 600, bottom: 630 },
			width: 200,
			height: 300,
			...VIEW,
		});
		expect(placed.side).toBe('above');
		expect(placed.top + 300).toBe(600 - 4);
		expect(placed.left).toBe(1024 - 200 - 8);
		expect(placed.maxHeight).toBeNull();
	});
});
