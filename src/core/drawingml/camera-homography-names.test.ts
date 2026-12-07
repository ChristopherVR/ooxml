import { describe, expect, it } from 'vitest';

import { getCameraHomography } from './camera-homography';

// `a:camera/@prst` is read from the file and looked up in a plain table.
const NAMES = ['constructor', '__proto__', 'toString', 'valueOf', 'hasOwnProperty'];

describe('camera homographies for names of Object.prototype members', () => {
	it.each(NAMES)('has none for %s', (name) => {
		expect(getCameraHomography(name)).toBeUndefined();
	});
	it('still has one for a measured preset', () => {
		expect(getCameraHomography('isometricTopUp')).toBeDefined();
	});
});
