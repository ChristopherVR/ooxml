import { describe, expect, it } from 'vitest';
import { cssFontFamily } from './css-font-family';

// A font name from the file is looked up in a plain table.
const PROTOTYPE_NAMES = ['constructor', '__proto__', 'toString', 'valueOf', 'hasOwnProperty'];

describe('font names that name Object.prototype members', () => {
	it.each(PROTOTYPE_NAMES)('%s gets a quoted family like any unknown font', (name) => {
		const css = cssFontFamily(name);
		expect(typeof css).toBe('string');
		expect(css).toBe(`"${name}", "Calibri", "Carlito", "Segoe UI", sans-serif`);
	});
});
