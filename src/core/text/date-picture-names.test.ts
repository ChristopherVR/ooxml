import { describe, expect, it } from 'vitest';

import { ooxmlDateTimeFieldPicture } from './date-picture';

// A date field's type is read from the file and looked up (lower-cased) in a plain table.
const NAMES = ['constructor', '__proto__', 'toString', 'valueOf', 'hasOwnProperty', 'Constructor'];

describe('date field types that name Object.prototype members', () => {
	it.each(NAMES)('%s names no picture', (name) => {
		expect(ooxmlDateTimeFieldPicture(name)).toBeUndefined();
	});
	it('still reads a predefined type', () => {
		expect(ooxmlDateTimeFieldPicture('datetime1')).toBeDefined();
	});
});
