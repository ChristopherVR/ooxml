import { describe, expect, it } from 'vitest';
import { detectOfficeKind } from './model';

// The extension of an attachment name is looked up in a plain table.
const PROTOTYPE_NAMES = ['constructor', '__proto__', 'toString', 'valueOf', 'hasOwnProperty'];

describe('attachment extensions that name Object.prototype members', () => {
	it.each(PROTOTYPE_NAMES)('x.%s is not an Office file', (ext) => {
		expect(detectOfficeKind(`report.${ext}`)).toBe('other');
	});
	it('still falls back to the MIME type', () => {
		expect(detectOfficeKind('report.constructor', 'application/vnd.ms-visio.drawing')).toBe('vsdx');
	});
});
