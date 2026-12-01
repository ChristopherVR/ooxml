// A colour name read from a file is untrusted. A host resolver that looks the
// name up in a plain object (`scheme[name]`) answers an `Object.prototype` member for names such as
// `constructor` or `__proto__`, so the resolver must never ask the host for such a name and must
// read the preset table by own property.
import { describe, expect, it } from 'vitest';
import { resolveDrawingColor, type DrawingColorTheme } from './drawing-color';
import { resolveDrawingShadowXml } from './drawing-shadow';
import type { DrawingColor } from './types';

const SCHEME: Readonly<Record<string, string>> = { accent1: '#4472C4', dk1: '#000000' };
/** The shape the chart and shape painters build: a closure over a plain object. */
const plainObjectTheme: DrawingColorTheme = { scheme: (name) => SCHEME[name] };

const MEMBER_NAMES = ['constructor', '__proto__', 'toString', 'hasOwnProperty', 'valueOf'];

const colour = (kind: DrawingColor['kind'], value: string): DrawingColor => ({
	kind,
	value,
	transforms: [],
});

describe('resolveDrawingColor with a file-supplied colour name', () => {
	it('still resolves a real scheme name and a real preset name', () => {
		expect(resolveDrawingColor(colour('scheme', 'accent1'), plainObjectTheme)?.hex).toBe('#4472C4');
		expect(resolveDrawingColor(colour('preset', 'red'))?.hex).toBe('#FF0000');
	});

	it('reads an unknown scheme or preset name as no colour', () => {
		expect(resolveDrawingColor(colour('scheme', 'nope'), plainObjectTheme)).toBeUndefined();
		expect(resolveDrawingColor(colour('preset', 'nope'))).toBeUndefined();
	});

	it.each(MEMBER_NAMES)('reads the scheme name %s as no colour', (name) => {
		expect(resolveDrawingColor(colour('scheme', name), plainObjectTheme)).toBeUndefined();
	});

	it.each(MEMBER_NAMES)('never asks the host theme for the scheme name %s', (name) => {
		const asked: string[] = [];
		const theme: DrawingColorTheme = {
			scheme: (asking) => {
				asked.push(asking);
				return '#123456';
			},
		};
		expect(resolveDrawingColor(colour('scheme', name), theme)).toBeUndefined();
		expect(asked).toEqual([]);
	});

	it.each(MEMBER_NAMES)('reads the preset name %s as no colour', (name) => {
		// Without the own-property read the table answers a function, and the resolver throws
		// `color.replace is not a function`. Record the throw as data so the failure is a failed
		// assertion on `threw`, not a bare TypeError out of the test body.
		let threw = false;
		let resolved: unknown;
		try {
			resolved = resolveDrawingColor(colour('preset', name));
		} catch {
			threw = true;
		}
		expect({ threw, resolved }).toEqual({ threw: false, resolved: undefined });
	});

	it.each(MEMBER_NAMES)(
		'reads the system colour name %s without a fallback as no colour',
		(name) => {
			let threw = false;
			let resolved: unknown;
			try {
				resolved = resolveDrawingColor(colour('system', name));
			} catch {
				threw = true;
			}
			expect({ threw, resolved }).toEqual({ threw: false, resolved: undefined });
		},
	);

	it.each(MEMBER_NAMES)(
		'reads a shadow whose colour is the scheme name %s as no shadow',
		(name) => {
			const xml = `<a:effectLst xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:outerShdw blurRad="38100" dist="38100" dir="2700000"><a:schemeClr val="${name}"/></a:outerShdw></a:effectLst>`;
			expect(resolveDrawingShadowXml(xml, plainObjectTheme)).toBeUndefined();
		},
	);
});
