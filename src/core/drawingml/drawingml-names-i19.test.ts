import { describe, expect, it } from 'vitest';
import { parseXml } from '../xml/index';
import { parseDrawingEffects } from './drawing-effects';
import { parseDrawingRunProperties } from './read-run-properties';

// A child element name of a:rPr read from the file is looked up in the table
// of font slots; a name that is only a member of Object.prototype is an unknown element and stays
// verbatim in extraXml, exactly as `notAName` does.
const PROTOTYPE_NAMES = ['constructor', '__proto__', 'toString', 'hasOwnProperty', 'valueOf'];
const A = 'http://schemas.openxmlformats.org/drawingml/2006/main';
const rPrOf = (inner: string) => parseXml(`<a:rPr xmlns:a="${A}">${inner}</a:rPr>`).documentElement;

describe('drawingml run property child names', () => {
	it('still reads a real font slot', () => {
		expect(parseDrawingRunProperties(rPrOf('<a:latin typeface="Arial"/>'))).toEqual({
			latin: { typeface: 'Arial' },
		});
	});

	for (const name of PROTOTYPE_NAMES) {
		it(`keeps an element named ${name} verbatim like an unknown element`, () => {
			const result = parseDrawingRunProperties(rPrOf(`<a:${name} typeface="Arial"/>`));
			const unknown = parseDrawingRunProperties(rPrOf('<a:notAName typeface="Arial"/>'));
			expect(Object.keys(result ?? {})).toEqual(Object.keys(unknown ?? {}));
			expect(Object.keys(result ?? {})).toEqual(['extraXml']);
			expect(result?.extraXml).toHaveLength(1);
			expect(result?.extraXml?.[0]).toContain(name);
		});
	}
});

describe('drawingml effect element names', () => {
	const effectsOf = (inner: string) =>
		parseDrawingEffects(
			parseXml(`<a:effectLst xmlns:a="${A}">${inner}</a:effectLst>`).documentElement,
		);

	it('still reads a real effect', () => {
		expect(effectsOf('<a:glow rad="1000"/>')?.effects[0]?.kind).toBe('glow');
	});

	for (const name of PROTOTYPE_NAMES) {
		it(`reads an effect element named ${name} as unsupported like an unknown element`, () => {
			const effect = effectsOf(`<a:${name}/>`)?.effects[0];
			expect(effect?.kind).toBe('unsupported');
			expect(effect?.kind).toBe(effectsOf('<a:notAName/>')?.effects[0]?.kind);
		});
	}
});
