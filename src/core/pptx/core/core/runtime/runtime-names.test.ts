import { describe, expect, it } from 'vitest';
import type { PptxThemeColorScheme, PptxThemeFormatScheme, XmlObject } from '../../types';
import { normalizeColorSchemeIndex, parseOverrideClrMapping } from './color-scheme-index';
import { orderSlideRootChildren } from './slide-save-xml-order';
import {
	buildTransitionEnvelope,
	extensionUsageOf,
	refreshChoiceRequirements,
} from './slide-transition-envelope-build';
import { applySmartArtColorTransform } from './smartart-colors-builder';
import { resolveTableBackgroundFillRef } from './table-style-entry-parse';
import { resolveTableStyleLineRef } from './table-style-line-ref';
import { THEME_COLOR_SCHEME_KEYS, applyColorSchemeToMap } from './theme-scheme-edit';

// A name read from the file (a colour-map value, a label name, an element
// prefix or local name) is looked up in a table of real entries; a name that is only a member of
// Object.prototype is an unknown name. Only the all-lowercase members survive where the reader
// lowercases (`constructor`, `__proto__`); the others are checked where the reader does not.
const NAMES = ['constructor', '__proto__', 'toString', 'valueOf', 'hasOwnProperty'];
const localName = (key: string): string => {
	const bare = key.startsWith('@_') ? key.slice(2) : key;
	return bare.slice(bare.lastIndexOf(':') + 1);
};

describe('colour scheme index', () => {
	it('still reads a real alias', () => {
		expect(normalizeColorSchemeIndex('bg1')).toBe('lt1');
	});
	for (const name of ['constructor', '__proto__']) {
		it(`drops ${name} like an unknown value`, () => {
			expect(normalizeColorSchemeIndex(name)).toBeUndefined();
			const invalid: string[] = [];
			const parsed = parseOverrideClrMapping(
				{ '@_bg1': name, '@_tx1': 'dk1' } as XmlObject,
				(alias) => invalid.push(alias),
			);
			expect(parsed).toStrictEqual({ tx1: 'dk1' });
			expect(invalid).toStrictEqual(['bg1']);
		});
	}
});

describe('slide root child order', () => {
	const order = (tag: string) =>
		Object.keys(
			orderSlideRootChildren(
				{
					'p:extLst': {},
					'p:timing': {},
					[tag]: {},
					'p:transition': {},
					'p:cSld': {},
				} as unknown as XmlObject,
				localName,
			),
		).map((key) => (key === tag ? 'unknown' : key));
	for (const name of NAMES) {
		it(`ranks <p:${name}> like an unknown element`, () => {
			expect(order(`p:${name}`)).toStrictEqual(order('p:notAName'));
		});
	}
});

describe('transition extension prefixes', () => {
	const transition = (prefix: string): XmlObject =>
		({
			'@_spd': 'slow',
			[`@_${prefix}:dur`]: '800',
			[`${prefix}:x`]: {},
			'p14:flythrough': {},
		}) as XmlObject;
	for (const name of NAMES) {
		it(`ignores the prefix ${name}`, () => {
			const usage = extensionUsageOf(transition(name));
			expect(usage).toStrictEqual({ elements: ['p14'], all: ['p14'] });
			const envelope = buildTransitionEnvelope(transition(name), usage, 'p14');
			expect(
				Object.keys(envelope['mc:Choice'] as XmlObject).filter((k) => k.includes(name)),
			).toStrictEqual([]);
			const branch: XmlObject = {};
			refreshChoiceRequirements(branch, usage, 'p14', localName);
			expect(Object.keys(branch)).toStrictEqual(['@_xmlns:p14', '@_Requires']);
		});
	}
});

describe('SmartArt colour role names', () => {
	const colorsDef = (name: string): XmlObject => ({
		'dgm:styleLbl': [
			{
				'@_name': name,
				'dgm:fillClrLst': { 'a:srgbClr': { '@_val': 'AABBCC' } },
				'dgm:linClrLst': { 'a:srgbClr': { '@_val': '112233' } },
			},
		],
	});
	const transform = {
		fillColors: [],
		lineColors: [],
		roleColors: { node1: { fill: ['#112233'], line: ['#445566'] } },
	};
	for (const name of NAMES) {
		it(`leaves a label named ${name} like an unknown label`, () => {
			const def = colorsDef(name);
			expect(applySmartArtColorTransform(def, transform as never, localName)).toBe(false);
			expect(def).toStrictEqual(colorsDef(name));
		});
	}
});

describe('table style scheme colour names', () => {
	const colorMap = { accent1: '#4472C4' };
	const formatScheme: PptxThemeFormatScheme = {
		fillStyles: [{ kind: 'solid', rawNode: { 'a:schemeClr': { '@_val': 'phClr' } } }],
		effectStyles: [],
		backgroundFillStyles: [],
		lineStyles: [{ width: 1, rawNode: { 'a:solidFill': { 'a:schemeClr': { '@_val': 'phClr' } } } }],
	} as never;
	for (const name of ['constructor', '__proto__']) {
		it(`reads the fill reference colour ${name} like an unknown name`, () => {
			const fill = (key: string) =>
				resolveTableBackgroundFillRef(
					{ idx: 1, color: { schemeColor: key } },
					formatScheme,
					colorMap,
				);
			expect(fill(name)).toStrictEqual(fill('notAName'));
		});
		it(`reads the line reference colour ${name} like an unknown name`, () => {
			const ref = (key: string) => ({ idx: 1, color: { schemeColor: key } });
			expect(resolveTableStyleLineRef(ref(name), formatScheme, colorMap)).toStrictEqual(
				resolveTableStyleLineRef(ref('notAName'), formatScheme, colorMap),
			);
		});
	}
});

describe('theme colour map routing', () => {
	const scheme = Object.fromEntries(
		THEME_COLOR_SCHEME_KEYS.map((key) => [key, '112233']),
	) as unknown as PptxThemeColorScheme;
	for (const name of ['constructor', '__proto__']) {
		it(`routes bg1 to ${name} like an unknown slot`, () => {
			const map: Record<string, string> = {};
			applyColorSchemeToMap(map, scheme, { bg1: name });
			const reference: Record<string, string> = {};
			applyColorSchemeToMap(reference, scheme, { bg1: 'notAName' });
			expect(map).toStrictEqual(reference);
			expect(typeof map['bg1']).not.toBe('function');
		});
	}
});
