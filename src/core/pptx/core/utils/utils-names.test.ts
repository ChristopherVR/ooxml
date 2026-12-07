import { describe, expect, it } from 'vitest';
import type { XmlObject } from '../types';
import { buildSmartArtColorRoleMap } from './smartart-color-lists';
import type { SmartArtColorListDeps } from './smartart-color-lists';

// The role map is keyed by `dgm:styleLbl/@name`. An attribute value
// `__proto__` is not renamed by the XML parser, and `map['__proto__'] = {...}` on a plain object
// replaces its prototype instead of adding an entry, so a later read of `fill` or `line` returns
// that label's own colour arrays.
const DEPS: SmartArtColorListDeps = {
	getChild: (node: XmlObject | undefined, name: string) =>
		node?.[`dgm:${name}`] as XmlObject | undefined,
	parseColorChoice: (node: XmlObject | undefined) => {
		const val = (node?.['a:srgbClr'] as XmlObject | undefined)?.['@_val'];
		return val ? `#${String(val)}` : undefined;
	},
	resolveScheme: () => undefined,
};

const label = (name: string): XmlObject => ({
	'@_name': name,
	'dgm:fillClrLst': { 'a:srgbClr': [{ '@_val': 'FF0000' }] },
	'dgm:linClrLst': { 'a:srgbClr': [{ '@_val': '00FF00' }] },
});

describe('SmartArt colour role map with a label named __proto__', () => {
	it('keeps a real label', () => {
		expect(Object.keys(buildSmartArtColorRoleMap([label('node1')], DEPS))).toStrictEqual(['node1']);
	});
	it('does not replace the prototype of the map', () => {
		const map = buildSmartArtColorRoleMap([label('__proto__'), label('node1')], DEPS);
		expect(Object.keys(map)).toStrictEqual(['__proto__', 'node1']);
		const lookup = (name: string) => (Object.hasOwn(map, name) ? map[name] : undefined);
		expect(lookup('fill')).toBeUndefined();
		expect(Object.hasOwn(map, 'fill')).toBe(false);
		expect((map as Record<string, unknown>)['fill']).toBeUndefined();
	});
});
