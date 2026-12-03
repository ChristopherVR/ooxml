import { unzipSync, strFromU8 } from 'fflate';
import { describe, expect, it } from 'vitest';
import { oversizedAppXml, withAppProperties } from '../../opc/__fixtures__/oversized-app';
import { MAX_PROPERTY_PART_BYTES } from '../../opc/properties/index';
import { createWorkbook } from '../workbook';
import { saveXlsx } from '../write';
import { DeferredPartMap } from './deferred-parts';
import { loadXlsx } from './load';

const APP = 'docProps/app.xml';

// Issue 701: a 48 MB `docProps/app.xml` was inflated, decoded and parsed on every open and
// parsed and rewritten again on every save.
describe('an extended-properties part over the property-part bound', () => {
	it('is not inflated on open or save, is reported, and is saved byte for byte', async () => {
		const xml = oversizedAppXml(MAX_PROPERTY_PART_BYTES + 1);
		const workbook = await loadXlsx(withAppProperties(await saveXlsx(createWorkbook()), xml));
		const parts = workbook.source!.parts as DeferredPartMap;
		expect(parts).toBeInstanceOf(DeferredPartMap);
		expect(parts.deferredSize(APP)).toBe(new TextEncoder().encode(xml).byteLength);
		expect(workbook.properties.company).toBeUndefined();
		expect(workbook.properties.template).toBeUndefined();
		expect(workbook.warnings).toContain(
			'The document properties part docProps/app.xml is larger than 1 MiB; its properties are not read, and the part is saved unchanged.',
		);
		const saved = await saveXlsx(workbook);
		expect(parts.deferredSize(APP)).toBeDefined();
		expect(strFromU8(unzipSync(saved)[APP]!)).toBe(xml);
		// Read on demand, it is the source part.
		expect(strFromU8(parts.get(APP)!)).toBe(xml);
		expect(parts.deferredSize(APP)).toBeUndefined();
	});

	it('is still read and refreshed up to the bound', async () => {
		const xml = oversizedAppXml(MAX_PROPERTY_PART_BYTES - 1024);
		const workbook = await loadXlsx(withAppProperties(await saveXlsx(createWorkbook()), xml));
		expect(workbook.properties.company).toBe('Contoso');
		expect(workbook.warnings.some((w) => w.includes(APP))).toBe(false);
	});
});

describe('DeferredPartMap', () => {
	it('behaves as a map, inflating a deferred part once when it is read or iterated', () => {
		let inflations = 0;
		const map = new DeferredPartMap();
		map.set('a', new Uint8Array([1]));
		map.defer('b', 2, () => (inflations++, new Uint8Array([2, 2])));
		map.set('c', new Uint8Array([3]));
		expect(map.size).toBe(3);
		expect(map.has('b')).toBe(true);
		expect([...map.keys()]).toEqual(['a', 'b', 'c']);
		expect(inflations).toBe(0);
		expect([...map.values()].map((v) => v.length)).toEqual([1, 2, 1]);
		expect(map.get('b')).toEqual(new Uint8Array([2, 2]));
		expect(inflations).toBe(1);
		map.defer('d', 1, () => (inflations++, new Uint8Array([4])));
		map.set('d', new Uint8Array([5]));
		expect(map.get('d')).toEqual(new Uint8Array([5]));
		map.defer('e', 1, () => (inflations++, new Uint8Array([6])));
		expect(map.delete('e')).toBe(true);
		expect(map.has('e')).toBe(false);
		expect(inflations).toBe(1);
		expect(new Map(map).get('b')).toEqual(new Uint8Array([2, 2]));
	});
});
