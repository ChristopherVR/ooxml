import { readFileSync } from 'node:fs';
import { convertMetafileToSvgTree } from 'emf-converter';
import { expect, it } from 'vitest';
import type { VisioMetafileTreeConverter } from './convert-metafile';
import { parseVsdx } from './parser';
import native from './__fixtures__/metafile-adjustments-native.json';

const metafileConverter = convertMetafileToSvgTree as VisioMetafileTreeConverter;

it('adjusts bitmaps but no metafiles, as Visio does', async () => {
	const url = new URL('./__fixtures__/metafile-adjustments-native.vsdx', import.meta.url);
	const { pages } = await parseVsdx(new Uint8Array(readFileSync(url)), { metafileConverter });
	for (const [kind, expected] of Object.entries(native)) {
		const picture = (column: string) =>
			pages[0]!.shapes.find((shape) => shape.nameU === `${kind} ${column}`)!.image!;
		expect(picture('half transparent').opacity, kind).toBe(expected['half transparent']);
		expect(picture('transparent').opacity, kind).toBe(expected.transparent);
		expect(picture('bright').brightness !== undefined, kind).toBe(expected.adjusted);
		expect(picture('contrast').contrast !== undefined, kind).toBe(expected.adjusted);
	}
});
