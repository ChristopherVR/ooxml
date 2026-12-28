import { readFileSync } from 'node:fs';
import { expect, it } from 'vitest';
import { parseVsdx } from './parser';
import { assertShapeDetails } from './ui/scene-details';
import native from './__fixtures__/long-shape-text-native.json';

it('reads and shows a shape with texts longer than 8192 characters', async () => {
	const url = new URL('./__fixtures__/long-shape-text-native.vsdx', import.meta.url);
	const shape = (await parseVsdx(new Uint8Array(readFileSync(url)))).pages[0]!.shapes[0]!;
	expect(shape.shapeData![0]!.rawValue).toHaveLength(native.value);
	expect(shape.shapeData![0]!.label).toHaveLength(native.label);
	expect(shape.screenTip).toHaveLength(native.screenTip);
	expect(() => assertShapeDetails(shape, { rows: 0, characters: 0 })).not.toThrow();
});
