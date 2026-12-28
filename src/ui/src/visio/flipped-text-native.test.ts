import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';
import { expect, it } from 'vitest';
import { parseVsdx } from 'ooxml-core/visio';
import { copySnapshotScene } from 'ooxml-core/visio/ui';
import native from '../../../core/visio/__fixtures__/flipped-text-native.json';
import { renderPage } from './render-svg';
import { rowPlace } from './text-place.fixtures';

const fixture = resolve(process.cwd(), '../core/visio/__fixtures__/flipped-text-native.vsdx');

it('moves the text of a flipped shape but never mirrors its letters', async () => {
	const model = await parseVsdx(new Uint8Array(readFileSync(fixture)));
	// Printing and exports draw a copy of the scene.
	for (const scene of [model, copySnapshotScene(model)]) {
		const { svg, dispose } = renderPage(scene, scene.pages[0]!);
		for (const [name, { x, y, angle }] of Object.entries(native)) {
			const row = svg.querySelector(`[data-shape-name="${name}"] text > tspan`)!;
			const place = rowPlace(row);
			expect(place.mirrored, name).toBe(false);
			expect(place.angle, name).toBeCloseTo(angle, 0);
			expect(place.x, name).toBeCloseTo(x, 2);
			expect(place.y, name).toBeCloseTo(y, 2);
		}
		dispose();
	}
});
