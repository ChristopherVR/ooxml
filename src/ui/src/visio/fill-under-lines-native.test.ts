import { readFile } from 'node:fs/promises';
import { resolve } from 'node:path';
import { expect, it } from 'vitest';
import { parseVsdx } from 'ooxml-core/visio';
import { renderPage } from './render-svg';

it('paints the fill of a shape under all of its lines, as Visio does', async () => {
	// The UI suite runs from src/ui.
	const fixture = resolve(process.cwd(), '../core/visio/__fixtures__/fill-under-lines-native');
	const native = JSON.parse(await readFile(`${fixture}.json`, 'utf8')) as Record<
		string,
		{ line: string; fill: string }
	>;
	const model = await parseVsdx(new Uint8Array(await readFile(`${fixture}.vsdx`)));
	const { svg, dispose } = renderPage(model, model.pages[0]!);
	expect(model.pages[0]!.shapes).toHaveLength(Object.keys(native).length);
	for (const shape of model.pages[0]!.shapes) {
		const paths = [...svg.querySelectorAll(`[data-shape-id="${shape.id}"] > path`)];
		const painted = (paint: string) =>
			paths.flatMap((path, index) =>
				(path.getAttribute(paint) ?? 'none') === 'none' ? [] : [index],
			);
		const [fills, lines] = [painted('fill'), painted('stroke')];
		// In Visio the lines keep their colour where they cross the fill, even a transparent one.
		expect(paths[lines[0]!]!.getAttribute('stroke'), shape.nameU).toBe(native[shape.nameU!]!.line);
		expect(fills, shape.nameU).toHaveLength(1);
		const crossing = lines.filter((index) => index !== fills[0]);
		expect(Math.min(...crossing), shape.nameU).toBeGreaterThan(fills[0]!);
	}
	dispose();
});
