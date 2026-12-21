import { readdirSync, readFileSync } from 'node:fs';
import { expect, it } from 'vitest';
import { parseVsdx } from './parser';
import { readVisioShapeSheet } from './shape-sheet';

const folder = new URL('./__fixtures__/', import.meta.url);

it('reads the sheet of the first shape, page and document of drawings Visio saved', async () => {
	const names = readdirSync(folder).filter((name) => name.endsWith('.vsdx'));
	expect(names.length).toBeGreaterThan(5);
	for (const name of names) {
		const bytes = new Uint8Array(readFileSync(new URL(name, folder)));
		const page = (await parseVsdx(bytes)).pages[0]!;
		const pageSheet = await readVisioShapeSheet(bytes, { pageId: page.id });
		expect(
			pageSheet.sections.some((section) => section.title === 'Page Properties'),
			name,
		).toBe(true);
		await readVisioShapeSheet(bytes, { document: true });
		const shape = page.shapes[0];
		if (!shape) continue;
		const { sections } = await readVisioShapeSheet(bytes, { pageId: page.id, shapeId: shape.id });
		const transform = sections.find((section) => section.title === 'Shape Transform')!;
		const width = transform.cells.find((cell) => cell.name === 'Width');
		expect(width?.value ?? '0 in', `${name}: ${width?.value}`).toMatch(/^-?[\d.e-]+ [a-z]+$/);
	}
}, 60_000);
