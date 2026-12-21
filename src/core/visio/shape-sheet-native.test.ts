import { readdirSync, readFileSync } from 'node:fs';
import { expect, it } from 'vitest';
import { parseVsdx, parseVsdxWithSheets } from './parser';
import type { Sheet } from './sheet';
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

it('resolves one shape alone as it is resolved with the whole page', async () => {
	const cellsOf = (sheet: Sheet) => [sheet.cells, sheet.sections];
	for (const name of readdirSync(folder).filter((item) => item.endsWith('.vsdx'))) {
		const bytes = new Uint8Array(readFileSync(new URL(name, folder)));
		const pageId = (await parseVsdx(bytes)).pages[0]!.id;
		const whole = new Map<string | undefined, unknown>();
		await parseVsdxWithSheets(bytes, { pages: [pageId] }, (id, effective) => {
			if (!whole.has(id)) whole.set(id, cellsOf(effective));
		});
		const ids = [...whole.keys()];
		for (const id of [...ids.slice(0, 8), ids.at(-1)]) {
			let alone: unknown;
			await parseVsdxWithSheets(
				bytes,
				{ pages: [pageId] },
				(found, effective) => {
					if (found === id) alone ??= cellsOf(effective);
				},
				{ shapeId: id },
			);
			expect(alone, `${name}: ${id}`).toEqual(whole.get(id));
		}
	}
}, 60_000);
