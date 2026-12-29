import { readFileSync } from 'node:fs';
import JSZip from 'jszip';
import { expect, it } from 'vitest';
import type { VisioPage } from './model';
import { mergeVisioPages } from './parse-incremental';
import { parseVsdx } from './parser';
import { box, line, patternMasters, use } from './pattern-test-fixtures';
import { cell, fixture, rectangle, shape } from './test-fixtures';

const bytes = new Uint8Array(
	readFileSync(new URL('./__fixtures__/pattern-pages-native.vsdx', import.meta.url)),
);
const drawing = await parseVsdx(bytes);
const [lines, ink] = drawing.pages as [VisioPage, VisioPage];
const pattern = (page: VisioPage, name: string) =>
	page.shapes.find((shape) => shape.nameU === name)!.geometry[0]!.pattern;

const fallbacks = await parseVsdx(
	new Uint8Array(
		readFileSync(new URL('./__fixtures__/pattern-fallbacks-native.vsdx', import.meta.url)),
	),
);
it.each([
	['Peak', 11],
	['Crest', 6],
] as const)(
	'draws %s with %i repeats when a formula uses another page as a fallback',
	(name, repeats) => {
		const [display, source] = fallbacks.pages;
		const direct = pattern(display!, `${name} 0`)!;
		const paint = direct.line![0]!;
		expect(paint.style.lineColor).toBe('#d2232d');
		expect(paint.path.match(/M/g)).toHaveLength(repeats);
		// THEMEVAL and IFERROR, with the pattern itself or its name in another sheet.
		for (const i of [1, 2, 3, 4, 5, 6, 7, 8, 11])
			expect(pattern(display!, `${name} ${i}`), `row ${i}`).toEqual(direct);
		// The saved #DIV/0! has V=0 in arithmetic. Even 0+254 supplies no master.
		for (const [i, value] of [
			[9, 1],
			[10, 254],
		] as const) {
			const control = display!.shapes.find((shape) => shape.nameU === `${name} ${i}`)!;
			expect(control.style.linePattern).toBe(value);
			expect(control.geometry[0]!.pattern).toBeUndefined();
		}
		expect(pattern(source!, `${name} return`)?.line?.[0]?.path).toEqual(
			pattern(source!, `${name} source`)!.line![0]!.path,
		);
	},
);

it.each(['Peak', 'Crest'])(
	'follows %s across pages in both directions as in the Visio 16 PNG',
	(name) => {
		const direct = pattern(lines, `${name} 0`)!;
		if (name === 'Peak') expect(direct.line![0]!.style.lineColor).toBe('#d2232d');
		else expect(direct.over![0]!.style.fill).toBe('#d2232d');
		// A shape reference, GUARD, SETATREF and a name in the other page's PageSheet.
		for (const i of [1, 2, 3, 4])
			expect(pattern(lines, `${name} ${i}`), `row ${i}`).toEqual(direct);
		const back = pattern(ink, `${name} return`)!;
		expect(back).toBeDefined();
		const part = name === 'Peak' ? 'line' : 'over';
		expect(back[part]![0]!.path).toBe(pattern(ink, `${name} source`)![part]![0]!.path);
	},
);

it('does not report a missing master when a pattern comes from another page', () => {
	expect(drawing.diagnostics.filter((d) => d.code === 'unsupported-custom-line-pattern')).toEqual(
		[],
	);
});

it('requires a whole read after an edit on either side of a pattern reference', async () => {
	for (const { id } of drawing.pages) {
		const part = await parseVsdx(bytes, { pages: [id] });
		expect(part.pages.map((page) => page.id)).toEqual([id]);
		expect(mergeVisioPages(drawing, part, [id])).toBeUndefined();
	}
});

it('checks the previous dependencies when an edit removes the last reference', async () => {
	const drawingWith = (formula: string) =>
		fixture({
			pages: [formula, use('dots')].map((f, i) => ({
				id: String(i),
				contents: `<Shapes>${line(2, cell('LinePattern', 254, f))}</Shapes>`,
			})),
			masters: patternMasters([{ name: 'dots', flags: 1 }]),
		});
	const earlier = await parseVsdx(await drawingWith('Pages[Page 2]!Sheet.1!LinePattern'));
	const partial = await parseVsdx(await drawingWith(use('dots')), { pages: ['0'] });
	expect(mergeVisioPages(earlier, partial, ['0'])).toBeUndefined();
});

async function replace(path: string, change: (xml: string) => string) {
	const zip = await JSZip.loadAsync(bytes);
	zip.file(path, change(await zip.file(path)!.async('string')));
	return parseVsdx(await zip.generateAsync({ type: 'uint8array' }));
}

it('keeps local references on the page being followed and bounds cross-page cycles', async () => {
	const cycle = await replace('visio/pages/page2.xml', (xml) =>
		xml.replace('Sheet.1!LinePattern', 'Pages[Lines]!Sheet.3!LinePattern'),
	);
	expect(pattern(cycle.pages[0]!, 'Peak 1')).toBeUndefined();
	expect(pattern(cycle.pages[0]!, 'Crest 1')).toBeDefined();
	expect(cycle.diagnostics.some((d) => d.code === 'unsupported-custom-line-pattern')).toBe(true);
});

it('resolves a page by universal or local name and never guesses among ambiguous names', async () => {
	const pages = 'visio/pages/pages.xml';
	const local = await replace(pages, (xml) => xml.replace("NameU='Ink'", "NameU='Source'"));
	expect(pattern(local.pages[0]!, 'Peak 1')).toEqual(pattern(lines, 'Peak 0'));
	const ambiguous = await replace(pages, (xml) => xml.replace("NameU='Lines'", "NameU='Ink'"));
	expect(pattern(ambiguous.pages[0]!, 'Peak 1')).toBeUndefined();
});

it('also resolves fill patterns and both ends of a line without mixing up local shape IDs', async () => {
	const page = (id: string, ref: (name: string, kind: string) => string) => ({
		id,
		contents: `<Shapes>${line(
			2,
			cell('BeginArrow', 254, ref('BeginArrow', 'end')) +
				cell('EndArrow', 254, ref('EndArrow', 'end')),
		)}${shape(
			'2',
			box(1) + cell('FillPattern', 254, ref('FillPattern', 'fill')) + rectangle,
		)}</Shapes>`,
	});
	const { pages } = await parseVsdx(
		await fixture({
			pages: [
				page('0', (_, kind) => use(kind)),
				page('1', (name, kind) => `Pages[page 1]!Sheet.${kind === 'fill' ? 2 : 1}!${name}`),
			],
			masters: patternMasters([
				{ name: 'end', flags: 2 },
				{ name: 'fill', flags: 4 },
			]),
		}),
	);
	const paints = (page: VisioPage) => page.shapes.map((s) => s.geometry[0]!.pattern);
	const [ends, fill] = paints(pages[1]!);
	expect(ends?.over).toHaveLength(2);
	expect(fill?.fill?.length).toBeGreaterThan(0);
	expect(paints(pages[1]!)).toEqual(paints(pages[0]!));
});
