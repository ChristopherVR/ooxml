import { readFileSync } from 'node:fs';
import { DOMParser } from '@xmldom/xmldom';
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { findPatternMaster } from './custom-pattern-source';
import type { VisioShape } from './model';
import { parseVsdx } from './parser';
import native from './__fixtures__/custom-pattern-names-native.json';
import formulas from './__fixtures__/custom-pattern-formulas-native.json';

/** The colours of a shape's line, of what its patterns paint, and of its members. */
function colors({ geometry, style, children }: VisioShape): string[] {
	const used = new Set<string>(children.flatMap(colors));
	for (const { pattern, stroke } of geometry) {
		if (stroke && style.linePattern && !pattern?.line) used.add(style.lineColor);
		for (const paint of [pattern?.fill, pattern?.line, pattern?.over].flatMap((all) => all ?? []))
			if (paint.style.fill !== 'none') used.add(paint.style.fill);
	}
	return [...used].sort();
}

describe('the master a custom pattern names, against Visio 16', async () => {
	const url = new URL('./__fixtures__/custom-pattern-names-native.vsdx', import.meta.url);
	const { pages, diagnostics } = await parseVsdx(new Uint8Array(readFileSync(url)));
	const find = (name: string) => pages[0]!.shapes.find((shape) => shape.nameU === name)!;

	it.each(Object.entries(native))('%s', (name, expected) => {
		expect(colors(find(name))).toEqual([...expected].sort());
	});
	it('says so only where Visio shows a solid line as well', () => {
		const missing = diagnostics.filter(({ message }) => message.includes('custom'));
		expect(missing.map(({ shapeId }) => Number(shapeId)).sort((a, b) => a - b)).toEqual(
			Object.keys(native)
				.map((name) => Number(find(name).id))
				.filter((id) => [6, 7, 8, 21, 22].includes(id)),
		);
	});
});

describe('the formula of a custom pattern, against Visio 16', async () => {
	const url = new URL('./__fixtures__/custom-pattern-names-native.vsdx', import.meta.url);
	const zip = await JSZip.loadAsync(readFileSync(url));
	const read = (path: string) => zip.file(path)!.async('string');
	const page = await read('visio/pages/page1.xml');
	const document = await read('visio/document.xml');
	const attribute = (formula: string) =>
		formula.replaceAll('&', '&amp;').replaceAll('"', '&quot;').replaceAll('<', '&lt;');
	const user = (name: string, value: string, formula: string) =>
		`<Row N='${name}'><Cell N='Value' V='${value}'${formula}/></Row>`;
	const sheet = `<DocumentSheet NameU='TheDoc' LineStyle='0' FillStyle='0' TextStyle='0'><Section N='User'>${user('Pick', 'blue', " U='STR'")}${user('Use', '254', ` F='${attribute('USE("blue")')}'`)}</Section></DocumentSheet>`;
	zip.file(
		'visio/document.xml',
		document
			.replace(/<DocumentSheet.*?<\/DocumentSheet>/s, '')
			.replace('</VisioDocument>', `${sheet}$&`),
	);

	it.each(Object.entries(formulas))('%s', async (formula, expected) => {
		zip.file(
			'visio/pages/page1.xml',
			page.replace(`F='USE(&quot;red&quot;)'`, () => `F='${attribute(formula)}'`),
		);
		const { pages } = await parseVsdx(await zip.generateAsync({ type: 'uint8array' }));
		expect(colors(pages[0]!.shapes.find(({ nameU }) => nameU === 'by name')!)).toEqual([expected]);
	});
	it('takes the local name of a master before the universal name of another', () => {
		const master = (id: string, name: string, nameU: string) => ({
			id,
			node: new DOMParser().parseFromString(
				`<Master ID='${id}' Name='${name}' NameU='${nameU}' PatternFlags='1'/>`,
				'application/xml',
			).documentElement as unknown as Element,
			shapes: [],
		});
		const records = [master('1', 'one', 'both'), master('2', 'both', 'two')];
		for (const order of [records, [...records].reverse()])
			expect(findPatternMaster(order, 'both', 'LinePattern')?.record.id).toBe('2');
	});
});
