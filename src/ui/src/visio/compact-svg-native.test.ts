import { readdirSync, readFileSync } from 'node:fs';
import { resolve } from 'node:path';
import { expect, it } from 'vitest';
import { convertSvgPage } from 'ooxml-core/pdf/write';
import { parseVsdx, type VisioShape } from 'ooxml-core/visio';
import { demoDocument } from 'ooxml-core/visio/ui';
import { exportPageSvg, writePageSvg, type SvgExportResult } from './export-svg';
import { roundCoordinates } from './round-coordinates';
import { shortenTransforms } from './share-attributes';

const fixtures = resolve(process.cwd(), '../core/visio/__fixtures__');
const names = readdirSync(fixtures).filter((name) =>
	/^(line|text|fill|shadow|arrow|group|theme|shared-gradients).*-native\.vsdx$/.test(name),
);

const pdf = ({ svg, width, height }: SvgExportResult) => {
	const root = new DOMParser().parseFromString(svg, 'image/svg+xml').documentElement;
	// The short page has them already.
	shortenTransforms(root);
	roundCoordinates(root as unknown as SVGElement, root.querySelector(':scope > g')!);
	const { page, fallback, degraded } = convertSvgPage(root, width, height, new Map());
	return { content: page?.content, fallback, degraded };
};

it('covers drawings of every kind', () => expect(names.length).toBeGreaterThan(20));

it.each(names)(
	'gives the same PDF as the page with every attribute in its place: %s',
	async (name) => {
		const model = await parseVsdx(new Uint8Array(readFileSync(resolve(fixtures, name))));
		const short = exportPageSvg(model, 0),
			full = writePageSvg(model, 0, {});
		expect(short.byteLength).toBeLessThanOrEqual(full.byteLength);
		expect(pdf(short)).toEqual(pdf(full));
	},
);

it('gives the same PDF for a shape in as many groups as a page may nest', () => {
	const model = structuredClone(demoDocument);
	const page = model.pages[0]!;
	const source = page.shapes.find((shape) => shape.geometry.length)!;
	const text = { ...source.text, plainText: '', runs: [] };
	const box = (id: string): VisioShape => ({
		...structuredClone(source),
		id,
		text: structuredClone(text),
		style: { ...source.style, fill: '#ff0000' },
	});
	let nested = box('inner');
	for (let depth = 0; depth < 64; depth++)
		nested = { ...box(`group-${depth}`), kind: 'group', geometry: [], children: [nested] };
	page.shapes = [nested, box('beside'), box('beside-2')];
	const short = exportPageSvg(model, 0);
	expect(short.svg.match(/fill="#ff0000"/g)).toHaveLength(1);
	expect(pdf(short)).toEqual(pdf(writePageSvg(model, 0)));
	expect(pdf(short).content!.match(/1 0 0 rg/g)).toHaveLength(3);
});
