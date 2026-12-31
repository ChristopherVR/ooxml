import { readdirSync, readFileSync } from 'node:fs';
import { resolve } from 'node:path';
import { expect, it } from 'vitest';
import { convertSvgPage } from 'ooxml-core/pdf/write';
import { parseVsdx } from 'ooxml-core/visio';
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
