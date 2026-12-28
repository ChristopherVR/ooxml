import { describe, expect, it } from 'vitest';
import { patternsFitScene } from '../custom-pattern-use';
import type { VisioShape } from '../model';
import { svgPicture } from '../picture-test-fixtures';
import { VISIO_MAX_GEOMETRY, VISIO_MAX_SHAPES } from '../scene-limits';
import { demoDocument } from './demo-document';
import { assertViewableDocument } from './scene-validation';
import { visioShapeReport } from './shape-report';

/** A drawing of one page with `count` copies of a plain shape. */
function drawing(count: number, patch: (index: number) => Partial<VisioShape> = () => ({})) {
	const model = structuredClone(demoDocument);
	const page = model.pages[0]!;
	const { image: _image, ...plain } = page.shapes[0]!;
	page.shapes = Array.from({ length: count }, (_, index) => ({
		...plain,
		id: String(index + 1),
		children: [],
		...patch(index),
	}));
	model.pages = [page];
	return model;
}

describe('limits of large drawings', () => {
	it('counts an SVG picture in every place, and a shared bitmap once', () => {
		const padded = svgPicture(`<!--${' '.repeat(200 * 1024)}--><rect width="2" height="1"/>`);
		const size = { pixelWidth: 2, pixelHeight: 1 };
		const svg = { bytes: padded, mimeType: 'image/svg+xml' as const, ...size };
		expect(() => assertViewableDocument(drawing(300, () => ({ image: svg })))).not.toThrow();
		expect(() => assertViewableDocument(drawing(340, () => ({ image: svg })))).toThrow(
			'safe image limits',
		);
		const bitmap = { ...svg, mimeType: 'image/png' as const };
		// The limit is passed; the check of the bytes behind it finds that this is no PNG.
		expect(() => assertViewableDocument(drawing(340, () => ({ image: bitmap })))).toThrow(
			'do not match',
		);
	});

	it('shows 27,000 shapes of five geometry sections, and refuses more than four times the shapes', () => {
		const [section] = demoDocument.pages[0]!.shapes[0]!.geometry;
		const geometry = Array.from({ length: 5 }, () => section!);
		const symbols = drawing(27_000, () => ({ geometry }));
		expect(() => assertViewableDocument(symbols)).not.toThrow();
		symbols.pages[0]!.patternUse = {
			work: 0,
			paints: 0,
			stops: 0,
			characters: 0,
			plain: 0,
			output: 0,
		};
		expect(patternsFitScene(symbols.pages)).toBe(true);
		const many = Array.from({ length: VISIO_MAX_GEOMETRY / 100 }, () => section!);
		const full = drawing(101, (index) => ({ geometry: index < 100 ? many : [] }));
		expect(() => assertViewableDocument(full)).not.toThrow();
		full.pages[0]!.shapes[100]!.geometry = [section!];
		expect(() => assertViewableDocument(full)).toThrow('geometry limits');
	});

	it('allows long names by the number of shapes, wherever the long ones stand', () => {
		const long = (isLong: (index: number) => boolean) =>
			drawing(20_000, (index) => ({ name: isLong(index) ? 'n'.repeat(4000) : 'n' }));
		for (const isLong of [(i: number) => i < 700, (i: number) => i >= 20_000 - 700])
			expect(() => assertViewableDocument(long(isLong))).not.toThrow();
		expect(() => assertViewableDocument(long((i) => i < 1100))).toThrow('aggregate metadata');
	});

	it('stops at once at more names than any drawing may hold', () => {
		let read = 0;
		const model = drawing(VISIO_MAX_SHAPES, () => ({
			get name() {
				read++;
				return 'n'.repeat(4000);
			},
		}));
		read = 0;
		expect(() => assertViewableDocument(model)).toThrow('aggregate metadata');
		expect(read).toBeLessThan(2200);
	});

	it('reports every shape of the largest drawing', () => {
		const report = visioShapeReport(drawing(VISIO_MAX_SHAPES));
		expect(report.rows).toHaveLength(VISIO_MAX_SHAPES);
		expect(report.truncated).toBe(false);
	});
});
