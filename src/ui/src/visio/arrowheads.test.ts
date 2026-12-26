import { describe, expect, it } from 'vitest';
import { createHash } from 'node:crypto';
import { readFile } from 'node:fs/promises';
import { resolve } from 'node:path';
import { parseVsdx } from 'ooxml-core/visio';
import { demoDocument } from 'ooxml-core/visio/ui';
import { renderPage } from './render-svg';
import { exportPageSvg } from './export-svg';

// A closed path is not set back; its glyphs keep the native size and meet where it starts.
function scene(path = 'M 0 0 L 1 0 L 1 1 Z') {
	const model = structuredClone(demoDocument);
	const shape = model.pages[0]!.shapes[1]!;
	shape.geometry = [{ path, fill: false, stroke: true }];
	shape.style.startArrow = shape.style.endArrow = 5;
	model.pages[0]!.shapes = [shape];
	return { model, shape };
}

// Native measured cubic base. Coordinate and setback equality are checked by the native
// filled-arrow matrix tests.
function checkConcaveMarker(marker: Element) {
	const glyph = marker.querySelector('path')!;
	expect(glyph.getAttribute('stroke')).toBe('none');
	expect(glyph.getAttribute('d')!.match(/[A-Z]/g)).toEqual(['M', 'L', 'L', 'C']);
	expect(Number(marker.getAttribute('refX'))).toBeLessThanOrEqual(0);
	expect(marker.getAttribute('orient')).toBe('auto-start-reverse');
}

describe('code-5 concave arrows', () => {
	it.each(['M 0 0 L 1 0 L 1 1', 'M 0 0 Q 0 1 1 1', 'M 0 0 L -1 1 L -2 1', 'M 0 0 L 1 -1 L 2 -1'])(
		'sets the native glyph back on the routed or curved path %s',
		(path) => {
			const { model } = scene(path);
			const result = renderPage(model, model.pages[0]!);
			const line = result.svg.querySelector('[data-shape-id="c1"] path')!;
			expect(line.getAttribute('d')).not.toBe(path);
			const markers = [...result.svg.querySelectorAll('marker')];
			expect(markers).toHaveLength(2);
			markers.forEach(checkConcaveMarker);
			for (const marker of markers) {
				expect(marker.querySelector('path')!.getAttribute('stroke')).toBe('none');
				expect(Number(marker.getAttribute('refX'))).toBeLessThan(0);
			}
			expect(result.warnings.some((w) => /arrowhead/i.test(w))).toBe(false);
			result.dispose();
		},
	);
	it('keeps both ends of a closed path at the native size', () => {
		const { model } = scene();
		const result = renderPage(model, model.pages[0]!);
		const line = result.svg.querySelector('[data-shape-id="c1"] path')!;
		expect(line.getAttribute('d')).toBe('M 0 0 L 1 0 L 1 1 L 0 0');
		const markers = [...result.svg.querySelectorAll('marker')];
		expect(markers).toHaveLength(2);
		markers.forEach(checkConcaveMarker);
		for (const [i, side] of ['start', 'end'].entries())
			expect(line.getAttribute(`marker-${side}`)).toBe(`url(#${markers[i]!.id})`);
		expect(result.warnings.some((w) => /arrowhead/i.test(w))).toBe(false);
		result.dispose();
	});
	it.each([
		['a line without extent', 'M 0 0 L 0 0', false],
		['a section that can be filled', 'M 0 0 L 1 0 L 1 1', true],
	])('draws no arrowhead on %s', (_, path, fill) => {
		const { model, shape } = scene(path);
		shape.geometry[0]!.fill = fill;
		const result = renderPage(model, model.pages[0]!);
		expect(result.svg.querySelectorAll('marker')).toHaveLength(0);
		result.dispose();
	});
	it.each([2, 4, 5, 6, 13])('keeps the size of style %s where the ends overlap', (code) => {
		const glyphs = ['M 0 0 L 2 0', 'M 0 0 L 0.08 0'].map((path) => {
			const { model, shape } = scene(path);
			shape.style.startArrow = shape.style.endArrow = code;
			const result = renderPage(model, model.pages[0]!);
			const drawn = [...result.svg.querySelectorAll('marker path')].map((g) => g.getAttribute('d'));
			result.dispose();
			return drawn;
		});
		expect(glyphs[1]).toHaveLength(2);
		expect(glyphs[1]).toEqual(glyphs[0]);
	});
	it.each([0, 0.35, 1])('uses safe paint and opacity %s once on the glyph', (opacity) => {
		const { model, shape } = scene();
		shape.style.lineColor = 'url(https://invalid.example/paint)';
		shape.style.lineOpacity = opacity;
		const result = renderPage(model, model.pages[0]!);
		for (const glyph of result.svg.querySelectorAll('marker path')) {
			expect(glyph.getAttribute('fill')).toBe('#273c46');
			expect(glyph.getAttribute('stroke')).toBe('none');
			expect(glyph.getAttribute('opacity')).toBe(String(opacity));
			expect(glyph.parentElement!.hasAttribute('opacity')).toBe(false);
		}
		result.dispose();
	});
	it.each(['NoLine', 'transparent-pattern'])('suppresses code 5 for %s', (mode) => {
		const { model, shape } = scene();
		if (mode === 'NoLine') shape.geometry[0]!.stroke = false;
		else shape.style.linePattern = 0;
		const result = renderPage(model, model.pages[0]!);
		expect(result.svg.querySelectorAll('marker,[marker-start],[marker-end]')).toHaveLength(0);
		result.dispose();
	});
	it.each([46, 254])('keeps unsupported code %s explicit', (code) => {
		const { model, shape } = scene();
		shape.style.startArrow = 0;
		shape.style.endArrow = code;
		const result = renderPage(model, model.pages[0]!);
		expect(result.svg.querySelectorAll('marker')).toHaveLength(0);
		expect(result.warnings).toContain(`Arrowhead style ${code} is not rendered in this build.`);
		result.dispose();
	});
	it.each([
		[13, 'filled'],
		[14, 'outline'],
		[12, 'open'],
		[45, 'open'],
	] as const)('draws built-in style %s (%s) without a notice', (code, kind) => {
		const { model, shape } = scene('M 0 0 L 2 0');
		shape.style.startArrow = 0;
		shape.style.endArrow = code;
		const result = renderPage(model, model.pages[0]!);
		const glyph = result.svg.querySelector('marker path')!;
		expect(glyph).not.toBeNull();
		expect(result.warnings).not.toContain(`Arrowhead style ${code} is not rendered in this build.`);
		if (kind === 'filled') {
			expect(glyph.getAttribute('fill')).not.toBe('none');
			expect(glyph.getAttribute('stroke')).toBe('none');
		} else {
			expect(glyph.getAttribute('fill')).toBe('none');
			expect(glyph.getAttribute('stroke')).not.toBe('none');
		}
		// A set-back glyph trims the line so it does not run through the arrowhead.
		const line = result.svg.querySelector('[marker-end]')!.getAttribute('d')!;
		if (kind !== 'open') expect(line).not.toMatch(/L 2 0\s*$/);
		result.dispose();
	});
	it.each([0, 2, 6])('bounds size %s and exports inert local references', (size) => {
		const { model, shape } = scene();
		shape.style.startArrowSize = shape.style.endArrowSize = size;
		const result = exportPageSvg(model, 0);
		const xml = new DOMParser().parseFromString(result.svg, 'image/svg+xml');
		expect(xml.querySelector('parsererror,script,foreignObject')).toBeNull();
		for (const marker of xml.querySelectorAll('marker')) {
			checkConcaveMarker(marker);
			expect(marker.getAttribute('markerUnits')).toBe('userSpaceOnUse');
		}
		expect(xml.querySelectorAll('[marker-start],[marker-end]')).toHaveLength(1);
	});
});

const corpus = process.env.VISIO_ARROW_CORPUS_DIR;
describe.skipIf(!corpus)('hash-pinned real code-5 arrow corpus', () => {
	it('renders eight saved ends on 60973 page ID 0, without redistributing the source', async () => {
		const bytes = await readFile(resolve(corpus!, '60973.vsdx'));
		expect(createHash('sha256').update(bytes).digest('hex')).toBe(
			'c61ca252ea251262f81b18fb0e461c50797bf4b148b2c01448792447ada51f03',
		);
		const model = await parseVsdx(bytes),
			page = model.pages.find((p) => p.id === '0')!;
		const result = renderPage(model, page);
		for (const id of ['3', '7', '8', '10']) {
			const shape = page.shapes.find((s) => s.id === id)!;
			expect([shape.style.startArrow, shape.style.endArrow]).toEqual([5, 5]);
			expect(shape.geometry[0]).toMatchObject({ fill: false, stroke: true });
			const group = result.svg.querySelector(`[data-shape-id="${id}"]`)!;
			expect(group.getAttribute('transform')).toBe(`matrix(${shape.transform.join(' ')})`);
			const path = group.querySelector('path')!;
			for (const side of ['start', 'end'])
				expect(path.getAttribute(`marker-${side}`)).toMatch(/^url\(#visio-arrow-\d+\)$/);
		}
		expect(result.svg.querySelectorAll('marker')).toHaveLength(8);
		result.svg.querySelectorAll('marker').forEach(checkConcaveMarker);
		result.dispose();
		const exported = exportPageSvg(model, model.pages.indexOf(page));
		const xml = new DOMParser().parseFromString(exported.svg, 'image/svg+xml');
		expect(xml.querySelectorAll('marker')).toHaveLength(8);
		expect(xml.querySelectorAll('[marker-start],[marker-end]')).toHaveLength(4);
		expect(xml.querySelector('parsererror,script,foreignObject')).toBeNull();
	}, 30_000);
});
