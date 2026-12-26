import { describe, expect, it } from 'vitest';
import { parseChartSpace } from '../parse-space';
import { renderChartSpaceSvg } from './render-space';

const title = (text: string, body: string, layout = '') =>
	`<c:title><c:tx><c:rich><a:bodyPr ${body}/><a:p><a:r><a:t>${text}</a:t></a:r></a:p></c:rich></c:tx>${layout}</c:title>`;
const labels = (body: string) =>
	`<c:txPr><a:bodyPr ${body}/><a:p><a:pPr><a:defRPr/></a:pPr></a:p></c:txPr>`;

interface Parts {
	chart?: string;
	category?: string;
	value?: string;
	bar?: boolean;
	names?: string[];
}
const NAMES = ['North region', 'South region', 'East region'];
const source = ({ chart = '', category = '', value = '', bar, names = NAMES }: Parts) => {
	const points = (values: readonly (string | number)[]) =>
		`<c:ptCount val="${values.length}"/>${values.map((v, i) => `<c:pt idx="${i}"><c:v>${v}</c:v></c:pt>`).join('')}`;
	return `<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><c:chart>${chart}<c:plotArea><c:barChart><c:barDir val="${bar ? 'bar' : 'col'}"/><c:ser><c:idx val="0"/><c:order val="0"/><c:cat><c:strLit>${points(names)}</c:strLit></c:cat><c:val><c:numLit>${points(names.map((_, i) => (i + 1) * 1000))}</c:numLit></c:val></c:ser><c:axId val="10"/><c:axId val="20"/></c:barChart><c:catAx><c:axId val="10"/><c:scaling/><c:axPos val="${bar ? 'l' : 'b'}"/><c:crossAx val="20"/>${category}</c:catAx><c:valAx><c:axId val="20"/><c:scaling/><c:axPos val="${bar ? 'b' : 'l'}"/><c:majorGridlines/><c:crossAx val="10"/>${value}</c:valAx></c:plotArea></c:chart></c:chartSpace>`;
};
const render = (parts: Parts, word = false) =>
	renderChartSpaceSvg(parseChartSpace(source(parts)).chartSpace, {
		width: 480,
		height: 300,
		...(word ? { wordAxes: true, wordAxisTitleLayout: true } : {}),
	});

/** The plot rectangle, from its horizontal gridlines. */
function plot(svg: string) {
	const lines = [
		...svg.matchAll(/<line x1="([\d.-]+)" y1="([\d.-]+)" x2="([\d.-]+)" y2="([\d.-]+)"/gu),
	]
		.map((match) => match.slice(1).map(Number))
		.filter(([, y1, , y2]) => y1 === y2);
	const ys = lines.map((line) => line[1]!);
	return {
		left: Math.min(...lines.map((line) => line[0]!)),
		right: Math.max(...lines.map((line) => line[2]!)),
		top: Math.min(...ys),
		bottom: Math.max(...ys),
	};
}
const axisTransform = (svg: string, side: string) =>
	new RegExp(`data-chart-axis-title="${side}" transform="([^"]+)"`, 'u').exec(svg)?.[1];

describe('turned chart titles', () => {
	it('draws an explicit default angle exactly as an automatic one', () => {
		expect(
			render({
				chart: title('Sales', 'rot="0" vert="horz"'),
				value: title('Revenue', 'rot="-5400000" vert="horz"'),
				category: title('Region', 'rot="0" vert="horz"'),
			}),
		).toBe(
			render({
				chart: title('Sales', ''),
				value: title('Revenue', ''),
				category: title('Region', ''),
			}),
		);
	});

	it('draws a level value title and reserves its whole width', () => {
		const level = render({ value: title('Revenue in USD', 'rot="0" vert="horz"') });
		const turned = render({ value: title('Revenue in USD', '') });
		expect(axisTransform(level, 'l')).not.toContain('rotate');
		expect(axisTransform(turned, 'l')).toContain('rotate(-90)');
		// 14 letters of 12 pt text are wider than one line of it is high.
		expect(plot(level).left - plot(turned).left).toBeGreaterThan(50);
	});

	it.each([
		['rot="0" vert="vert"', 'rotate(90)'],
		['vert="vert270"', 'rotate(-90)'],
		['rot="-2700000"', 'rotate(-45)'],
	])('turns a value title written as %s', (body, rotation) => {
		expect(axisTransform(render({ value: title('Revenue', body) }), 'l')).toContain(rotation);
	});

	it('reserves the height of a turned category title, in Word too', () => {
		for (const word of [false, true]) {
			const level = render({ category: title('Sales region', '') }, word);
			const turned = render({ category: title('Sales region', 'rot="-5400000"') }, word);
			expect(axisTransform(turned, 'b')).toContain('rotate(-90)');
			expect(plot(level).bottom - plot(turned).bottom).toBeGreaterThan(40);
		}
	});

	it('stacks upright letters down the side', () => {
		const svg = render({ value: title('USD', 'rot="0" vert="wordArtVert"') });
		const letters = ['U', 'S', 'D'].map((letter) =>
			new RegExp(`<text x="([\\d.]+)" y="([\\d.]+)"[^>]*>${letter}</text>`, 'u')
				.exec(svg)
				?.slice(1)
				.map(Number),
		);
		expect(letters[0]![0]).toBe(letters[1]![0]);
		expect(letters[1]![0]).toBe(letters[2]![0]);
		expect(letters[0]![1]).toBeLessThan(letters[1]![1]!);
		expect(letters[1]![1]).toBeLessThan(letters[2]![1]!);
		expect(axisTransform(svg, 'l')).not.toContain('rotate');
	});

	it('turns the chart title and moves the plot below it', () => {
		const level = render({ chart: title('Quarterly', '') });
		const turned = render({ chart: title('Quarterly', 'rot="-5400000"') });
		expect(turned).toMatch(/data-chart-title-turned="true" transform="[^"]*rotate\(-90\)"/u);
		expect(plot(turned).top - plot(level).top).toBeGreaterThan(30);
	});

	it('places a turned title by hand from the corner of its turned box', () => {
		const at = (x: number) =>
			`<c:layout><c:manualLayout><c:xMode val="edge"/><c:x val="${x}"/></c:manualLayout></c:layout>`;
		const x = (value: number) =>
			Number(
				/translate\(([\d.-]+)/u.exec(
					axisTransform(render({ value: title('Revenue', 'rot="0"', at(value)) }), 'l') ?? '',
				)?.[1],
			);
		expect(x(0.5) - x(0.25)).toBeCloseTo(120, 1);
	});

	it('leaves most of a small chart to the plot under a long level title', () => {
		const svg = render({ value: title('A very long value axis title '.repeat(6), 'rot="0"') });
		const { left, right } = plot(svg);
		expect(right - left).toBeGreaterThan(480 * 0.3);
	});
});

describe('turned chart tick labels', () => {
	it('keeps labels level for an automatic or a zero angle', () => {
		const automatic = render({ category: labels('rot="-60000000" vert="horz"') });
		expect(automatic).toBe(render({ category: labels('') }));
		expect(render({ category: labels('rot="0" vert="horz"') })).toBe(automatic);
	});

	it.each([false, true])('hangs slanted category labels under their ticks (Word %s)', (word) => {
		const level = render({ category: labels('') }, word);
		const svg = render({ category: labels('rot="-2700000"') }, word);
		expect(svg.match(/data-chart-tick-label="turned"/gu)).toHaveLength(3);
		expect(svg).toMatch(/rotate\(-45\)"[^>]*><text [^>]*text-anchor="end"[^>]*>North region</u);
		expect(plot(level).bottom - plot(svg).bottom).toBeGreaterThan(20);
		const down = render({ category: labels('rot="2700000"') }, word);
		// The first tick has room for a label that reads away from it; it starts at the tick.
		expect(down).toMatch(
			/rotate\(45\)"[^>]*><text x="0" y="[\d.]+" font-size="[\d.]+"[^>]*>North/u,
		);
	});

	it('turns the labels of horizontal bars and their value axis', () => {
		const svg = render({
			bar: true,
			category: labels('rot="-5400000"'),
			value: labels('rot="0" vert="vert"'),
		});
		expect(svg).toMatch(/rotate\(-90\)"[^>]*><text [^>]*text-anchor="middle"[^>]*>North/u);
		expect(svg).toMatch(/rotate\(90\)"[^>]*><text [^>]*>1,000</u);
	});

	it('stacks the letters of vertical WordArt labels', () => {
		const svg = render({ category: labels('vert="wordArtVert"'), names: ['AB', 'CD'] });
		expect(svg.match(/data-chart-tick-label="stacked"/gu)).toHaveLength(2);
		expect(svg).toMatch(/>A<\/text><text [^>]*>B<\/text>/u);
	});

	it('shortens long labels and leaves out those that would overlap', () => {
		const names = Array.from({ length: 200 }, (_, i) => `${i} ${'long '.repeat(40)}`);
		const svg = render({ category: labels('rot="-5400000"'), names });
		const { top, bottom } = plot(svg);
		expect(bottom - top).toBeGreaterThan(300 * 0.35);
		expect(svg).toContain('…</text>');
		const drawn = svg.match(/data-chart-tick-label="turned"/gu)!.length;
		expect(drawn).toBeGreaterThan(10);
		expect(drawn).toBeLessThan(60);
	});
});
