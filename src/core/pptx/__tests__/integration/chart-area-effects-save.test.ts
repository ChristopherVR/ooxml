/**
 * A save keeps every effect of a chart area: those the panes show, the place of a scaled shadow, and
 * those that nothing here edits. Also for a model from before the place was read.
 */
import { readFileSync } from 'node:fs';
import { join } from 'node:path';

import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';

import { PptxHandler } from '../../core/PptxHandler';
import type { PptxChartData, PptxElement } from '../../core/types';

const DECK = join(
	__dirname,
	'../../converter/__fixtures__/object-effects/shapes-groups-tables.pptx',
);
const PART = 'ppt/charts/chart1.xml';
const INNER =
	'<a:innerShdw blurRad="63500" dist="50800" dir="2700000"><a:prstClr val="black"/></a:innerShdw>';
const outer = (blur: number) =>
	`<a:outerShdw blurRad="${blur}" dist="12700" dir="8100000" sx="120000" sy="-23000" kx="800400" algn="br" rotWithShape="1"><a:schemeClr val="accent2"><a:alpha val="20000"/></a:schemeClr></a:outerShdw>`;
const REFLECTION = '<a:reflection stA="50000" endPos="40000" sy="-100000"/>';
const LIST = /<a:effectLst>.*?<\/a:effectLst>/gu;

async function source(): Promise<ArrayBuffer> {
	const zip = await JSZip.loadAsync(readFileSync(DECK));
	const xml = (await zip.file(PART)!.async('string')).replace(LIST, '');
	const at = xml.lastIndexOf('</c:spPr>');
	zip.file(
		PART,
		`${xml.slice(0, at)}<a:effectLst>${INNER}${outer(76200)}${REFLECTION}</a:effectLst>${xml.slice(at)}`,
	);
	return zip.generateAsync({ type: 'arraybuffer' });
}

const all = (elements: readonly PptxElement[]): PptxElement[] =>
	elements.flatMap((element) => [
		element,
		...('children' in element ? all(element.children ?? []) : []),
	]);

/** The effect lists of the chart part after `edit` and a save. */
async function saved(edit: (chart: PptxChartData) => void): Promise<string[]> {
	const handler = new PptxHandler();
	const { slides } = await handler.load(await source());
	const chart = slides
		.flatMap((slide) => all(slide.elements))
		.flatMap((element) =>
			element.type === 'chart' && element.chartData ? [element.chartData] : [],
		)
		.find(({ chartPartPath }) => chartPartPath === PART);
	edit(chart!);
	const zip = await JSZip.loadAsync(await handler.save(slides));
	return [...(await zip.file(PART)!.async('string')).matchAll(LIST)].map(([list]) => list);
}

const withShadow = (chart: PptxChartData, change: object): void => {
	const area = chart.elementFormats!.chartArea!;
	area.effects = { ...area.effects, shadow: { ...area.effects!.shadow!, ...change } };
};
const list = (blur = 76200, more = '') =>
	`<a:effectLst>${INNER}${outer(blur)}${REFLECTION}${more}</a:effectLst>`;

describe('effects of a chart area', () => {
	it('stay as they are when something else changes', async () => {
		await expect(
			saved((chart) => {
				chart.series[0]!.values[0] = 99;
			}),
		).resolves.toStrictEqual([list()]);
	});

	it('change one at a time', async () => {
		await expect(saved((chart) => withShadow(chart, { blur: 9 }))).resolves.toStrictEqual([
			list(114300),
		]);
		await expect(
			saved((chart) => {
				const area = chart.elementFormats!.chartArea!;
				area.effects = { ...area.effects, softEdge: 3 };
			}),
		).resolves.toStrictEqual([list(76200, '<a:softEdge rad="38100"/>')]);
	});

	it('keep their place when the model does not know it', async () => {
		await expect(
			saved((chart) => {
				withShadow(chart, {
					scaleX: undefined,
					scaleY: undefined,
					skewX: undefined,
					skewY: undefined,
					alignment: undefined,
				});
				delete chart.elementFormats!.chartArea!.moreEffects;
				chart.series[0]!.values[0] = 99;
			}),
		).resolves.toStrictEqual([list()]);
	});
});
