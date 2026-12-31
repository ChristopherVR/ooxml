/**
 * The words and number formats of an outline chart.
 *
 * @module outline/chart-text
 */
import type { OutlineChart } from '../../../automation/outline-slide';

function decimalsOf(values: readonly number[], unit: number): number {
	const shown = values.map((value) => Math.abs(value / unit));
	const whole = shown.every((value) => Math.abs(value - Math.round(value)) < 1e-9);
	if (whole) return 0;
	return unit === 1 && shown.some((value) => Math.abs(value * 10 - Math.round(value * 10)) > 1e-6)
		? 2
		: 1;
}

/** Divisor and number format of each scale. A comma after the digits divides by a thousand. */
const SCALES = { ones: [1, ''], thousands: [1e3, ',"K"'], millions: [1e6, ',,"M"'] } as const;

/** The number format code of a chart's values. */
export function chartNumberFormat(chart: OutlineChart): string {
	const values = chart.series.flatMap((series) => [...series.values]);
	const [unit, suffix] = SCALES[chart.scale ?? 'ones'];
	const fraction = chart.format === 'fraction';
	const decimals = decimalsOf(values, fraction ? 0.01 : unit);
	const digits = `${fraction ? '0' : '#,##0'}${decimals ? `.${'0'.repeat(decimals)}` : ''}`;
	const scaled = `${digits}${suffix}`;
	if (fraction) return `${digits}%`;
	if (chart.format === 'percent') return `${digits}"%"`;
	if (chart.format !== 'currency') return scaled;
	const symbol = (chart.currency ?? '$').replaceAll('"', '');
	const unitText = `"${/\p{L}$/u.test(symbol) ? `${symbol}\u00A0` : symbol}"`;
	return `${unitText}${scaled};-${unitText}${scaled}`;
}

/** What a screen reader says in place of the chart. */
export function chartAltText(chart: OutlineChart, title: string): string {
	const { categories, series } = chart;
	const names = series.map((s) => s.name).join(', ');
	const first = series[0]!;
	const data =
		series.length === 1 && categories.length <= 12
			? categories.map((category, i) => `${category} ${first.values[i]}`).join(', ')
			: `${categories.length} categories from ${categories[0]} to ${categories.at(-1)}`;
	return `${chart.stacked ? 'Stacked ' : ''}${chart.type} chart: ${title}. ${names}: ${data}.`.replace(
		/^./u,
		(letter) => letter.toUpperCase(),
	);
}
