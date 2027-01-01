import { expect, it } from 'vitest';
import { widenPictureLines } from './picture-lines';

const bytes = (markup: string) => new TextEncoder().encode(markup);
const widened = (markup: string, least: number) =>
	new TextDecoder().decode(widenPictureLines(bytes(markup), least));
const path = (attributes: string) => `<path d="M0 0L9 9" ${attributes}></path>`;

it('widens the lines that are too thin and no others', () => {
	const picture = (thin: string, plain: string) =>
		`<svg viewBox="0 0 9 9">${path(`fill="none" stroke="#000000" stroke-width="${thin}"`)}` +
		path(`fill="#ff0000" ${plain}stroke="#000000"`) +
		path('stroke="#000000" stroke-width="7"') +
		`${path('fill="#ff0000"')}${path('stroke="none" stroke-width="0.1"')}</svg>`;
	expect(widened(picture('0.3', ''), 2.5)).toBe(picture('2.5', 'stroke-width="2.5" '));
	// A line without a width is one unit wide.
	expect(widened(picture('0.3', ''), 0.8)).toBe(picture('0.8', ''));
});

it('counts how much a line is enlarged by its transform', () => {
	const line = (width: string) =>
		`<svg>${path(`stroke="#000000" stroke-width="${width}" transform="matrix(300 0 0 -300 5 6)"`)}</svg>`;
	expect(widened(line('0.01'), 2.5)).toBe(line('0.01'));
	expect(widened(line('0.001'), 2.4)).toBe(line('0.008'));
});

it('leaves a picture as it is where nothing is too thin', () => {
	const picture = bytes(`<svg>${path('stroke="#000000" stroke-width="3"')}</svg>`);
	for (const least of [2, 3, 0, Number.NaN, Infinity])
		expect(widenPictureLines(picture, least)).toBe(picture);
	expect(widenPictureLines(picture, 4)).not.toBe(picture);
	expect(widenPictureLines(picture, 2)).toBe(picture);
});

it('leaves a line that is a pixel wide at every size', () => {
	const picture = bytes(
		`<svg>${path('stroke="#000000" stroke-width="1" vector-effect="non-scaling-stroke"')}</svg>`,
	);
	expect(widenPictureLines(picture, 5)).toBe(picture);
});

it('keeps the widened picture for the same bytes in another array, and not without end', () => {
	const markup = `<svg>${path('stroke="#000000" stroke-width="0.25"')}<!--${'x'.repeat(4_000_000)}--></svg>`;
	const first = widenPictureLines(bytes(markup), 4);
	expect(widenPictureLines(bytes(markup), 4)).toBe(first);
	expect(widenPictureLines(bytes(markup), 5)).not.toBe(first);
	for (let least = 6; least < 16; least++) widenPictureLines(bytes(markup), least);
	expect(widenPictureLines(bytes(markup), 4)).not.toBe(first);
});

it('does not take text for a line', () => {
	const picture = bytes('<svg><text> stroke="#000000" &lt;path stroke="#000000"&gt;</text></svg>');
	expect(widenPictureLines(picture, 5)).toBe(picture);
});

it('reads a damaged picture in one go', () => {
	for (const part of ['\ttransform="matrix((', '<a', ' stroke="x']) {
		const started = performance.now();
		const picture = bytes(`<a stroke="b" stroke-width="1"${part.repeat(50_000)}>`);
		widenPictureLines(picture, 5);
		// Milliseconds, and more than a minute if it began again at each part.
		expect(performance.now() - started).toBeLessThan(3000);
	}
});
