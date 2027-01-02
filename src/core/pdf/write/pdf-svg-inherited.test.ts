import { expect, it } from 'vitest';
import { convertSvgPage, parseSvgMarkup } from './index';

const content = async (body: string) => {
	const svg = `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 2 2">${body}</svg>`;
	return convertSvgPage((await parseSvgMarkup(svg))!, 2, 2, new Map()).page!.content;
};
const PAINT =
	'fill="#ff0000" fill-opacity="0.5" fill-rule="evenodd" stroke="#0000ff" stroke-width="0.1" stroke-opacity="0.8" stroke-linejoin="miter" stroke-miterlimit="2" stroke-linecap="square" stroke-dasharray="0.2 0.1" stroke-dashoffset="0.05"';
const path = (attributes: string) => `<path ${attributes} d="M0 0H1V1H0Z"/>`;

it('paints a shape by what the groups around it say', async () => {
	const own = await content(`<g>${path(PAINT)}</g>`);
	expect(own).toContain('B*');
	expect(await content(`<g ${PAINT}>${path('')}</g>`)).toBe(own);
	expect(
		await content(
			`<g fill="#00ff00" ${PAINT.replace('fill="#ff0000" ', '')}>${path('fill="#ff0000"')}</g>`,
		),
	).toBe(own);
});

it('finds the paint around a deeply nested shape, and stops somewhere', async () => {
	const nested = (depth: number) =>
		content(`<g fill="#ff0000">${'<g>'.repeat(depth)}${path('')}${'</g>'.repeat(depth)}</g>`);
	expect(await nested(80)).toContain('1 0 0 rg');
	expect(await nested(400)).toContain('0 0 0 rg');
});
