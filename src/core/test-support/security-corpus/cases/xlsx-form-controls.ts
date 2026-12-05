import { controlPreviewSvg } from '../../../xlsx/layout/control-preview';
import type { FormControlObject } from '../../../xlsx/model';
import { movedControlsFragments } from '../../../xlsx/write/form-control-anchor';
import type { SecurityCase } from '../case';

const anchor = {
	from: { col: 1, row: 1, colOffset: 0, rowOffset: 0 },
	to: { col: 2, row: 2, colOffset: 0, rowOffset: 0 },
};

export const cases: readonly SecurityCase[] = [
	{
		name: 'an ActiveX preview prints no markup from a non-string name, link or size',
		limits: { ms: 1000, heapMb: 64 },
		run() {
			const shifting = { toString: () => '"/><p>x</p><image href="' };
			const control = { name: shifting } as unknown as FormControlObject;
			const svg = Reflect.apply(controlPreviewSvg, undefined, [
				control,
				shifting,
				'1" onload="x',
				2,
			]) as string;
			return {
				markup: /<p|onload=/u.test(svg),
				label: /aria-label="([^"]*)"/u.exec(svg)?.[1],
				width: /<svg[^>]*\swidth="([^"]*)"/u.exec(svg)?.[1],
			};
		},
		expected: { markup: false, label: 'ActiveX control', width: '1' },
	},
	{
		name: 'moving a control rewrites a fragment of unclosed anchor markers in linear time',
		limits: { ms: 500, heapMb: 64 },
		run() {
			const control = { shapeId: 1, moved: true, anchor } as unknown as FormControlObject;
			const body = '<to>' + '<to>a'.repeat(60_000);
			const fragment = `<control shapeId="1">${body}</control>`;
			const [out] = movedControlsFragments([fragment], [control]);
			return { unchanged: out === fragment };
		},
		expected: { unchanged: true },
	},
];
