import { buildPrintDocument } from '../../../../ui/src/pptx/export/svg-print';
import type { SecurityCase } from '../case';

export const cases: readonly SecurityCase[] = [
	{
		name: 'angle brackets in print font CSS stay inside the stylesheet',
		limits: { ms: 1000, heapMb: 64 },
		run() {
			const html = buildPrintDocument([], 1, 1, {
				fontFaceCss: '@font-face { font-family: "A < B < C"; src: local("A"); }',
			});
			return {
				fontRule: html.match(/@font-face [^\n]*/u)?.[0],
				styleClosers: html.match(/<\/style>/giu)?.length,
			};
		},
		expected: {
			fontRule: '@font-face { font-family: "A \\3c  B \\3c  C"; src: local("A"); }',
			styleClosers: 1,
		},
	},
];
