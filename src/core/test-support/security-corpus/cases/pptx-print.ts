import {
	plainCssColor,
	quotedFontName,
} from '../../../../ui/src/pptx/render/notes/notes-print-css';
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
	{
		name: 'a notes font name or colour cannot close the print rule and load a url',
		limits: { ms: 1000, heapMb: 64 },
		run() {
			// The two values the notes print builder writes into its `.notes-text { ... }` rule.
			const family = quotedFontName('X;}body{background:url(https://tracker.test/p)}') ?? '';
			const color = plainCssColor('red;}body{background:url(https://tracker.test/c)}') ?? '';
			const rule = `.notes-text { font-family:${family}, Arial; color:${color} }`;
			return {
				// Outside the quoted font name, no url() and no extra rule remains.
				strayUrl: /url\(/u.test(rule.replace(/"[^"]*"/gu, '""')),
				quoted: family.startsWith('"') && family.endsWith('"'),
			};
		},
		expected: { strayUrl: false, quoted: true },
	},
];
