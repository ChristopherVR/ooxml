import {
	plainCssColor,
	quotedFontName,
} from '../../../../ui/src/pptx/render/notes/notes-print-css';
import { withoutScriptPolicy } from '../../../../ui/src/pptx/export/print-window';
import { resolveOnlineVideoEmbed } from '../../../../ui/src/pptx/render/online-video';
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
			// The two values the notes print builder writes into its `.notes-text { ... }` rule
			// (buildNotesPrintHtml itself pulls in the notes editor, which this suite cannot resolve).
			const family = quotedFontName('X;}body{background:url(https://tracker.test/p)}') ?? '';
			const color = plainCssColor('red;}body{background:url(https://tracker.test/c)}') ?? '';
			const rule = `.notes-text { font-family:${family}, Arial; color:${color} }`;
			return {
				// Outside the quoted font name, no url() and no extra rule remains.
				strayUrl: /url\(/u.test(rule.replace(/"[^"]*"/gu, '""')),
				quoted: family.startsWith('"') && family.endsWith('"'),
				digitWord: quotedFontName('Source Sans 3'),
			};
		},
		expected: { strayUrl: false, quoted: true, digitWord: '"Source Sans 3"' },
	},
	{
		name: 'a print window document carries a no-script policy before any content',
		limits: { ms: 1000, heapMb: 64 },
		run() {
			const probe = (doc: string) => {
				const out = withoutScriptPolicy(doc);
				const meta = out.indexOf("script-src 'none'");
				return {
					policy: meta >= 0,
					beforeBody: meta >= 0 && (out.indexOf('<body') < 0 || meta < out.indexOf('<body')),
					beforeContent: meta >= 0 && (out.indexOf('<script') < 0 || meta < out.indexOf('<script')),
				};
			};
			return [
				probe(
					'<!doctype html><html><head><title>t</title></head><body><script>x()</script></body></html>',
				),
				probe('<p>fragment</p><script>x()</script>'),
				probe('<!doctype html>'),
			];
		},
		expected: [
			{ policy: true, beforeBody: true, beforeContent: true },
			{ policy: true, beforeBody: true, beforeContent: true },
			{ policy: true, beforeBody: true, beforeContent: true },
		],
	},
	// The policy's anchor regular expressions (`/<head(?:\s[^>]*)?>/` and the `<html` one) rescanned
	// the rest of the document from every unclosed `<head` or `<html`: quadratic time.
	{
		name: 'placing the no-script policy takes linear time in unclosed head and html tags',
		limits: { ms: 1000, heapMb: 64 },
		run() {
			const out = withoutScriptPolicy('<head\t'.repeat(15_000) + '<html\t'.repeat(15_000));
			return { policyFirst: out.startsWith('<meta http-equiv="Content-Security-Policy"') };
		},
		expected: { policyFirst: true },
	},
	{
		name: 'an online video id cannot move the embed to another page of the host',
		limits: { ms: 1000, heapMb: 64 },
		run() {
			return [
				'https://www.youtube.com/watch?v=..%2Faccount',
				'https://www.youtube.com/watch?v=a%3Fautoplay%3D1',
				'https://www.youtube.com/watch?v=a%23frag',
				'https://www.youtube.com/shorts/%2e%2e',
			].map((url) => resolveOnlineVideoEmbed(url, true));
		},
		expected: [undefined, undefined, undefined, undefined],
	},
];
