/**
 * The cards look in the Word, Excel and Visio editors: opt-in, so every value the look sets must
 * fall back to the default look's own value where the look is off.
 */
import { describe, expect, it } from 'vitest';
import findBar from './chrome/find-bar.css?raw';
import statusBar from './chrome/status-bar.css?raw';
import titleBar from './chrome/title-bar.css?raw';
import commentsPane from './comments/comments-pane.css?raw';
import { editorStyleText as word } from './docx/styles/index';
import { CARDS_LAYOUT_PROPERTIES, CARDS_LOOK_CSS, CARDS_LOOK_PROPERTIES } from './look';
import addInPane from './ribbon/add-in-pane.css?raw';
import gallery from './ribbon/gallery.css?raw';
import ribbonGroup from './ribbon/ribbon-group.css?raw';
import ribbonTabs from './ribbon/ribbon-tabs.css?raw';
import smartArtPane from './smartart/smartart-text-pane.css?raw';
import { viewerStyles as visio } from './visio/styles';
import { editorStyleText as excel } from './xlsx/theme/styles';

const EDITORS = [
	['Word', word, '--_dve-look-', '.dve-canvas'],
	['Excel', excel, '--_xve-look-', '.xve-grid-host'],
	['Visio', visio, '--_vv-look-', '.canvas-area'],
] as const;

/** The declaration around each read of `name` that has no fallback. */
function readsWithoutFallback(css: string, name: string): string[] {
	return [...css.matchAll(new RegExp(`[^;{]*var\\(\\s*${name}[\\w-]*\\s*\\)[^;}]*`, 'g'))].map(
		([declaration]) => declaration.trim(),
	);
}

describe.each(EDITORS)('the cards look in %s', (_editor, css, prefix, canvas) => {
	it('falls back to the default value wherever it reads the look', () => {
		// The exception is the empty switch, which makes the editor's own card colours.
		const bare = readsWithoutFallback(css, '--_office-look-');
		expect(bare.length).toBeGreaterThan(0);
		for (const declaration of bare)
			expect(declaration).toMatch(
				new RegExp(`${prefix}(card|workspace):\\s*var\\(--_office-look-cards\\)`),
			);
		expect(readsWithoutFallback(css, prefix)).toEqual([]);
	});

	it('names its card colours apart from the theme aliases', () => {
		for (const name of ['card', 'workspace'])
			expect(css.split(new RegExp(`${prefix}${name}:`)).length - 1, name).toBe(1);
	});

	it('draws the edge of the drawing surface without taking a pixel from it', () => {
		const start = css.indexOf(`${canvas} {`);
		const rule = css.slice(start, css.indexOf('}', start));
		expect(rule).toContain('box-shadow: var(--_office-look-canvas-shadow, none)');
		expect(rule).toContain('outline: var(--_office-look-canvas-outline, none)');
		expect(rule).not.toMatch(/\bborder:/);
	});

	it('reads only properties that the look declares', () => {
		const known = new Set(
			[...CARDS_LOOK_CSS.matchAll(/(--_office-look-[\w-]+):/g)].map((m) => m[1]),
		);
		for (const [name] of css.matchAll(/--_office-look-[\w-]+/g))
			expect(known, name).toContain(name);
	});
});

describe('the layout of the cards', () => {
	it('is off below 768px and keeps an edge in forced colours', () => {
		const [shape, wide, forced] = CARDS_LOOK_CSS.split('@media');
		for (const name of Object.keys(CARDS_LAYOUT_PROPERTIES)) {
			expect(shape).not.toContain(`${name}:`);
			expect(wide).toContain(`${name}:`);
		}
		for (const name of Object.keys(CARDS_LOOK_PROPERTIES)) expect(shape).toContain(`${name}:`);
		expect(wide).toContain('(min-width: 768px)');
		expect(forced).toContain('(forced-colors: active)');
		expect(forced).toContain('--_office-look-card-edge: 1px solid CanvasText');
		expect(forced).toContain('--_office-look-canvas-outline: 1px solid CanvasText');
	});

	it('keeps a comments pane without a card of its own flat', () => {
		expect(readsWithoutFallback(commentsPane, '--_office-look-')).toEqual([
			'--_card: var(--_office-look-cards) var(--office-background)',
		]);
	});

	it.each([
		['find bar', findBar],
		['status bar', statusBar],
		['title bar', titleBar],
		['add-in pane', addInPane],
		['gallery', gallery],
		['ribbon group', ribbonGroup],
		['ribbon tabs', ribbonTabs],
		['SmartArt text pane', smartArtPane],
	])('leaves the shared %s at its default outside the look', (_name, css) => {
		expect(css).toContain('--_office-look-');
		for (const declaration of readsWithoutFallback(css, '--_office-look-'))
			expect(declaration).toMatch(/^--_[\w-]+:\s*var\(--_office-look-cards\) /);
	});
});
