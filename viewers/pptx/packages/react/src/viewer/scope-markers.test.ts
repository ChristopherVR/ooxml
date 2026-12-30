/**
 * The stylesheet's Tailwind preflight matches only inside `[data-pptx-viewer]`,
 * `[data-pptx-viewport]` and `[data-pptx-scope]`, and an outermost marked
 * element takes the page's base text. On a shared shadow-DOM control
 * (`pptx-ui-context-menu`, `pptx-ui-options-dialog`, ...) that text would beat
 * the control's own `:host` typography, so a marker always goes on an ordinary
 * element around the control.
 */
import { readFileSync } from 'node:fs';
import path from 'node:path';

import { describe, expect, it } from 'vitest';

import { findPageOverlays, pageOverlaysIn } from '../../../../scripts/page-overlays.mjs';
import {
	findScopedCustomElements,
	scopedCustomElementsIn,
} from '../../../../scripts/scope-marker-tags.mjs';

describe('react overlays', () => {
	it('mount every overlay inside the viewer root, which names the display language', () => {
		// Outside it a dialog would lose `data-office-language`, and with it the fonts of
		// Japanese, Korean and Chinese (`CJK_UI_FONTS` in ooxml-ui).
		expect(pageOverlaysIn(path.resolve(import.meta.dirname, '..'))).toStrictEqual([]);
	});

	it('are found when they are mounted on the page', () => {
		expect(
			findPageOverlays('createPortal(<Panel t={t} />, document.body); doc.body.append(menu);'),
		).toStrictEqual(['menu', 'document.body']);
		expect(
			findPageOverlays('/* document.body.append(x) */ createPortal(<A />, tile)'),
		).toStrictEqual([]);
	});
});

describe('react scope markers', () => {
	it.each(['SlidesPaneSidebar.tsx', 'SlideThumbnail.tsx'])(
		'are on the root of %s, which a host can render on its own',
		(file) => {
			// Without one its utilities would read the theme colours of the page.
			const source = readFileSync(path.join(import.meta.dirname, 'components', file), 'utf8');
			expect(source).toContain("data-pptx-scope=''");
		},
	);

	it('never sit on a custom element', () => {
		const src = path.resolve(import.meta.dirname, '..');
		expect(scopedCustomElementsIn(src, ['.tsx', '.ts'])).toStrictEqual([]);
	});

	it('are found on a custom element in JSX', () => {
		expect(
			findScopedCustomElements("<pptx-ui-context-menu ref={ref} data-pptx-scope='' />"),
		).toHaveLength(1);
		expect(
			findScopedCustomElements('<office-ui-dialog data-pptx-viewer="">x</office-ui-dialog>'),
		).toHaveLength(1);
		expect(
			findScopedCustomElements(
				"<div data-pptx-scope='' style={{ display: 'contents' }}><pptx-ui-context-menu ref={ref} /></div>",
			),
		).toStrictEqual([]);
		// A selector in an attribute value is not a marker.
		expect(
			findScopedCustomElements("<pptx-ui-x data-target={el.closest('[data-pptx-viewport]')} />"),
		).toStrictEqual([]);
	});
});
