// @vitest-environment jsdom
import { afterEach, expect, it } from 'vitest';

import { EDITOR_CHROME_CSS } from './index';

afterEach(() => {
	document.head.replaceChildren();
	document.body.replaceChildren();
});

/** The button of a list gallery and the Line Spacing drop-down. */
const LIST_BUTTON_WIDTH = 28;
const LINE_SPACING_WIDTH = 28;

it('keeps the first Paragraph row within the width of the group', () => {
	// The rules are for a wide window, which jsdom has no layout to tell: read them unconditionally.
	const style = document.createElement('style');
	style.textContent = EDITOR_CHROME_CSS;
	document.head.append(style);
	const css = [...style.sheet!.cssRules]
		.flatMap((rule) =>
			rule instanceof CSSMediaRule && rule.conditionText === '(min-width: 768px)'
				? [...rule.cssRules]
				: [],
		)
		.map((rule) => rule.cssText);
	style.textContent = css.join('\n');
	const lists = ['bullets', 'numbering'];
	const ids = ['decreaseIndent', 'increaseIndent', 'convertToSmartArt'];
	document.body.innerHTML = `<div data-pptx-editor-chrome><div data-pptx-chrome="ribbon-content">
		<div data-ribbon-group="home.paragraph"><div data-pptx-chrome="paragraph-controls">
			${lists.map((id) => `<div data-ribbon-control="home.paragraph.${id}"><pptx-ui-ribbon-gallery><button class="trigger"></button></pptx-ui-ribbon-gallery></div>`).join('')}
			${ids.map((id) => `<button data-ribbon-control="home.paragraph.${id}"></button>`).join('')}
		</div></div></div></div>`;
	const row = document.querySelector('[data-pptx-chrome="paragraph-controls"]')!;
	// Another file may have defined the gallery element, which then draws a trigger of its own.
	const measured = [
		...[...row.querySelectorAll('pptx-ui-ribbon-gallery')].map((gallery) =>
			gallery.querySelector('.trigger')!,
		),
		...row.querySelectorAll(':scope > button'),
	];
	const buttons = measured.map((button) => {
		const { width, minWidth } = getComputedStyle(button);
		expect(minWidth).toBe(width);
		return Number.parseFloat(width);
	});
	expect(buttons).toHaveLength(lists.length + ids.length);
	const used = buttons.reduce(
		(sum, width) => sum + width,
		2 * LIST_BUTTON_WIDTH + LINE_SPACING_WIDTH,
	);
	expect(used).toBeLessThanOrEqual(Number.parseFloat(getComputedStyle(row).width));
});
