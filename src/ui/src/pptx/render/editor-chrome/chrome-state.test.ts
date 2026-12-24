// @vitest-environment happy-dom
import { afterEach, describe, expect, it } from 'vitest';

import { observeEditorChromeState } from './chrome-state';
import { EDITOR_CHROME_CSS } from './index';

const stops: Array<() => void> = [];
afterEach(() => {
	for (const stop of stops.splice(0)) stop();
	document.body.replaceChildren();
});

const flush = () => new Promise((resolve) => setTimeout(resolve, 0));

function mount(html: string) {
	const host = document.createElement('div');
	host.dataset.pptxEditorChrome = '';
	const style = document.createElement('style');
	style.textContent = EDITOR_CHROME_CSS;
	host.innerHTML = html;
	host.prepend(style);
	document.body.append(host);
	stops.push(observeEditorChromeState(style));
	const rules = [...style.sheet!.cssRules]
		.filter((rule): rule is CSSMediaRule => rule instanceof CSSMediaRule)
		.filter((rule) => rule.conditionText === '(min-width: 768px)')
		.flatMap((rule) => [...rule.cssRules] as CSSStyleRule[]);
	/** The last declared `display` of the wide-screen rules that match `el`. */
	const display = (el: Element | null): string | undefined =>
		rules
			.filter((rule) => !rule.selectorText.includes('::') && el?.matches(rule.selectorText))
			.map((rule) => rule.style.getPropertyValue('display'))
			.filter(Boolean)
			.at(-1);
	const $ = (selector: string) => host.querySelector<HTMLElement>(selector)!;
	return { host, $, display };
}

const SHELL = `<div data-pptx-chrome="ribbon"><div data-pptx-chrome="ribbon-content"></div></div>
<div data-pptx-chrome="body">
	<aside data-pptx-chrome="slides"></aside>
	<main id="stage"><div data-pptx-viewport><div id="slide"></div></div></main>
	<div role="separator" id="sep"></div>
	<div data-pptx-chrome="inspector" id="inspector"></div>
</div>`;

describe('editor chrome state attributes', () => {
	it('names the stage host and the inspector, with no pane open', () => {
		const { $ } = mount(SHELL);
		expect($('#stage').getAttribute('data-pptx-viewport-host')).toBe('true');
		expect($('#inspector').getAttribute('data-pptx-body-slot')).toBe('inspector');
		expect($('#sep').getAttribute('data-pptx-body-slot')).toBe('inspector-separator');
		expect($('[data-pptx-chrome="body"]').hasAttribute('data-pptx-task-pane')).toBe(false);
	});

	it('names the last region while no status bar follows it', async () => {
		const { host, $ } = mount(SHELL);
		const last = () =>
			host.querySelector('[data-pptx-last-region]')?.getAttribute('data-pptx-chrome');
		expect(last()).toBe('body');
		$('[data-pptx-chrome="body"]').insertAdjacentHTML(
			'afterend',
			'<div data-pptx-chrome="notes"></div>',
		);
		await flush();
		expect(last()).toBe('notes');
		host.append(document.createElement('pptx-ui-status-bar'));
		await flush();
		expect(last()).toBeUndefined();
	});

	it('names the field rows of the side pane as they come and go', async () => {
		const { $ } = mount(SHELL);
		$('#inspector').innerHTML = '<div><label id="size"><span>Size</span><input></label></div>';
		await flush();
		expect($('#size').getAttribute('data-pptx-field-row')).toBe('field');
		$('#size input').remove();
		await flush();
		expect($('#size').hasAttribute('data-pptx-field-row')).toBe(false);
	});

	it('hides the inspector and its splitter while a task pane is open, and restores them', async () => {
		const { $, display } = mount(SHELL);
		expect(display($('#inspector'))).toBeUndefined();
		const wrapper = document.createElement('section');
		wrapper.innerHTML = '<div><div id="comments"></div></div>';
		$('[data-pptx-chrome="body"]').append(wrapper);
		// Bindings mark the comments surface after mounting it (`attachCommentsTaskPane`).
		$('#comments').dataset.pptxCommentsPanel = 'true';
		await flush();
		expect($('[data-pptx-chrome="body"]').getAttribute('data-pptx-task-pane')).toBe('open');
		expect(wrapper.getAttribute('data-pptx-body-slot')).toBe('pane comments');
		expect(display($('#inspector'))).toBe('none');
		expect(display($('#sep'))).toBe('none');
		wrapper.remove();
		await flush();
		expect($('[data-pptx-chrome="body"]').hasAttribute('data-pptx-task-pane')).toBe(false);
		expect(display($('#inspector'))).toBeUndefined();
	});

	it('shows the Selection Pane in place of the comments pane', async () => {
		const { $, display } = mount(SHELL);
		const body = $('[data-pptx-chrome="body"]');
		body.insertAdjacentHTML(
			'beforeend',
			'<div id="c"><div data-pptx-comments-panel></div></div><div id="s"><div data-pptx-selection-pane></div></div>',
		);
		await flush();
		expect(body.getAttribute('data-pptx-task-pane')).toBe('open selection');
		expect(display($('#c'))).toBe('none');
		expect(display($('#s'))).toBeUndefined();
	});

	it('gives an add-in pane docked in the body the rail', async () => {
		const { $, display } = mount(SHELL);
		const body = $('[data-pptx-chrome="body"]');
		body.insertAdjacentHTML(
			'beforeend',
			'<div id="c" data-pptx-comments-panel></div><office-ui-add-in-pane></office-ui-add-in-pane>',
		);
		await flush();
		expect(body.getAttribute('data-pptx-task-pane')).toBe('open add-in');
		expect(display($('#c'))).toBe('none');
		expect(display($('office-ui-add-in-pane'))).toBeUndefined();
	});

	it('marks ribbon state: an add-in tab, the Home layout and arrange wrappers', async () => {
		const { $ } = mount(SHELL);
		$('[data-pptx-chrome="ribbon-content"]').innerHTML =
			'<div data-ribbon-group="home.font"></div><div id="arrange"><div data-pptx-chrome="arrange-controls"></div></div>';
		$('[data-pptx-chrome="ribbon"]').insertAdjacentHTML(
			'afterbegin',
			'<pptx-ui-ribbon-tabs></pptx-ui-ribbon-tabs>',
		);
		await flush();
		expect($('[data-pptx-chrome="ribbon-content"]').hasAttribute('data-pptx-ribbon-home')).toBe(
			true,
		);
		expect($('#arrange').hasAttribute('data-pptx-arrange-host')).toBe(true);
		expect($('[data-pptx-chrome="ribbon"]').hasAttribute('data-pptx-manifest-tab-active')).toBe(
			false,
		);
		$('pptx-ui-ribbon-tabs').toggleAttribute('data-manifest-tab-active', true);
		await flush();
		expect($('[data-pptx-chrome="ribbon"]').hasAttribute('data-pptx-manifest-tab-active')).toBe(
			true,
		);
	});

	it('stacks every contextual Arrange group three to a column, however a binding nests it', async () => {
		const { $, host } = mount(SHELL);
		const wide = [...(host.querySelector('style')!.sheet!.cssRules as Iterable<CSSRule>)]
			.filter((rule): rule is CSSMediaRule => rule instanceof CSSMediaRule)
			.filter((rule) => rule.conditionText.includes('(min-width: 901px)'))
			.flatMap((rule) => [...rule.cssRules] as CSSStyleRule[]);
		const flattened = (el: Element) =>
			wide.some(
				(rule) =>
					el.matches(rule.selectorText) && rule.style.getPropertyValue('display') === 'contents',
			);
		// React wraps the strips in a host div, vanilla in its row, Svelte not at all.
		$('[data-pptx-chrome="ribbon-content"]').innerHTML = `
			<div data-ribbon-group="pictureFormat.arrange"><div id="host"><div data-pptx-chrome="arrange-controls"
				><pptx-ui-ribbon-home-arrange-align></pptx-ui-ribbon-home-arrange-align></div></div
				><pptx-ui-picture-ribbon></pptx-ui-picture-ribbon></div>
			<div data-ribbon-group="shapeFormat.arrange"><div class="row" data-pptx-chrome="arrange-controls"></div></div>
			<div data-ribbon-group="smartArtFormat.arrange"><pptx-ui-ribbon-home-arrange-order></pptx-ui-ribbon-home-arrange-order></div>
			<div data-ribbon-group="tableLayout.merge"></div>`;
		await flush();
		for (const tab of ['pictureFormat', 'shapeFormat', 'smartArtFormat']) {
			expect($(`[data-ribbon-group="${tab}.arrange"]`).hasAttribute('data-stack-small')).toBe(true);
		}
		// A group without the arrange strips keeps its own layout.
		expect($('[data-ribbon-group="tableLayout.merge"]').hasAttribute('data-stack-small')).toBe(
			false,
		);
		for (const selector of [
			'#host',
			'#host [data-pptx-chrome="arrange-controls"]',
			'pptx-ui-ribbon-home-arrange-align',
			'pptx-ui-picture-ribbon',
			'.row[data-pptx-chrome="arrange-controls"]',
			'pptx-ui-ribbon-home-arrange-order',
		]) {
			expect(flattened($(selector)), selector).toBe(true);
		}
	});

	it('removes every attribute it wrote when stopped', () => {
		const { host } = mount(SHELL);
		stops.pop()!();
		expect(
			host.querySelector('[data-pptx-viewport-host], [data-pptx-body-slot], [data-pptx-task-pane]'),
		).toBeNull();
	});

	it('leaves the stylesheet free of :has(), which restyled the editor on every slide switch', () => {
		expect(EDITOR_CHROME_CSS).not.toContain(':has(');
	});
});
