import { afterEach, expect, it, vi } from 'vitest';
import { lookOutsidePaper } from './outside-paper';

const markup = `
	<div class="toolbar"><office-ui-button command="cut" id="a"></office-ui-button></div>
	<div class="body">
		<office-ui-menu-button data-menu="fill" id="b"></office-ui-menu-button>
		<div class="viewport" command="canvas">
			<button data-action="before" id="c"></button>
			<svg class="paper"><g command="drawn"><text class="mark" data-check="drawn">x</text></g></svg>
			<button data-action="after" id="d"></button>
		</div>
		<button data-action="last" id="e"></button>
	</div>
	<office-ui-pane command="cut" id="f"></office-ui-pane>`;

function mount() {
	const host = document.createElement('div');
	const root = host.attachShadow({ mode: 'open' });
	root.innerHTML = markup;
	document.body.append(host);
	const viewport = root.querySelector('.viewport')!;
	return { root, viewport, paper: root.querySelector('.paper')! };
}
afterEach(() => {
	vi.restoreAllMocks();
	document.body.replaceChildren();
});

it('finds the same controls, the first of the root', () => {
	const { root, viewport } = mount();
	const selectors = [
		'[command="cut"]',
		'office-ui-pane',
		'[data-menu="fill"], office-ui-pane',
		'office-ui-pane, [data-action="last"]',
		'[command="canvas"]',
		'[data-action]',
		'[data-action="after"]',
		'.toolbar [command]',
		'[command="nowhere"]',
		'.mark',
		'svg.paper',
		'[data-action="last"], .mark',
	];
	const before = selectors.map((selector) => root.querySelector(selector));
	lookOutsidePaper(root, viewport);
	expect(selectors.map((selector) => root.querySelector(selector))).toEqual(before);
	expect(before.map((node) => node?.id || node?.getAttribute('class'))).toEqual([
		'a',
		'f',
		'b',
		'e',
		'viewport',
		'c',
		'd',
		'a',
		undefined,
		'mark',
		'paper',
		'mark',
	]);
});

it('does not search the drawn page for a control that is not there', () => {
	const { root, viewport, paper } = mount();
	const native = vi.spyOn(root, 'querySelector');
	const drawn = vi.spyOn(paper, 'querySelector');
	lookOutsidePaper(root, viewport);
	expect(root.querySelector('[command="nowhere"]')).toBeNull();
	expect(native).not.toHaveBeenCalled();
	expect(drawn).not.toHaveBeenCalled();
	// A page that is drawn again is passed over as well.
	const next = paper.cloneNode(true) as Element;
	paper.replaceWith(next);
	const again = vi.spyOn(next, 'querySelector');
	expect(root.querySelector('[command="nowhere"]')).toBeNull();
	expect(again).not.toHaveBeenCalled();
	expect(root.querySelector('.mark')).toBe(next.querySelector('.mark'));
});
