// @vitest-environment happy-dom
import { afterEach, describe, expect, it } from 'vitest';

import { nameFieldRows } from './field-rows';

afterEach(() => document.body.replaceChildren());

function name(html: string): HTMLElement {
	const pane = document.createElement('div');
	pane.innerHTML = html;
	document.body.append(pane);
	nameFieldRows(pane, (element, attribute, value) => element.setAttribute(attribute, value));
	return pane;
}

const kinds = (pane: Element): (string | null)[] =>
	[...pane.querySelectorAll('[data-pptx-field-row]')].map((row) =>
		row.getAttribute('data-pptx-field-row'),
	);
const parts = (pane: Element): string[] =>
	[...pane.querySelectorAll('[data-pptx-field]')].map(
		(part) => `${part.localName}:${part.getAttribute('data-pptx-field')}`,
	);

describe('field rows of the side pane', () => {
	// One row as each binding writes it.
	it.each([
		['React', '<label class="flex flex-col"><span>Size</span><input type="number"></label>'],
		['Vue', '<label class="pptx-vue-fields-field"><span>Size</span><input type="number"></label>'],
		[
			'Angular',
			'<div class="pptx-ng-inspector__row"><label>Size</label><input type="number"></div>',
		],
		['Svelte', '<label>Size <input type="number"></label>'],
		['Vanilla', '<label class="pptxv-field"><span>Size</span><input type="number"></label>'],
	])('names a caption and its field in %s markup', (_binding, html) => {
		const pane = name(`<div id="group">${html}</div>`);
		expect(kinds(pane)).toEqual(['field']);
		expect(parts(pane)).toContain('input:control');
		expect(pane.querySelector('#group')!.hasAttribute('data-pptx-field-rows')).toBe(true);
	});

	it('names a colour well, its button and the palette under it', () => {
		const pane = name(
			`<label><span>Fill</span><div><input type="color"><button></button></div>
			<pptx-ui-color-grid></pptx-ui-color-grid></label>`,
		);
		expect(kinds(pane)).toEqual(['field']);
		expect(parts(pane)).toEqual(['span:caption', 'div:control', 'pptx-ui-color-grid:line']);
	});

	it('names several controls, a unit and a clear button after the first control', () => {
		const pane = name(
			`<div><span>Q1</span><input type="text"><input type="color"><button>x</button></div>
			<label><span>1</span><input type="range"><span>25%</span></label>`,
		);
		expect(kinds(pane)).toEqual(['field', 'field']);
		expect(parts(pane)).toEqual([
			'span:caption',
			'input:control',
			'input:more',
			'button:more',
			'span:caption',
			'input:control',
			'span:more',
		]);
	});

	it('gives two captioned fields in one element a line each', () => {
		const pane = name(
			'<div><label>X</label><input type="number"><label>Y</label><input type="number"></div>',
		);
		expect(parts(pane)).toEqual([
			'label:caption',
			'input:control',
			'label:caption',
			'input:control',
		]);
	});

	it('keeps a check box beside a field in the same row element', () => {
		const pane = name(
			`<div id="row"><label><pptx-ui-checkbox></pptx-ui-checkbox><span>Bold</span></label>
			<span>Colour</span><input type="color"></div>`,
		);
		expect(kinds(pane)).toEqual(['field', 'check']);
		expect(parts(pane)).toEqual(['label:line', 'span:caption', 'input:control']);
	});

	it('names check boxes, captioned palettes, text areas and galleries', () => {
		const pane = name(
			`<label><pptx-ui-checkbox></pptx-ui-checkbox>Glow</label>
			<div><span>Fill</span><x-grid><pptx-ui-color-grid></pptx-ui-color-grid></x-grid></div>
			<label><span>Alt text</span><textarea></textarea></label>
			<div role="group"><span>Effects</span><div><button>None</button></div></div>`,
		);
		expect(kinds(pane)).toEqual(['check', 'palette', 'block', 'block']);
	});

	it('leaves cards with a heading, tables and button groups alone', () => {
		const pane = name(
			`<div><h4>Theme</h4><pptx-ui-select></pptx-ui-select></div>
			<table><tr><td><span>A</span><input type="text"></td></tr></table>
			<div><div><span>1</span><button>x</button></div><div><input type="text"></div></div>
			<div role="group"><button>B</button><button>I</button></div>
			<p>Nothing selected</p>`,
		);
		expect(kinds(pane)).toEqual([]);
		expect(pane.querySelector('[data-pptx-field-rows]')).toBeNull();
	});
});
