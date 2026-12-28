import { expect, it } from 'vitest';
import { markEditedText } from './edited-text';
import { viewerStyles } from './styles';
import { canvasAndRibbonStyles } from './styles/index';

it('marks what shows the edited text again, and only that', () => {
	document.body.innerHTML = `<svg class="paper"><g>
		<g id="other" data-glow=""></g>
		<g id="group">
			<g id="group-reflection" data-reflection=""></g>
			<g id="group-glow" data-glow=""></g>
			<g>
				<g id="beside" data-reflection=""></g>
				<g id="shape"><g id="own" data-reflection=""></g></g>
				<g id="after" data-glow=""></g>
			</g>
		</g>
		<g id="later" data-reflection=""></g>
	</g></svg>`;
	const shape = document.querySelector('#shape')!;
	const marked = () => [...document.querySelectorAll('[data-edited-copy]')].map((node) => node.id);
	markEditedText(shape, true);
	expect(shape.hasAttribute('data-editing-text')).toBe(true);
	expect(marked()).toEqual(['other', 'group-reflection', 'group-glow']);
	markEditedText(shape, false);
	expect(shape.hasAttribute('data-editing-text')).toBe(false);
	expect(marked()).toEqual([]);
	markEditedText(null, true);
	document.body.replaceChildren();
});

it('leaves no rule that searches the drawing for each node drawn', () => {
	const css = `${viewerStyles}\n${canvasAndRibbonStyles}`;
	expect(css).toContain('.paper [data-glow][data-edited-copy] use');
	expect(css.match(/[^{}]*\.paper[^{},]*:has\([^{}]*/)?.[0]).toBeUndefined();
});
