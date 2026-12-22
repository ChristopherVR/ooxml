// @vitest-environment jsdom
import { describe, expect, it } from 'vitest';
import { renderDomSpec } from './render-dom-spec';

describe('renderDomSpec', () => {
	it('draws a spec and refuses one that is an attribute value', () => {
		const label = ['b', 'x'];
		expect(renderDomSpec({ attrs: { label } }, ['span', 'x']).dom.outerHTML).toBe('<span>x</span>');
		expect(() => renderDomSpec({ attrs: { label } }, ['span', label])).toThrow(RangeError);
	});
});
