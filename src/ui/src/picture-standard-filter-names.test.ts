import type { DrawingColor, DrawingStandardPictureEffect } from 'ooxml-core/drawingml';
import { describe, expect, it } from 'vitest';

import { standardPictureFilter } from './picture-standard-filter';

// A scheme colour name read from a picture effect is looked up in the theme
// colours; a name that is only a member of Object.prototype is an unknown name.
const NAMES = ['constructor', '__proto__', 'toString', 'valueOf', 'hasOwnProperty'];
const scheme = { accent1: '#112233', accent2: '#445566' };
const named = (value: string): DrawingColor => ({ kind: 'scheme', value, transforms: [] });
const duotone = (first: string): DrawingStandardPictureEffect => ({
	kind: 'standard',
	name: 'duotone',
	colors: [named(first), named('accent2')],
});
const describeNodes = (effect: DrawingStandardPictureEffect) => {
	const { nodes, unapplied } = standardPictureFilter(document, effect, scheme);
	return { unapplied, markup: nodes.map((node) => node.outerHTML) };
};

describe('picture effect scheme colour names', () => {
	it('still resolves a real scheme colour', () => {
		expect(describeNodes(duotone('accent1')).unapplied).toBeUndefined();
	});
	for (const name of NAMES) {
		it(`reads ${name} like an unknown scheme colour`, () => {
			expect(describeNodes(duotone(name))).toEqual(describeNodes(duotone('notAName')));
		});
	}
});
