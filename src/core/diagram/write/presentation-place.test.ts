import { describe, expect, it } from 'vitest';

import { withPlacedPresentation } from './presentation-place';

const pres = (id: string, owner: string, role: string) =>
	`<dgm:pt modelId="${id}" type="pres"><dgm:prSet presAssocID="${owner}" presName="${role}"/></dgm:pt>`;
const cxn = (id: string, type: string, source: string, dest: string, order = 0) =>
	`<dgm:cxn modelId="${id}" type="${type}" srcId="${source}" destId="${dest}" srcOrd="${order}"/>`;
const part = (points: string, edges: string) =>
	`<dgm:dataModel xmlns:dgm="http://schemas.openxmlformats.org/drawingml/2006/diagram"><dgm:ptLst><dgm:pt modelId="doc" type="doc"/><dgm:pt modelId="a"/>${pres('top', 'doc', 'Name0')}${pres('box', 'a', 'node')}${points}</dgm:ptLst><dgm:cxnLst>${cxn('ca', 'parOf', 'doc', 'a')}${cxn('p1', 'presParOf', 'top', 'box')}${edges}</dgm:cxnLst></dgm:dataModel>`;
const source = part('', '');
const drawing = (...ids: string[]) => ids.map((id) => `<dsp:sp modelId="${id}"/>`).join('');
const ids = () => {
	let next = 0;
	return () => `new-${++next}`;
};

describe('withPlacedPresentation', () => {
	it('leaves a part whose points all have a place and a shape', () => {
		expect(withPlacedPresentation(source, drawing('box'), source, ids())).toBe(source);
		// A point the file came with needs no shape: a layout has more points than shapes.
		expect(withPlacedPresentation(source, drawing(), source, ids())).toBe(source);
	});

	it('hangs the points the cache writer added, and drops one made for no shape', () => {
		const edited = part(
			`<dgm:pt modelId="b"/>${pres('made', 'b', 'node')}${pres('spare', 'b', 'node')}`,
			cxn('cb', 'parOf', 'doc', 'b', 1) +
				cxn('p2', 'presParOf', 'top', 'spare', 1) +
				cxn('o1', 'presOf', 'b', 'spare'),
		);
		const placed = withPlacedPresentation(edited, drawing('box', 'made'), source, ids());
		expect(placed).not.toContain('spare');
		expect(placed).toContain('modelId="new-1" type="pres"');
		expect(placed).toMatch(/type="presParOf" srcId="new-1" destId="box"/u);
		expect(placed).toMatch(/type="presParOf" srcId="new-1" destId="made"/u);
		expect(placed).not.toContain('srcId="top"');
	});
});
