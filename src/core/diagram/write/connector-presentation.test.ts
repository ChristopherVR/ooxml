import { describe, expect, it } from 'vitest';

import { withConnectorPresentations } from './connector-presentation';

const model = (points = '', connections = '') =>
	`<dgm:dataModel xmlns:dgm="http://schemas.openxmlformats.org/drawingml/2006/diagram"><dgm:ptLst><dgm:pt modelId="doc" type="doc"/><dgm:pt modelId="a"/><dgm:pt modelId="b"/><dgm:pt modelId="t" type="parTrans" cxnId="c"/>${points}</dgm:ptLst><dgm:cxnLst><dgm:cxn modelId="c" srcId="a" destId="b" srcOrd="0" destOrd="0" parTransId="t"/>${connections}</dgm:cxnLst></dgm:dataModel>`;
const line = { nodeId: 'b', role: 'Name10', styleLabel: 'parChTrans1D2' };
const ids = () => {
	let next = 0;
	return () => `new-${++next}`;
};

describe('withConnectorPresentations', () => {
	it('adds a presentation point of the transition and the edge to it', () => {
		const result = withConnectorPresentations(model(), [line], ids());
		expect(result.ids).toEqual(['new-1']);
		expect(result.dataXml).toMatch(
			/<dgm:pt modelId="new-1" type="pres"><dgm:prSet presAssocID="t" presName="Name10" presStyleLbl="parChTrans1D2"/u,
		);
		expect(result.dataXml).toMatch(/type="presOf" srcId="t" destId="new-1"/u);
	});

	it('reuses the point a file already has, and leaves the part as it was', () => {
		const xml = model(
			'<dgm:pt modelId="p" type="pres"><dgm:prSet presAssocID="t" presName="Name10"/></dgm:pt>',
		);
		expect(withConnectorPresentations(xml, [line], ids())).toEqual({ dataXml: xml, ids: ['p'] });
		expect(withConnectorPresentations('', [], ids())).toEqual({ dataXml: '', ids: [] });
	});

	it('renames the point of a line another branch of the layout drew before', () => {
		const point = (name: string) =>
			`<dgm:pt modelId="p" type="pres"><dgm:prSet presAssocID="t" presName="${name}" presStyleLbl="parChTrans1D2"/></dgm:pt>`;
		expect(withConnectorPresentations(model(point('Name35')), [line], ids())).toEqual({
			dataXml: model(point('Name10')),
			ids: ['p'],
		});
	});

	it('cannot bind a line whose node has no transition', () => {
		const xml = model();
		expect(withConnectorPresentations(xml, [{ ...line, nodeId: 'a' }], ids())).toEqual({
			dataXml: xml,
			ids: [undefined],
		});
	});
});
