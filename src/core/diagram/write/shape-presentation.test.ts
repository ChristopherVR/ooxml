import { describe, expect, it } from 'vitest';

import { withShapePresentations } from './shape-presentation';

const point = (id: string, owner: string, role: string, label = '') =>
	`<dgm:pt modelId="${id}" type="pres"><dgm:prSet presAssocID="${owner}" presName="${role}"${label && ` presStyleLbl="${label}"`}/></dgm:pt>`;
/** Two nodes: `a` with a container, a background and a text point, `b` with none. */
const model = (presentations: string) =>
	`<dgm:dataModel xmlns:dgm="http://schemas.openxmlformats.org/drawingml/2006/diagram"><dgm:ptLst><dgm:pt modelId="doc" type="doc"/><dgm:pt modelId="a"/><dgm:pt modelId="sa" type="sibTrans"/><dgm:pt modelId="b"/><dgm:pt modelId="sb" type="sibTrans"/>${presentations}</dgm:ptLst><dgm:cxnLst><dgm:cxn modelId="cb" srcId="doc" destId="b" srcOrd="1" sibTransId="sb"/><dgm:cxn modelId="ca" srcId="doc" destId="a" srcOrd="0" sibTransId="sa"/></dgm:cxnLst></dgm:dataModel>`;
const saved = model(
	point('root', 'a', 'hierRoot1') +
		point('back', 'a', 'background', 'node0') +
		point('text', 'a', 'text', 'fgAcc0'),
);
const ids = () => {
	let next = 0;
	return () => `new-${++next}`;
};

describe('withShapePresentations', () => {
	it('binds the shapes of a node to the points of their layout nodes', () => {
		const shapes = [
			{ id: 'sa-1', pointId: 'a', role: 'background' },
			{ id: 'sa-interp-a', pointId: 'a', role: 'text', nodeId: 'a' },
		];
		const bound = withShapePresentations(saved, shapes, ids());
		expect(bound).toEqual({ dataXml: saved, ids: ['back', 'text'] });
	});

	it('keeps the point a shape read from the file has, and never gives one out twice', () => {
		const shapes = [{ id: 'x', nodeId: 'a' }, { id: 'back' }, { id: 'back' }];
		const bound = withShapePresentations(saved, shapes, ids());
		expect(bound.ids).toEqual(['text', 'back', 'new-2']);
		// The third shape is one more of the same node, and shows none of its text.
		expect(bound.dataXml).toContain(
			'<dgm:pt modelId="new-2" type="pres"><dgm:prSet presAssocID="a"',
		);
		expect(bound.dataXml).not.toMatch(/type="presOf"[^>]*destId="new-2"/u);
	});

	/** `saved` as PowerPoint writes it: a root point with settings that holds the points of `a`. */
	const placed = saved
		.replace(
			'</dgm:ptLst>',
			'<dgm:pt modelId="top" type="pres"><dgm:prSet presAssocID="doc" presName="hierChild1"><dgm:presLayoutVars><dgm:dir val="rev"/></dgm:presLayoutVars></dgm:prSet></dgm:pt></dgm:ptLst>',
		)
		.replace(
			'</dgm:cxnLst>',
			'<dgm:cxn modelId="p1" type="presParOf" srcId="top" destId="root" srcOrd="0"/><dgm:cxn modelId="p2" type="presParOf" srcId="root" destId="back" srcOrd="0"/><dgm:cxn modelId="p3" type="presParOf" srcId="root" destId="text" srcOrd="1"/><dgm:cxn modelId="p4" type="presOf" srcId="b" destId="text" srcOrd="0"/></dgm:cxnLst>',
		);
	const text = { id: 's', pointId: 'a', role: 'text', nodeId: 'a' };

	it('puts a new point in the tree, under a root that makes PowerPoint build the tree anew', () => {
		const shapes = [text, { id: 'n', pointId: 'b', role: 'background', styleLabel: 'node0' }];
		const { dataXml, ids: bound } = withShapePresentations(placed, shapes, ids());
		const standIn =
			/modelId="([^"]+)" type="pres"><dgm:prSet presAssocID="doc" presName="relayout"/u;
		const root = standIn.exec(dataXml)![1]!;
		const placedUnder = /type="presParOf" srcId="([^"]+)" destId="([^"]+)" srcOrd="(\d+)"/gu;
		const links = [...dataXml.matchAll(placedUnder)].map(([, ...link]) => link);
		expect(links).toContainEqual([root, 'root', '0']);
		expect(links).toContainEqual([root, bound[1], '1']);
		// The layout's own root keeps the direction, and nothing hangs under it.
		expect(dataXml).toContain('presName="hierChild1"><dgm:presLayoutVars><dgm:dir val="rev"/>');
		expect(dataXml).not.toContain('srcId="top"');
		// The next save finds the root it made.
		const again = withShapePresentations(dataXml, shapes, ids(), [], true);
		expect(again).toEqual({ dataXml, ids: bound });
	});

	it('lets the tree be built anew when the nodes moved, and only then', () => {
		expect(withShapePresentations(placed, [text], ids()).dataXml).not.toContain('relayout');
		expect(withShapePresentations(placed, [text], ids(), [], true).dataXml).toContain('relayout');
	});

	it('takes the words of a node that moved away off the point, and ties those it shows to it', () => {
		// `b` was under `a` when its words were shown there; it is beside it now.
		const { dataXml } = withShapePresentations(placed, [text], ids());
		expect(dataXml).not.toContain('type="presOf" srcId="b"');
		const child = placed.replace('srcId="doc" destId="b"', 'srcId="a" destId="b"');
		expect(withShapePresentations(child, [text], ids()).dataXml).toContain(
			'type="presOf" srcId="b" destId="text"',
		);
		const tile = { id: 't', pointId: 'doc', role: 'tile1', textOf: 'b', styleLabel: 'node1' };
		const tiled = withShapePresentations(placed, [tile], ids());
		expect(tiled.dataXml).toMatch(
			new RegExp(`type="presOf" srcId="b" destId="${tiled.ids[0]}"`, 'u'),
		);
	});

	it('takes over the point another layout left, and never one of a container', () => {
		const shapes = ['title', 'body', 'more'].map((role) => ({
			id: `s-${role}`,
			pointId: 'a',
			role,
			nodeId: 'a',
			styleLabel: 'lt1',
		}));
		const bound = withShapePresentations(saved, shapes, ids());
		expect(bound.ids).toEqual(['back', 'text', 'new-3']);
		expect(bound.dataXml).toContain(
			'<dgm:pt modelId="back" type="pres"><dgm:prSet presAssocID="a" presName="title" presStyleLbl="lt1"/>',
		);
		expect(bound.dataXml).toMatch(/type="presOf" srcId="a" destId="new-3"/u);
	});

	it('gives the arrows between nodes the transitions of the nodes they follow', () => {
		const arrows = [
			{ id: 'first' },
			{ id: 'second', pointId: 'b#sibTrans', role: 'arrow' },
			{ id: 'third' },
			{ id: 'frame', pointId: '__doc__', role: 'frame' },
		];
		const { dataXml, ids: bound } = withShapePresentations(saved, arrows, ids());
		const owners = bound.map(
			(id) =>
				new RegExp(`modelId="${id}" type="pres"><dgm:prSet presAssocID="(\\w+)"`, 'u').exec(
					dataXml,
				)![1],
		);
		expect(owners).toEqual(['sa', 'sb', 'sb', 'doc']);
		expect(new Set(bound).size).toBe(4);
		expect(dataXml).not.toContain('srcId="doc" destId="new');
	});

	it('leaves the points of the connector lines alone', () => {
		const shapes = [{ id: 's', pointId: 'a', role: 'text', nodeId: 'a' }];
		expect(withShapePresentations(saved, shapes, ids(), ['text', undefined]).ids).toEqual(['back']);
		expect(withShapePresentations('<x/>', shapes, ids())).toEqual({
			dataXml: '<x/>',
			ids: [undefined],
		});
	});
});
