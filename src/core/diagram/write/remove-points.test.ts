import { describe, expect, it } from 'vitest';

import { withoutDeletedDiagramNodes, withoutDiagramPresentation } from './remove-points';

const pt = (id: string, type = '', owner = '') =>
	`<dgm:pt modelId="${id}"${type && ` type="${type}"`}>${owner && `<dgm:prSet presAssocID="${owner}"/>`}</dgm:pt>`;
const cxn = (id: string, type: string, from: string, to: string, order = 0, extra = '') =>
	`<dgm:cxn modelId="${id}"${type && ` type="${type}"`} srcId="${from}" destId="${to}" srcOrd="${order}"${extra}/>`;
/** doc > a > b, each presented by a container and, for `a`, a text box. */
const model = (points = '', edges = '') =>
	`<dgm:dataModel xmlns:dgm="http://schemas.openxmlformats.org/drawingml/2006/diagram"><dgm:ptLst>${
		pt('doc', 'doc') +
		pt('a') +
		pt('ap', 'parTrans') +
		pt('as', 'sibTrans') +
		pt('b') +
		pt('bp', 'parTrans') +
		pt('top', 'pres', 'doc') +
		pt('aRoot', 'pres', 'a') +
		pt('aText', 'pres', 'a') +
		pt('aLine', 'pres', 'ap') +
		pt('bRoot', 'pres', 'b') +
		points
	}</dgm:ptLst><dgm:cxnLst>${
		cxn('ca', '', 'doc', 'a', 0, ' parTransId="ap" sibTransId="as"') +
		cxn('cb', '', 'a', 'b', 0, ' parTransId="bp"') +
		cxn('p1', 'presOf', 'a', 'aText') +
		cxn('p2', 'presParOf', 'top', 'aRoot') +
		cxn('p3', 'presParOf', 'aRoot', 'aText') +
		cxn('p4', 'presParOf', 'aRoot', 'bRoot', 1) +
		edges
	}</dgm:cxnLst></dgm:dataModel>`;
const ids = (xml: string) => [...xml.matchAll(/modelId="(\w+)"/gu)].map((match) => match[1]);

describe('withoutDeletedDiagramNodes', () => {
	it('returns the part itself while every node stays', () => {
		const xml = model();
		expect(withoutDeletedDiagramNodes(xml, new Set(['a', 'b']))).toBe(xml);
	});

	it('finds a node whose id has spaces around it, as the readers do', () => {
		const xml = model().replaceAll('"b"', '" b "');
		expect(withoutDeletedDiagramNodes(xml, new Set(['a', 'b']))).toBe(xml);
	});

	it('takes the points and edges of the node, and keeps those of its child', () => {
		const xml = withoutDeletedDiagramNodes(model(), new Set(['b']));
		// `cb` still names `a`: the caller hangs `b` under its new parent.
		expect(ids(xml)).toEqual(['doc', 'b', 'bp', 'top', 'bRoot', 'cb', 'p4']);
		expect(xml).toContain('type="presParOf" srcId="top" destId="bRoot" srcOrd="1"');
	});

	it('keeps what something else refers to and what it does not know', () => {
		const xml = withoutDeletedDiagramNodes(
			model(
				pt('odd', 'future', 'a') + pt('c'),
				cxn('u', 'unknownRelationship', 'odd', 'aText') +
					cxn('cc', '', 'doc', 'c', 1, ' parTransId="ap"'),
			),
			new Set(['b', 'c']),
		);
		expect(ids(xml)).toEqual(expect.arrayContaining(['odd', 'aText', 'u', 'ap', 'aLine']));
		expect(ids(xml)).not.toContain('a');
		expect(ids(xml)).not.toContain('as');
		expect(ids(xml)).not.toContain('aRoot');
	});
});

describe('withoutDiagramPresentation', () => {
	it('drops the points and edges of a layout, and keeps the nodes and their transitions', () => {
		const xml = withoutDiagramPresentation(model());
		expect(ids(xml)).toEqual(['doc', 'a', 'ap', 'as', 'b', 'bp', 'ca', 'cb']);
	});

	it('keeps a point an unknown connection names', () => {
		const xml = withoutDiagramPresentation(
			model(pt('odd', 'future'), cxn('u', 'unknownRelationship', 'odd', 'aText')),
		);
		expect(ids(xml)).toEqual(expect.arrayContaining(['odd', 'aText', 'u']));
		expect(ids(xml)).not.toContain('aRoot');
	});
});
