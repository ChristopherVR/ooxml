import { describe, expect, it } from 'vitest';

import { writeDiagramDirection } from './direction';

const NS =
	'xmlns:dgm="http://schemas.openxmlformats.org/drawingml/2006/diagram" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"';
const DOC =
	'<dgm:pt modelId="{D}" type="doc"><dgm:prSet loTypeId="urn:layout/x"/><dgm:spPr/></dgm:pt>';
const NODE = '<dgm:pt modelId="{N}"><dgm:prSet/><dgm:spPr/></dgm:pt>';
const data = (points: string, cxns = '') =>
	`<dgm:dataModel ${NS}><dgm:ptLst>${points}</dgm:ptLst>${cxns}<dgm:bg/><dgm:whole/></dgm:dataModel>`;
const LAYOUT = `<dgm:layoutDef ${NS} uniqueId="urn:layout/x"><dgm:title val=""/><dgm:layoutNode name="linear"/></dgm:layoutDef>`;

let next = 0;
const ids = () => `{ID${next++}}`;

describe('writeDiagramDirection', () => {
	it('sets and clears val="rev" on the root presentation point, in schema order', () => {
		const root =
			'<dgm:pt modelId="{R}" type="pres"><dgm:prSet presAssocID="{D}" presName="diagram" presStyleCnt="0"><dgm:presLayoutVars><dgm:chPref val="1"/><dgm:resizeHandles val="exact"/></dgm:presLayoutVars></dgm:prSet><dgm:spPr/></dgm:pt>';
		const child =
			'<dgm:pt modelId="{C}" type="pres"><dgm:prSet presAssocID="{D}" presName="inner"><dgm:presLayoutVars><dgm:dir/></dgm:presLayoutVars></dgm:prSet><dgm:spPr/></dgm:pt>';
		const xml = data(
			`${DOC}${NODE}${child}${root}`,
			'<dgm:cxnLst><dgm:cxn modelId="{X}" type="presParOf" srcId="{R}" destId="{C}" srcOrd="0" destOrd="0"/></dgm:cxnLst>',
		);
		const rev = writeDiagramDirection(xml, 'rev');
		expect(rev).toContain(
			'presName="diagram" presStyleCnt="0"><dgm:presLayoutVars><dgm:chPref val="1"/><dgm:dir val="rev"/><dgm:resizeHandles val="exact"/>',
		);
		// The point placed under the root by presParOf is not the root.
		expect(rev).toContain('presName="inner"><dgm:presLayoutVars><dgm:dir/>');
		const norm = writeDiagramDirection(rev, 'norm');
		expect(norm).toContain('<dgm:chPref val="1"/><dgm:dir/><dgm:resizeHandles val="exact"/>');
		expect(norm).not.toContain('val="rev"');
	});

	it('never writes to a stand-in root, which PowerPoint drops', () => {
		const standIn =
			'<dgm:pt modelId="{S}" type="pres"><dgm:prSet presAssocID="{D}" presName="relayout"/><dgm:spPr/></dgm:pt>';
		const own =
			'<dgm:pt modelId="{R}" type="pres"><dgm:prSet presAssocID="{D}" presName="diagram"/><dgm:spPr/></dgm:pt>';
		for (const points of [standIn, standIn + own]) {
			const out = writeDiagramDirection(data(`${DOC}${points}`), 'rev', { createModelId: ids });
			expect(out).toMatch(/presName="diagram"[^>]*><dgm:presLayoutVars><dgm:dir val="rev"/u);
			expect(out).toContain('presName="relayout"/>');
			expect(out.match(/presName="diagram"/gu)).toHaveLength(1);
		}
	});

	it('creates presLayoutVars ahead of the point style when the root point has none', () => {
		const root =
			'<dgm:pt modelId="{R}" type="pres"><dgm:prSet presAssocID="{D}" presName="diagram"><dgm:style/></dgm:prSet><dgm:spPr/></dgm:pt>';
		expect(writeDiagramDirection(data(`${DOC}${root}`), 'rev')).toContain(
			'presName="diagram"><dgm:presLayoutVars><dgm:dir val="rev"/></dgm:presLayoutVars><dgm:style/>',
		);
	});

	it('creates the root presentation point and its presOf connection when the part lacks them', () => {
		const nodePres =
			'<dgm:pt modelId="{P}" type="pres"><dgm:prSet presAssocID="{N}" presName="node"/><dgm:spPr/></dgm:pt>';
		next = 0;
		const out = writeDiagramDirection(data(`${DOC}${NODE}${nodePres}`), 'rev', {
			layoutXml: LAYOUT,
			createModelId: ids,
		});
		expect(out).toContain(
			'<dgm:pt modelId="{ID0}" type="pres"><dgm:prSet presAssocID="{D}" presName="linear" presStyleCnt="0"><dgm:presLayoutVars><dgm:dir val="rev"/></dgm:presLayoutVars></dgm:prSet><dgm:spPr/></dgm:pt><dgm:pt modelId="{P}"',
		);
		expect(out).toContain(
			'</dgm:ptLst><dgm:cxnLst><dgm:cxn modelId="{ID1}" type="presOf" srcId="{D}" destId="{ID0}" srcOrd="0" destOrd="0" presId="urn:layout/x"/></dgm:cxnLst><dgm:bg/>',
		);
	});

	it('names a created root point "diagram" without a layout part and throws without a document point', () => {
		expect(writeDiagramDirection(data(DOC), 'norm', { createModelId: ids })).toContain(
			'presName="diagram" presStyleCnt="0"><dgm:presLayoutVars><dgm:dir/></dgm:presLayoutVars>',
		);
		expect(() => writeDiagramDirection(data(NODE), 'rev')).toThrow(/document point/);
	});
});
