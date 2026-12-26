/**
 * Write a diagram's layout direction (SmartArt Design > Right to Left) into its data part.
 *
 * The direction is the `dgm:dir` presentation layout variable (ECMA-376 Part 1, 21.4: `CT_Direction`
 * in `dgm:prSet/dgm:presLayoutVars`) of the data model's root presentation point: the
 * `type="pres"` point associated with the document point that no `presParOf` connection places
 * under another. PowerPoint writes `<dgm:dir val="rev"/>` there for a reversed diagram and a bare
 * `<dgm:dir/>` (the default, `norm`) otherwise; a value in the data model overrides the layout
 * definition's `dgm:varLst` default.
 *
 * A data part without that point (a generated or inserted diagram) gets one: a presentation point
 * named after the layout's root `dgm:layoutNode`, with the `presOf` connection from the document
 * point that PowerPoint writes. No `presParOf` connections are guessed for the rest of the
 * presentation tree.
 */
import { createOfficeGuid } from '../../crypto/uuid';
import {
	NS,
	buildXml,
	elements,
	parseXml,
	type XmlDocument,
	type XmlElement,
} from '../../xml/index';
import { STAND_IN_ROOT } from './presentation-tree';

const DGM = NS.dgm;

/** `CT_LayoutVariablePropertySet` children that follow `dgm:dir` in schema order. */
const AFTER_DIR = new Set(['hierBranch', 'animOne', 'animLvl', 'resizeHandles']);

export type DiagramLayoutDirection = 'norm' | 'rev';

export interface DiagramDirectionOptions {
	/** The layout definition part: names a created root presentation point. */
	layoutXml?: string | undefined;
	/** Mints the model ids of a created point and connection; a braced upper-case GUID by default. */
	createModelId?: () => string;
}

const child = (parent: XmlElement, local: string): XmlElement | undefined =>
	elements(parent).find((el) => el.localName === local && el.namespaceURI === DGM);

/** The `name` of the layout definition's root `dgm:layoutNode`, `diagram` when unknown. */
function rootLayoutNodeName(layoutXml: string | undefined): string {
	if (!layoutXml) return 'diagram';
	const layoutDef = parseXml(layoutXml, { label: 'diagram layout' }).documentElement as XmlElement;
	return child(layoutDef, 'layoutNode')?.getAttribute('name') ?? 'diagram';
}

/** The first child of `parent` named `local`, created (before `before`, else appended) if missing. */
function ensureChild(
	doc: XmlDocument,
	parent: XmlElement,
	local: string,
	before: (el: XmlElement) => boolean,
): XmlElement {
	const existing = child(parent, local);
	if (existing) return existing;
	const created = doc.createElementNS(DGM, `dgm:${local}`);
	parent.insertBefore(created, elements(parent).find(before) ?? null);
	return created;
}

/** The root presentation point, created with its `presOf` connection when the part has none. */
function rootPresentationPoint(
	doc: XmlDocument,
	model: XmlElement,
	ptLst: XmlElement,
	options: DiagramDirectionOptions,
): XmlElement {
	const points = elements(ptLst).filter((el) => el.localName === 'pt');
	const docPoint = points.find((pt) => pt.getAttribute('type') === 'doc');
	const docId = docPoint?.getAttribute('modelId');
	if (!docPoint || !docId) throw new Error('The diagram data part has no document point.');
	let cxnLst = child(model, 'cxnLst');
	const placed = new Set(
		(cxnLst ? elements(cxnLst) : [])
			.filter((cxn) => cxn.getAttribute('type') === 'presParOf')
			.map((cxn) => cxn.getAttribute('destId') ?? ''),
	);
	const presentation = points.filter((pt) => pt.getAttribute('type') === 'pres');
	const ofDocument = presentation.filter(
		(pt) => child(pt, 'prSet')?.getAttribute('presAssocID') === docId,
	);
	// A stand-in root is not the layout's: PowerPoint drops it, and what it says.
	const own = ofDocument.filter(
		(pt) => child(pt, 'prSet')?.getAttribute('presName') !== STAND_IN_ROOT,
	);
	const existing =
		own.find((pt) => !placed.has(pt.getAttribute('modelId') ?? '')) ??
		(own.length === ofDocument.length ? own[0] : undefined);
	if (existing) return existing;

	const createModelId = options.createModelId ?? createOfficeGuid;
	const pointId = createModelId();
	const pt = doc.createElementNS(DGM, 'dgm:pt');
	pt.setAttribute('modelId', pointId);
	pt.setAttribute('type', 'pres');
	const prSet = doc.createElementNS(DGM, 'dgm:prSet');
	prSet.setAttribute('presAssocID', docId);
	prSet.setAttribute('presName', rootLayoutNodeName(options.layoutXml));
	prSet.setAttribute('presStyleCnt', '0');
	pt.appendChild(prSet);
	pt.appendChild(doc.createElementNS(DGM, 'dgm:spPr'));
	ptLst.insertBefore(pt, presentation[0] ?? null);

	if (!cxnLst) {
		cxnLst = doc.createElementNS(DGM, 'dgm:cxnLst');
		model.insertBefore(cxnLst, ptLst.nextSibling);
	}
	const cxn = doc.createElementNS(DGM, 'dgm:cxn');
	cxn.setAttribute('modelId', createModelId());
	cxn.setAttribute('type', 'presOf');
	cxn.setAttribute('srcId', docId);
	cxn.setAttribute('destId', pointId);
	cxn.setAttribute('srcOrd', '0');
	cxn.setAttribute('destOrd', '0');
	const layoutId = child(docPoint, 'prSet')?.getAttribute('loTypeId');
	if (layoutId) cxn.setAttribute('presId', layoutId);
	cxnLst.insertBefore(cxn, elements(cxnLst)[0] ?? null);
	return pt;
}

/**
 * The data part `xml` with `direction` on its root presentation point: `val="rev"` set for a
 * reversed diagram, the attribute removed for `norm`. Everything else keeps its markup. Throws
 * when `xml` has no point list or no document point.
 */
export function writeDiagramDirection(
	xml: string,
	direction: DiagramLayoutDirection,
	options: DiagramDirectionOptions = {},
): string {
	const doc = parseXml(xml, { label: 'diagram data' });
	const model = doc.documentElement as XmlElement;
	const ptLst = child(model, 'ptLst');
	if (!ptLst) throw new Error('The diagram data part has no point list.');
	const root = rootPresentationPoint(doc, model, ptLst, options);
	const prSet = ensureChild(doc, root, 'prSet', () => true);
	const vars = ensureChild(doc, prSet, 'presLayoutVars', () => true);
	const dir = ensureChild(doc, vars, 'dir', (el) => AFTER_DIR.has(el.localName));
	if (direction === 'rev') dir.setAttribute('val', 'rev');
	else dir.removeAttribute('val');
	return buildXml(doc);
}
