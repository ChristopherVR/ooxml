import { chosenPartIssues } from '../opc/merge-references';
import {
	mergeOpcSnapshots,
	type SnapshotMergeOptions,
	type SnapshotMergeResult,
} from '../opc/merge-snapshots';
import { openZip } from '../opc/zip-limits';
import { offerChoices, type MergeChoices } from '../text/merge-overlap';
import { overlapNamer } from '../xml/merge-overlaps';
import { guardItems } from '../xml/merge-items';
import { mergeXmlThreeWay } from '../xml/merge-three-way';
import { decodeXmlPartText } from '../xml/decode';
import { NS } from '../xml/namespaces';
import { normalizeNamespaceUri } from '../xml/strict-namespace-map';
import { pptxChildOrder } from './merge-child-order';
import { numberSlides, slideOverlapRules, slidePartFaults } from './merge-overlap-rules';

const SLIDE_PART =
	/^ppt\/(?:slides\/slide|notesSlides\/notesSlide|slideMasters\/slideMaster|slideLayouts\/slideLayout|notesMasters\/notesMaster|handoutMasters\/handoutMaster)\d+\.xml$/u;
const SHAPES = new Set(['sp', 'pic', 'cxnSp', 'graphicFrame', 'grpSp']);
const POSITIONAL = new Set(['txBody', 'p', 'r', 'fld']);
const namespace = (element: Element) => normalizeNamespaceUri(element.namespaceURI ?? '');

function keyElement(element: Element, parent: Element): string | undefined {
	if (
		namespace(element) !== NS.p ||
		!SHAPES.has(element.localName) ||
		namespace(parent) !== NS.p ||
		(parent.localName !== 'spTree' && parent.localName !== 'grpSp')
	)
		return undefined;
	const id = element
		.getElementsByTagNameNS(element.namespaceURI ?? '', 'cNvPr')[0]
		?.getAttribute('id');
	return id ? `shape:${id}` : undefined;
}

/**
 * Merge independent edits to source-backed PPTX snapshots sharing a common base. Stable cNvPr
 * shape IDs align text and geometry/property edits without replacing unrelated slide content.
 * Repeated text runs and paragraphs require a unique alignment. Ambiguous edits stay unresolved.
 * An unresolved result whose every overlap is in a paragraph, a shape or one of its properties that
 * can be taken whole from one version lists them; pass `choices` for all of them to settle it.
 * This is snapshot reconciliation, not a replacement for a live collaboration operation log.
 */
export async function mergePptxSnapshots(
	base: Uint8Array,
	local: Uint8Array,
	remote: Uint8Array,
	options: SnapshotMergeOptions = {},
): Promise<SnapshotMergeResult> {
	const result = await offerChoices(
		(choices) => mergeOnce(base, local, remote, choices),
		options.choices,
	);
	if (result.status === 'merged' || !result.overlaps) return result;
	const shown = await openZip(local, { label: 'Merge' });
	return { ...result, overlaps: await numberSlides(result.overlaps, shown) };
}

function mergeOnce(
	base: Uint8Array,
	local: Uint8Array,
	remote: Uint8Array,
	choices: MergeChoices | undefined,
): Promise<SnapshotMergeResult> {
	return mergeOpcSnapshots(base, local, remote, {
		checkChosen: (packages, paths) => chosenPartIssues(packages, paths, slidePartFaults),
		async mergePart(input) {
			if (!SLIDE_PART.test(input.path) || !input.base || !input.local || !input.remote)
				return {
					status: 'unresolved',
					issues: [`Concurrent unsupported PPTX part: ${input.path}`],
				};
			const result = mergeXmlThreeWay(
				decodeXmlPartText(input.base, true),
				decodeXmlPartText(input.local, true),
				decodeXmlPartText(input.remote, true),
				{
					keyElement,
					childOrder: pptxChildOrder,
					propertyGroup: (element) =>
						namespace(element) === NS.a &&
						['rPr', 'pPr', 'defRPr', 'endParaRPr', 'tcPr'].includes(element.localName),
					allowPositional: (parent) =>
						(namespace(parent) === NS.a || namespace(parent) === NS.p) &&
						POSITIONAL.has(parent.localName),
					guardItems,
					nameOverlaps: overlapNamer(input.path, slideOverlapRules(input.path), choices),
					allowResize: (_parent, child) =>
						namespace(child) === NS.a && (child.localName === 'p' || child.localName === 'r'),
					allowText: (element) => namespace(element) === NS.a && element.localName === 't',
				},
			);
			if (result.status === 'merged') {
				const { xml, ...rest } = result;
				return { ...rest, bytes: new TextEncoder().encode(xml) };
			}
			return { ...result, issues: result.issues.map((issue) => `${input.path}: ${issue}`) };
		},
	});
}
