/**
 * The markup of objects on a notes page: what `notes-page-shapes` writes into a notes part.
 */
import type { PptxElement, XmlObject } from '../../types';
import { withAuthoredParagraphOrder } from '../runtime/paragraph-sibling-order';

const EMU_PER_PIXEL = 9525;
/** The ids of objects the Notes Page view made (`render/notes/notes-page-objects.ts`). */
const ADDED = 'notes-added-';

export const isAddedNotesId = (id: string): boolean => id.startsWith(ADDED);

export const isAddedNotesShape = ({ id }: PptxElement): boolean => isAddedNotesId(id);

export const asObject = (value: unknown): XmlObject | undefined =>
	value && typeof value === 'object' ? (value as XmlObject) : undefined;

export const emu = (pixels: number): string => String(Math.round(pixels * EMU_PER_PIXEL));

export function nonVisual(node: XmlObject | undefined): XmlObject | undefined {
	const properties = (node?.['p:nvSpPr'] ?? node?.['p:nvPicPr']) as XmlObject | undefined;
	return properties?.['p:cNvPr'] as XmlObject | undefined;
}

/** `p:cNvPr/@id`, which an object keeps when the ones around it are removed. */
export const nodeIdOf = (node: XmlObject | undefined): string =>
	String(nonVisual(node)?.['@_id'] ?? '');

/** Back to the notes master's place. */
export function clearNotesShapePlace(node: XmlObject): void {
	const { 'a:xfrm': _authored, ...rest } = (node['p:spPr'] || {}) as XmlObject;
	node['p:spPr'] = rest;
}

/** Write where `element` sits into its node. */
export function placeNotesShape(node: XmlObject, element: PptxElement): void {
	if (!(element.width > 0 && element.height > 0)) {
		clearNotesShapePlace(node);
		return;
	}
	const { 'a:xfrm': authored, ...rest } = (node['p:spPr'] || {}) as XmlObject;
	node['p:spPr'] = {
		'a:xfrm': {
			...((authored || {}) as XmlObject),
			'a:off': { '@_x': emu(element.x), '@_y': emu(element.y) },
			'a:ext': { '@_cx': emu(element.width), '@_cy': emu(element.height) },
		},
		...rest,
	};
}

function placeholderNode(id: string, type: string): XmlObject {
	const picture = type === 'sldimg';
	return {
		'p:nvSpPr': {
			'p:cNvPr': {
				'@_id': id,
				'@_name': `${picture ? 'Slide Image' : 'Notes'} Placeholder ${id}`,
			},
			'p:cNvSpPr': picture
				? { 'a:spLocks': { '@_noGrp': '1', '@_noRot': '1', '@_noChangeAspect': '1' } }
				: {},
			'p:nvPr': {
				'p:ph': picture ? { '@_type': 'sldImg' } : { '@_type': 'body', '@_idx': '1' },
			},
		},
		'p:spPr': {},
		...(picture
			? {}
			: { 'p:txBody': { 'a:bodyPr': {}, 'a:lstStyle': {}, 'a:p': { 'a:endParaRPr': {} } } }),
	};
}

export function textBoxNode(id: string, element: PptxElement): XmlObject {
	const text = 'text' in element ? (element.text ?? '') : '';
	return {
		'p:nvSpPr': {
			'p:cNvPr': { '@_id': id, '@_name': `TextBox ${id}` },
			'p:cNvSpPr': { '@_txBox': '1' },
			'p:nvPr': {},
		},
		'p:spPr': { 'a:prstGeom': { '@_prst': 'rect', 'a:avLst': {} }, 'a:noFill': {} },
		'p:txBody': {
			'a:bodyPr': { '@_wrap': 'square', '@_rtlCol': '0' },
			'a:lstStyle': {},
			'a:p': text
				.split('\n')
				.map((line) =>
					line
						? { 'a:r': { 'a:rPr': { '@_lang': 'en-US' }, 'a:t': line } }
						: { 'a:endParaRPr': { '@_lang': 'en-US' } },
				),
		},
	};
}

/** A node for an object the part does not hold, or `undefined` when it cannot be made here. */
export function missingNode(element: PptxElement, id: string): XmlObject | undefined {
	const role = element.placeholderType?.toLowerCase();
	if (isAddedNotesShape(element)) {
		return role ? placeholderNode(id, role) : textBoxNode(id, element);
	}
	// Removed by an earlier save and brought back by an undo.
	if (!element.rawXml) return undefined;
	const node = structuredClone(withAuthoredParagraphOrder(element.rawXml)) as XmlObject;
	const properties = nonVisual(node);
	if (!properties) return undefined;
	properties['@_id'] = id;
	return node;
}
