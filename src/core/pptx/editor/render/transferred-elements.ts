/**
 * Elements that came over the clipboard of the system, as another window put them there
 * (`adoptElements` with `forAnyDeck`), for the deck that is open here.
 *
 * Any program can write to that clipboard. The elements get the checks of values from a shared room,
 * and stricter ones where a room may name what this deck has: nothing here names a part of this
 * package, nothing leads to a picture or file elsewhere, and only plain web and mail links stay. What
 * an element carries is checked once more, part by part, when a save places it.
 *
 * @module render/transferred-elements
 */
import type { PptxElement, PptxSlide } from 'ooxml-core/pptx';
import { resolvePartPath } from '../../../opc/relationships';
import { detachConnectors } from '../../core/carried/detach';
import { asForeignParts, isCarriedPath } from '../../core/carried/format';
import { findActing } from '../../core/core/runtime/acting-content';
import { elementRelationshipIds } from '../../core/core/runtime/element-relationship-ids';
import { dropInvalidMarkupNames, isMarkupField } from '../../core/core/runtime/shared-markup-names';
import { type RemoteValueRejection, sanitizeRemoteElements } from './collaboration-remote-values';

/** The most elements of one copy, those in groups included. */
export const MAX_TRANSFERRED_ELEMENTS = 1000;

type Fields = Record<string, unknown>;

const isFields = (value: unknown): value is Fields =>
	typeof value === 'object' && value !== null && !ArrayBuffer.isView(value);

const BOX = ['x', 'y', 'width', 'height'] as const;
/** Fields whose text can name a file, or be one. */
const RESOURCE_FIELD = /(?:path|data|url|image|src|target)$/iu;
/** A part of a package, an address or a place on a disk; the outline of a shape is none of them. */
const FILE_NAME = /^(?:[a-z][a-z0-9+.-]*:|[\\/]|ppt\/)|(?:^|[\\/])\.\.(?:[\\/]|$)/iu;
/** The address an action opens; {@link findActing} answers for it. */
const LINK_FIELD = 'url';
/** The source of an element whose own one says nothing here: no part has this name. */
const NO_SOURCE = 'carried/none/source.xml';

function countElements(elements: readonly unknown[]): number {
	let count = elements.length;
	for (const element of elements)
		if (isFields(element) && Array.isArray(element.children))
			count += countElements(element.children as unknown[]);
	return count;
}

const isElement = (value: unknown): value is Fields =>
	isFields(value) &&
	typeof value.type === 'string' &&
	BOX.every((key) => Number.isFinite(value[key])) &&
	(value.children === undefined ||
		(Array.isArray(value.children) && (value.children as unknown[]).every(isElement)));

/** Whether `value` is no file, or one that the element brings along. */
const isOwn = (value: string): boolean =>
	!FILE_NAME.test(value) ||
	/^data:/iu.test(value) ||
	(isCarriedPath(value.replace(/^\//u, '')) && !value.includes('..'));

/** Whether the workbook of a chart is among the parts of the element. */
function isOwnWorkbook(chart: Fields, workbook: Fields): boolean {
	const { chartPartPath: part } = chart;
	const { targetPath: target, isExternal } = workbook;
	if (typeof part !== 'string' || typeof target !== 'string' || isExternal === true) return false;
	if (target.includes(':')) return false;
	const workbookPart = resolvePartPath(part, target);
	return isCarriedPath(workbookPart) && isOwn(workbookPart);
}

/** Take out every name of a file that the element does not bring. */
function dropForeignFiles(value: Fields): boolean {
	let dropped = false;
	for (const [key, child] of Object.entries(value)) {
		if (isFields(child)) {
			if (isMarkupField(key)) continue;
			// Without its workbook a chart keeps the numbers it shows.
			if (key === 'externalData') {
				if (isOwnWorkbook(value, child)) continue;
				delete value[key];
				dropped = true;
			} else dropped = dropForeignFiles(child) || dropped;
		} else if (
			typeof child === 'string' &&
			key !== 'relationshipSourcePath' &&
			RESOURCE_FIELD.test(key) &&
			key !== LINK_FIELD &&
			!isOwn(child)
		) {
			delete value[key];
			dropped = true;
		}
	}
	return dropped;
}

/** Bind the ids of `element` to what it carries, so that none is looked up in this deck. */
function bindToOwnParts(element: PptxElement): void {
	if (element.type === 'group') element.children.forEach(bindToOwnParts);
	if (element.carriedParts !== undefined) {
		const parts = asForeignParts(element.carriedParts);
		if (parts === undefined) delete element.carriedParts;
		else element.carriedParts = parts;
	}
	const source = element.relationshipSourcePath;
	if (typeof source === 'string' && isCarriedPath(source) && isOwn(source)) return;
	if (element.carriedParts !== undefined || elementRelationshipIds(element).size > 0)
		element.relationshipSourcePath = NO_SOURCE;
	else delete element.relationshipSourcePath;
}

/**
 * `values`, decoded from the clipboard, as elements that can be pasted here; `undefined` when they
 * are not elements. The values are changed in place. `dropped` tells that something was left out.
 */
export function acceptTransferredElements(
	values: readonly unknown[],
): { elements: PptxElement[]; dropped: boolean } | undefined {
	if (values.length === 0 || countElements(values) > MAX_TRANSFERRED_ELEMENTS) return undefined;
	if (!values.every(isElement)) return undefined;
	const rejected: RemoteValueRejection[] = [];
	// The checks work on a slide; this one only holds the elements.
	const slide = {
		id: 'clipboard',
		elements: sanitizeRemoteElements(values, rejected),
	} as PptxSlide;
	let dropped = rejected.length > 0 || dropInvalidMarkupNames([slide]).length > 0;
	for (const finding of findActing(slide)) {
		finding.remove(() => false);
		dropped = true;
	}
	for (const element of slide.elements) {
		dropped = dropForeignFiles(element as unknown as Fields) || dropped;
		bindToOwnParts(element);
	}
	detachConnectors(slide.elements);
	return slide.elements.length > 0 ? { elements: slide.elements, dropped } : undefined;
}
