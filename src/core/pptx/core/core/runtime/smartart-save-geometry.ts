import type { PptxSmartArtData, XmlObject } from '../../types';
import {
	buildFabricatedLayoutDefXml,
	fabricatedLayoutCategory,
	fabricatedLayoutUniqueId,
	resolveFabricatedLayoutFamily,
} from './smartart-fabrication-layouts';

export interface SmartArtSaveLayout {
	category: string;
	uniqueId: string;
	xml: string;
}

/** Resolve the custom layout identity written for an edited or inserted diagram. */
export function resolveSmartArtSaveLayout(data: PptxSmartArtData): SmartArtSaveLayout {
	// A swap to a built-in layout keeps that layout's own definition rather than a fabricated one.
	const raw = data.layoutDefinition?.rawXmlText;
	if (data.builtinLayoutId && raw) {
		return {
			category: data.layoutDefinition?.categories?.[0]?.type ?? 'list',
			uniqueId: data.builtinLayoutId,
			xml: raw,
		};
	}
	const family = resolveFabricatedLayoutFamily(data);
	const identity = data.layout ?? data.resolvedLayoutType;
	return {
		category: fabricatedLayoutCategory(family),
		uniqueId: fabricatedLayoutUniqueId(family, identity),
		xml: buildFabricatedLayoutDefXml(family, identity),
	};
}

/**
 * Update the document point so its layout identity matches layoutN.xml. Returns whether the part
 * held another layout until now.
 */
export function applySmartArtLayoutIdentity(
	dataModel: XmlObject,
	layout: SmartArtSaveLayout,
	localName: (key: string) => string,
): boolean {
	const pointListKey = Object.keys(dataModel).find((key) => localName(key) === 'ptLst');
	const pointList = pointListKey ? (dataModel[pointListKey] as XmlObject) : undefined;
	const pointKey = pointList
		? Object.keys(pointList).find((key) => localName(key) === 'pt')
		: undefined;
	const points = pointKey && pointList ? ensureObjects(pointList[pointKey]) : [];
	const docPoint = points.find((point) => String(point['@_type'] || '') === 'doc');
	if (!docPoint) {
		return false;
	}
	const propertySetKey = Object.keys(docPoint).find((key) => localName(key) === 'prSet');
	const propertySet = propertySetKey ? (docPoint[propertySetKey] as XmlObject) : undefined;
	if (!propertySet) {
		return false;
	}
	const switched = propertySet['@_loTypeId'] !== layout.uniqueId;
	propertySet['@_loTypeId'] = layout.uniqueId;
	propertySet['@_loCatId'] = layout.category;
	return switched;
}

function ensureObjects(value: unknown): XmlObject[] {
	if (Array.isArray(value)) {
		return value as XmlObject[];
	}
	return value ? [value as XmlObject] : [];
}
