import type JSZip from 'jszip';
import { resolvePartPath, type Relationship } from '../../../../opc/relationships';
import type { PptxElement } from '../../types';
import {
	getMediaReferenceContainer,
	parseDrawingMediaReference,
} from '../../utils/drawing-media-reference';
import { xmlChild } from '../../utils/xml-access';
import { findAllOleObjNodes, olePayloadId } from '../../utils/ole-alternate-content';
import { embeddedClipId } from './media-p14-extension-resolve';
import { standInForMissingPicture } from './missing-pictures';
import { childByLocalName } from './image-a14-xml';
import { embeddedSvgBlip, pictureBlipFill } from './picture-source-edit';
import { isOleRelationshipType, olePartPath } from './save-shape-xml-ole';
import { parseDataUrlToBytes } from '../../utils/data-url-utils';

type PartRelationships = ReadonlyMap<string, Relationship>;

/** Recover missing embedded images before changing any of the shape's relationship ids. */
export function embeddedImagePath(
	zip: JSZip,
	element: PptxElement,
	id: string,
): string | undefined {
	if (
		(element.type !== 'image' && element.type !== 'picture' && element.type !== 'media') ||
		!element.rawXml
	)
		return;
	const blip = childByLocalName(pictureBlipFill(element.rawXml), 'blip');
	if (!blip || blip['@_r:link']) return;
	const path =
		element.type === 'media'
			? id === blip['@_r:embed']
				? element.posterFramePath
				: undefined
			: id === blip['@_r:embed']
				? element.imagePath
				: embeddedSvgBlip(blip)?.['@_r:embed'] === id
					? element.svgPath
					: undefined;
	if (path && !zip.file(path)) {
		// A pasted or shared element can carry its own bytes while its old
		// relationship id already belongs to another image in this archive.
		if (element.type === 'media') {
			const poster = element.posterFrameData && parseDataUrlToBytes(element.posterFrameData);
			if (poster && poster.bytes.length && ['png', 'jpg', 'jpeg'].includes(poster.extension)) {
				delete element.posterFramePath;
				return;
			}
		} else if (element.imageData && (element.imageDataEdited || !element.svgPath)) {
			const image = parseDataUrlToBytes(element.imageData);
			if (
				image?.bytes.length &&
				image.extension !== 'bin' &&
				element.imageData.startsWith('data:image/')
			) {
				element.imageDataEdited = true;
				return;
			}
		}
		if (!standInForMissingPicture(zip, element, path)) {
			throw new Error(`Cannot save '${element.id}': missing local image part '${path}'.`);
		}
	}
	return path;
}

/** The raw frame and the typed chart must resolve to one relationship. A missing
 * id must not send an existing chart down the unrelated new-chart allocation path. */
export function sharedChartId(element: PptxElement): string | undefined {
	if (element.type !== 'chart' || !element.chartData?.chartPartPath) return;
	const graphic = childByLocalName(element.rawXml, 'graphic');
	const data = childByLocalName(graphic, 'graphicData');
	const raw = childByLocalName(data, 'chart')?.['@_r:id'];
	const typed = element.chartData.chartRelationshipId;
	const id = typed || (typeof raw === 'string' && raw.trim());
	if (!id || (raw && raw !== id))
		throw new Error(
			`Cannot save chart '${element.id}': missing or conflicting chart relationship ids.`,
		);
	if (!typed) element.chartData = { ...element.chartData, chartRelationshipId: id };
	return id;
}

/** A remote r:id may mean something entirely different in this archive. */
export function chartRelationship(
	zip: JSZip,
	element: PptxElement,
	source: string,
	declared: PartRelationships,
	id: string,
): Relationship {
	const data = element.type === 'chart' && element.chartData;
	const path = data && data.chartPartPath;
	if (path && zip.file(path)) {
		const matches = (rel: Relationship): boolean =>
			rel.mode !== 'External' &&
			/\/chart(?:Ex)?$/u.test(rel.type) &&
			resolvePartPath(source, rel.target) === path;
		const current = declared.get(id);
		if (current && matches(current)) return current;
		const alternatives = Array.from(declared.values()).filter(matches);
		if (alternatives.length === 1) return alternatives[0]!;
	}
	throw new Error(
		`Cannot save chart '${element.id}': '${path}' has no unique local chart relationship on '${source}'.`,
	);
}

/** A peer may already have used this id for a different clip or image.
 * Repair only with a local part of the same role. External targets retain
 * their original relationship and never become internal references. */
export function localAssetRelationship(
	zip: JSZip,
	element: PptxElement,
	source: string,
	declared: PartRelationships,
	id: string,
): Relationship | undefined {
	const current = declared.get(id);
	if (element.type === 'ole') {
		const data = xmlChild(xmlChild(element.rawXml, 'a:graphic'), 'a:graphicData');
		if (findAllOleObjNodes(data).some((node) => olePayloadId(node) === id)) {
			const target = element.isLinked
				? (element.externalPath ?? element.oleTarget)
				: element.oleTarget;
			if (!target) throw new Error(`Cannot save '${element.id}': missing object target.`);
			const matches = (rel: Relationship) => {
				if (!isOleRelationshipType(rel.type)) return false;
				if (rel.mode === 'External') return element.isLinked && rel.target === target;
				const path = olePartPath(source, target);
				return (
					!element.isLinked && resolvePartPath(source, rel.target) === path && !!zip.file(path)
				);
			};
			if (current && matches(current)) return current;
			const candidates = Array.from(declared.values()).filter(matches);
			if (candidates.length === 1) return candidates[0];
			throw new Error(
				`Cannot save '${element.id}': no unique local object relationship for '${target}'.`,
			);
		}
	}
	let path = embeddedImagePath(zip, element, id);
	let role = 'image';
	if (!path && element.type === 'media') {
		const container = getMediaReferenceContainer(element.rawXml);
		const clip = parseDrawingMediaReference(container);
		const properties =
			xmlChild(xmlChild(element.rawXml, 'p:nvGraphicFramePr'), 'p:nvPr') ?? container;
		if (clip?.relationshipId === id && !element.isLinked) {
			role = clip.mediaType;
			path = element.mediaPath;
		} else if (embeddedClipId(properties) === id) {
			role = 'media';
			path = element.embeddedMediaPath ?? (!clip?.relationshipId ? element.mediaPath : undefined);
		}
		if (path && !zip.file(path))
			throw new Error(`Cannot save '${element.id}': missing local ${role} part '${path}'.`);
	}
	if (!path) return current;
	const matches = (rel: Relationship) =>
		rel.mode !== 'External' &&
		(rel.type.endsWith('/' + role) || (role !== 'image' && rel.type.endsWith('/media'))) &&
		resolvePartPath(source, rel.target) === path;
	if (current && matches(current)) return current;
	const alternatives = Array.from(declared.values()).filter(matches);
	if (alternatives.length === 1) return alternatives[0];
	if (!alternatives.length && role === 'image') return undefined;
	throw new Error(
		`Cannot save '${element.id}': no unique local ${role} relationship for '${path}'.`,
	);
}
