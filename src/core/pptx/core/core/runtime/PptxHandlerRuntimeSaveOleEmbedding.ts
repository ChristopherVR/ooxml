import type { OlePptxElement, XmlObject } from '../../types';
import { parseDataUrlToBytes } from '../../utils/data-url-utils';
import { documentMimeType } from '../../../../embedding/storage';
import { relativePartTarget } from '../../../../opc/clone-part-graph';
import { RELATIONSHIP_TYPES } from '../../../../opc/relationship-types';
import { officeMainTypeForExtension } from '../../../../opc/vba-content-types';
import { noteClipPart } from '../../utils/new-picture-parts';
import { isSharedSlide } from '../../utils/shared-model';
import type { SaveSlideContext } from './PptxHandlerRuntimeSaveElementEmbedding';
import { isOleRelationshipType } from './save-shape-xml-ole';
import { PptxHandlerRuntime as PptxHandlerRuntimeBase } from './PptxHandlerRuntimeSaveOleContent';

const DEFAULT_OLE_CONTENT_TYPE = 'application/vnd.openxmlformats-officedocument.oleObject';

function safeExtension(el: OlePptxElement, parsedExtension: string): string {
	const fileName = el.oleEmbeddedFileName ?? el.fileName;
	const fileExtension = fileName?.includes('.')
		? fileName.slice(fileName.lastIndexOf('.') + 1)
		: '';
	const named = fileExtension.toLowerCase();
	const candidate =
		officeMainTypeForExtension(named) || named === 'xlsb'
			? named
			: el.oleFileExtension || fileExtension || parsedExtension;
	return /^[a-z0-9]+$/iu.test(candidate) ? candidate.toLowerCase() : 'bin';
}

function dataUrlMimeType(dataUrl: string): string | undefined {
	return /^data:(?<mime>[^;,]+)[;,]/u.exec(dataUrl)?.groups?.mime;
}

export class PptxHandlerRuntime extends PptxHandlerRuntimeBase {
	private nextOleEmbeddingPath(extension: string): string {
		const used = new Set<number>();
		const pattern = /^ppt\/embeddings\/oleObject(?<index>\d+)\.[^/]+$/iu;
		for (const path of [...Object.keys(this.zip.files), ...this.oleChanges.keys()]) {
			const index = pattern.exec(path)?.groups?.index;
			if (index) {
				used.add(Number.parseInt(index, 10));
			}
		}
		let index = 1;
		while (used.has(index)) {
			index += 1;
		}
		return `ppt/embeddings/oleObject${index}.${extension}`;
	}

	/**
	 * A linked object made in the SDK names its source file in `externalPath`. It gets an external
	 * relationship of its own unless the slide already links that exact file, which the caller reuses.
	 */
	private createLinkedOleElement(el: OlePptxElement, ctx: SaveSlideContext): XmlObject | undefined {
		const target = el.externalPath;
		if (!target) return undefined;
		const linked = ctx.slideRelationships.some(
			(rel) =>
				isOleRelationshipType(rel['@_Type']) &&
				rel['@_TargetMode'] === 'External' &&
				rel['@_Target'] === target,
		);
		if (linked) return undefined;
		const relationshipId = ctx.slideRelationshipRegistry.nextRelationshipId();
		ctx.slideRelationships.push({
			'@_Id': relationshipId,
			'@_Type': RELATIONSHIP_TYPES.oleObject,
			'@_Target': target,
			'@_TargetMode': 'External',
		});
		return this.createOleGraphicFrameXml(el, relationshipId);
	}

	/** Write an SDK-authored OLE payload and return its graphic-frame envelope. */
	protected createOleElementWithPayload(
		el: OlePptxElement,
		ctx: SaveSlideContext,
	): XmlObject | undefined {
		if (el.isLinked) return this.createLinkedOleElement(el, ctx);
		if (!el.oleEmbeddedData) {
			return undefined;
		}
		const parsed = parseDataUrlToBytes(el.oleEmbeddedData);
		if (!parsed || parsed.bytes.length === 0) {
			throw new Error(`Cannot decode the embedded file for '${el.id}'.`);
		}
		const extension = safeExtension(el, parsed.extension);
		const partPath = this.nextOleEmbeddingPath(extension);
		// The room carries the file itself: a part that an edit or an undo leaves unused can go.
		if (isSharedSlide(ctx.slide)) noteClipPart(this.zip, partPath);

		const office = extension === 'xlsb' || !!officeMainTypeForExtension(extension);
		const supplied = el.oleEmbeddedMimeType ?? dataUrlMimeType(el.oleEmbeddedData);
		const contentType =
			office &&
			(!supplied ||
				supplied === 'application/octet-stream' ||
				supplied.toLowerCase() === documentMimeType(partPath).toLowerCase())
				? documentMimeType(partPath)
				: (supplied ?? DEFAULT_OLE_CONTENT_TYPE);
		const relationshipId = ctx.slideRelationshipRegistry.nextRelationshipId();
		const target = relativePartTarget(ctx.slide.id, partPath);
		ctx.slideRelationships.push({
			'@_Id': relationshipId,
			'@_Type':
				office && contentType === documentMimeType(partPath)
					? RELATIONSHIP_TYPES.package
					: RELATIONSHIP_TYPES.oleObject,
			'@_Target': target,
		});
		this.oleChanges.set(partPath, {
			targetPath: partPath,
			source: ctx.slide.id,
			newPayloadBytes: parsed.bytes,
			createAs: contentType,
		});
		const frame = this.createOleGraphicFrameXml(el, relationshipId);
		const graphic = frame['a:graphic'] as XmlObject;
		const graphicData = graphic['a:graphicData'] as XmlObject;
		const preview = el.previewImageData ? parseDataUrlToBytes(el.previewImageData) : undefined;
		const previewId =
			preview?.extension === 'png'
				? this.writeOlePreviewImageSync(graphicData['p:oleObj'] as XmlObject, ctx, preview.bytes)
				: undefined;
		this.rememberOleEdit(el, ctx, previewId, { frame, source: ctx.slide.id, target });
		return frame;
	}
}
