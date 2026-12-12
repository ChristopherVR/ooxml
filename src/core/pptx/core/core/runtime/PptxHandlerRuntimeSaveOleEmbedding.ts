import type { OlePptxElement, XmlObject } from '../../types';
import { parseDataUrlToBytes } from '../../utils/data-url-utils';
import { documentMimeType } from '../../../../embedding/storage';
import { relativePartTarget } from '../../../../opc/clone-part-graph';
import { RELATIONSHIP_TYPES } from '../../../../opc/relationship-types';
import { officeMainTypeForExtension } from '../../../../opc/vba-content-types';
import type { SaveSlideContext } from './PptxHandlerRuntimeSaveElementEmbedding';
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

	/** Write an SDK-authored OLE payload and return its graphic-frame envelope. */
	protected createOleElementWithPayload(
		el: OlePptxElement,
		ctx: SaveSlideContext,
	): XmlObject | undefined {
		if (!el.oleEmbeddedData || el.isLinked) {
			return undefined;
		}
		const parsed = parseDataUrlToBytes(el.oleEmbeddedData);
		if (!parsed || parsed.bytes.length === 0) {
			throw new Error(`Cannot decode the embedded file for '${el.id}'.`);
		}
		const extension = safeExtension(el, parsed.extension);
		const partPath = this.nextOleEmbeddingPath(extension);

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
