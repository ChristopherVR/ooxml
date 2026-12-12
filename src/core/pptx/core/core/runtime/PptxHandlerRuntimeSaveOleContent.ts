import { resolvePartPath } from '../../../../opc/relationships';
import type { OlePptxElement, PptxElement, XmlObject } from '../../types';
import { parseDataUrlToBytes } from '../../utils/data-url-utils';
import { findAllOleObjNodes, olePayloadId } from '../../utils/ole-alternate-content';
import { replaceOleEmbedding } from '../../utils/ole-embedded-replace';
import { findVmlOlePreviewRelationshipId, rebindVmlOlePreview } from '../../utils/vml-ole-preview';
import { xmlChild } from '../../utils/xml-access';
import type { SaveSlideContext } from './PptxHandlerRuntimeSaveElementEmbedding';
import { PptxHandlerRuntime as PptxHandlerRuntimeBase } from './PptxHandlerRuntimeSaveSmartArtFabrication';

interface PendingOleContentUpdate {
	targetPath: string;
	newPayloadBytes: Uint8Array;
	fileName?: string | undefined;
}

export function hasPendingOleEdits(elements: readonly PptxElement[]): boolean {
	return elements.some((element) =>
		element.type === 'ole'
			? element.oleContentDirty
			: element.type === 'group' && hasPendingOleEdits(element.children),
	);
}

function previewBlip(node: XmlObject): XmlObject | undefined {
	return xmlChild(xmlChild(xmlChild(node, 'p:pic'), 'p:blipFill'), 'a:blip');
}

/** Editing one embedded object must leave every other payload and image intact. */
export class PptxHandlerRuntime extends PptxHandlerRuntimeBase {
	private readonly oleChanges = new Map<string, PendingOleContentUpdate>();
	private readonly editedObjects = new Map<
		OlePptxElement,
		{
			payload: string | undefined;
			preview: string | undefined;
		}
	>();

	protected finishOleChanges(success: boolean): void {
		if (success) {
			for (const [el, saved] of this.editedObjects) {
				if (el.oleEmbeddedData === saved.payload && el.previewImageData === saved.preview)
					el.oleContentDirty = false;
			}
		}
		this.oleChanges.clear();
		this.editedObjects.clear();
	}

	protected applyOleContentUpdateToShape(
		oleObj: XmlObject,
		oleEl: OlePptxElement,
		ctx: SaveSlideContext,
		graphicData?: XmlObject,
	): void {
		if (!oleEl.oleContentDirty) return;
		const payload = oleEl.oleEmbeddedData;
		const preview = oleEl.previewImageData;
		if (payload && !oleEl.isLinked) {
			const parsed = parseDataUrlToBytes(payload);
			const id = olePayloadId(oleObj);
			const rel = ctx.slideRelationships.find((item) => item['@_Id'] === id);
			const targetPath = oleEl.oleTarget && resolvePartPath(ctx.slide.id, oleEl.oleTarget);
			if (
				!parsed?.bytes.length ||
				!targetPath ||
				!id ||
				!rel ||
				!/\/(?:oleObject|package)$/u.test(String(rel['@_Type'])) ||
				rel['@_TargetMode'] === 'External' ||
				resolvePartPath(ctx.slide.id, String(rel['@_Target'])) !== targetPath ||
				!this.zip.file(targetPath) ||
				this.oleChanges.has(targetPath)
			)
				throw new Error(`Cannot identify a unique embedded file for '${oleEl.id}'.`);
			this.oleChanges.set(targetPath, {
				targetPath,
				newPayloadBytes: parsed.bytes,
				fileName: oleEl.oleEmbeddedFileName ?? oleEl.fileName,
			});
		}
		if (preview) {
			const parsed = parseDataUrlToBytes(preview);
			if (parsed?.extension === 'png' && parsed.bytes.length) {
				const id = this.writeOlePreviewImageSync(oleObj, ctx, parsed.bytes, graphicData);
				const target =
					id && ctx.slideRelationships.find((item) => item['@_Id'] === id)?.['@_Target'];
				if (typeof target === 'string' && target) {
					oleEl.previewImage = target;
					oleEl.previewImagePath = resolvePartPath(ctx.slide.id, target);
				}
			}
		}
		this.editedObjects.set(oleEl, { payload, preview });
	}

	/** A preview may be shared with another element, or it may be a metafile.
	 * Allocate a PNG through the normal image registry and patch only this object's branches. */
	protected writeOlePreviewImageSync(
		oleObj: XmlObject,
		ctx: SaveSlideContext,
		pngBytes: Uint8Array,
		graphicData?: XmlObject,
	): string | undefined {
		const branches = graphicData ? findAllOleObjNodes(graphicData) : [oleObj];
		if (!branches.some(previewBlip) && !findVmlOlePreviewRelationshipId(oleObj, graphicData))
			return;
		const id = this.embedEditedPictureBytes({ bytes: pngBytes, extension: 'png' }, ctx);
		for (const node of branches) {
			const blip = previewBlip(node);
			if (blip) blip['@_r:embed'] = id;
			rebindVmlOlePreview(node, id);
		}
		return id;
	}

	/** Prepare every replacement first. Failure on a later embedded file must
	 * not leave earlier objects changed or discard their pending editor edits. */
	protected async processPendingOleContentUpdates(): Promise<void> {
		const writes = new Map<string, Uint8Array>();
		for (const { targetPath, newPayloadBytes, fileName } of this.oleChanges.values()) {
			const part = this.zip.file(targetPath);
			if (!part) throw new Error(`Missing embedded file '${targetPath}'.`);
			const original = await part.async('uint8array');
			const bytes = replaceOleEmbedding(original, newPayloadBytes, { fileName, strict: true });
			if (bytes !== original) writes.set(targetPath, bytes);
		}
		for (const [path, data] of writes) this.zip.file(path, data);
	}
}
