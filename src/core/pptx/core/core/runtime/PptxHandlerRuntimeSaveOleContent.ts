import type JSZip from 'jszip';
import { resolvePartPath } from '../../../../opc/relationships';
import type { OlePptxElement, PptxElement, XmlObject } from '../../types';
import { parseDataUrlToBytes } from '../../utils/data-url-utils';
import { clipParts, noteClipPart } from '../../utils/new-picture-parts';
import { findAllOleObjNodes, olePayloadId } from '../../utils/ole-alternate-content';
import { writeOleParts, type PendingOleContentUpdate } from './save-ole-parts';
import { findVmlOlePreviewRelationshipId, rebindVmlOlePreview } from '../../utils/vml-ole-preview';
import { xmlChild } from '../../utils/xml-access';
import type { SaveSlideContext } from './PptxHandlerRuntimeSaveElementEmbedding';
import { PptxHandlerRuntime as PptxHandlerRuntimeBase } from './PptxHandlerRuntimeSaveSmartArtFabrication';
import { exportArchive } from './export-archive';
import { isOleRelationshipType, olePartPath } from './save-shape-xml-ole';

export function hasPendingOleEdits(elements: readonly PptxElement[]): boolean {
	return elements.some((element) =>
		element.type === 'ole'
			? element.oleContentDirty || (!element.rawXml && !!element.oleEmbeddedData)
			: element.type === 'group' && hasPendingOleEdits(element.children),
	);
}

function previewBlip(node: XmlObject): XmlObject | undefined {
	return xmlChild(xmlChild(xmlChild(node, 'p:pic'), 'p:blipFill'), 'a:blip');
}

/** Editing one embedded object must leave every other payload and image intact. */
export class PptxHandlerRuntime extends PptxHandlerRuntimeBase {
	protected readonly oleChanges = new Map<string, PendingOleContentUpdate>();
	/** The payload that the last save which changed a part wrote there. */
	private readonly writtenOle = new Map<string, string | undefined>();
	private stagedOle?:
		| { base: JSZip['files']; archive: JSZip; changed: Set<string>; targets: Map<string, string> }
		| undefined;
	private readonly editedObjects = new Map<
		OlePptxElement,
		{
			payload: string | undefined;
			preview: string | undefined;
			name: string | undefined;
			path: string | undefined;
			slide: string;
			created?: { frame: XmlObject; source: string; target: string } | undefined;
			image?: { path: string; target: string } | undefined;
		}
	>();

	/**
	 * An undo or redo after a save brings back an object with another file than its part has now.
	 * It is an edit like any other; so is a copy made before the part changed.
	 */
	protected markRestoredObjects(elements: readonly PptxElement[], source: string): void {
		for (const el of elements) {
			if (el.type === 'group') this.markRestoredObjects(el.children, source);
			if (el.type !== 'ole' || !el.rawXml || !el.oleTarget || !el.oleEmbeddedData) continue;
			const path = olePartPath(el.relationshipSourcePath ?? source, el.oleTarget);
			if (path && this.writtenOle.has(path) && this.writtenOle.get(path) !== el.oleEmbeddedData)
				el.oleContentDirty = true;
		}
	}

	protected rememberOleEdit(
		el: OlePptxElement,
		ctx: SaveSlideContext,
		previewId?: string,
		created?: { frame: XmlObject; source: string; target: string },
	): void {
		const target =
			previewId && ctx.slideRelationships.find((item) => item['@_Id'] === previewId)?.['@_Target'];
		this.editedObjects.set(el, {
			payload: el.oleEmbeddedData,
			preview: el.previewImageData,
			name: el.oleEmbeddedFileName,
			path: el.oleTarget && olePartPath(ctx.slide.id, el.oleTarget),
			slide: ctx.slide.id,
			created,
			image:
				typeof target === 'string' && target
					? { target, path: resolvePartPath(ctx.slide.id, target) }
					: undefined,
		});
	}

	protected finishOleChanges(success: boolean): void {
		if (success) {
			const staged = this.stagedOle;
			// A VBA edit can already have committed the entire staged archive.
			if (staged && staged.base === this.zip.files) {
				for (const path of staged.changed) {
					const entry = staged.archive.files[path];
					if (entry) this.zip.files[path] = entry;
					else delete this.zip.files[path];
				}
			}
			for (const [el, saved] of this.editedObjects) {
				const target = saved.path && staged?.targets.get(saved.path);
				if (target) el.oleTarget = target;
				const { created } = saved;
				const part = created ? olePartPath(created.source, created.target) : saved.path;
				if (part && !target) this.writtenOle.set(part, saved.payload);
				if (saved.created && !el.rawXml) {
					el.rawXml = saved.created.frame;
					el.relationshipSourcePath = saved.created.source;
					el.oleTarget = saved.created.target;
				}
				if (saved.image && el.previewImageData === saved.preview) {
					el.previewImage = saved.image.target;
					el.previewImagePath = saved.image.path;
				}
				el.oleContentDirty =
					el.oleEmbeddedData !== saved.payload ||
					el.previewImageData !== saved.preview ||
					el.oleEmbeddedFileName !== saved.name;
				if (!el.oleContentDirty) delete el.oleFileReplacement;
				// The part of another type that took the place of one the room carries.
				if (target && clipParts(this.zip).has(saved.path!))
					noteClipPart(this.zip, olePartPath(saved.slide, target));
			}
		}
		this.stagedOle = undefined;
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
			const matches = ctx.slideRelationships.filter((item) => item['@_Id'] === id);
			const rel = matches.length === 1 ? matches[0] : undefined;
			const targetPath = oleEl.oleTarget && olePartPath(ctx.slide.id, oleEl.oleTarget);
			if (
				!parsed?.bytes.length ||
				!targetPath ||
				!id ||
				findAllOleObjNodes(graphicData).some(
					(node) => olePayloadId(node) && olePayloadId(node) !== id,
				) ||
				!rel ||
				!isOleRelationshipType(rel['@_Type']) ||
				rel['@_TargetMode'] === 'External' ||
				resolvePartPath(ctx.slide.id, String(rel['@_Target'])) !== targetPath ||
				!this.zip.file(targetPath) ||
				this.oleChanges.has(targetPath)
			)
				throw new Error(`Cannot identify a unique embedded file for '${oleEl.id}'.`);
			this.oleChanges.set(targetPath, {
				targetPath,
				source: ctx.slide.id,
				newPayloadBytes: parsed.bytes,
				fileName: oleEl.oleFileReplacement
					? (oleEl.oleEmbeddedFileName ?? oleEl.fileName)
					: undefined,
			});
		}
		let previewId: string | undefined;
		if (preview) {
			const parsed = parseDataUrlToBytes(preview);
			if (parsed?.extension === 'png' && parsed.bytes.length) {
				previewId = this.writeOlePreviewImageSync(oleObj, ctx, parsed.bytes, graphicData);
			}
		}
		this.rememberOleEdit(oleEl, ctx, previewId);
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
	protected async stageOleUpdates(output: JSZip): Promise<JSZip> {
		if (!this.oleChanges.size) return output;
		const archive = output === this.zip ? exportArchive(output) : output;
		this.stagedOle = {
			base: this.zip.files,
			archive,
			...(await writeOleParts(archive, this.oleChanges)),
		};
		return archive;
	}
}
