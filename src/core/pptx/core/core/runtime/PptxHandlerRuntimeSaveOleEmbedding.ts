import type { OlePptxElement, XmlObject } from '../../types';
import { parseDataUrlToBytes } from '../../utils/data-url-utils';
import { documentMimeType } from '../../../../embedding/storage';
import { officeMainTypeForExtension } from '../../../../opc/vba-content-types';
import type { SaveSlideContext } from './PptxHandlerRuntimeSaveElementEmbedding';
import { PptxHandlerRuntime as PptxHandlerRuntimeBase } from './PptxHandlerRuntimeSaveOleContent';

const OLE_OBJECT_RELATIONSHIP_TYPE =
	'http://schemas.openxmlformats.org/officeDocument/2006/relationships/oleObject';
const PACKAGE_RELATIONSHIP_TYPE =
	'http://schemas.openxmlformats.org/officeDocument/2006/relationships/package';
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
	private pendingOleContentTypes?: Map<string, string> | undefined;

	protected override finishOleChanges(success: boolean): void {
		this.pendingOleContentTypes = undefined;
		super.finishOleChanges(success);
	}

	private nextOleEmbeddingPath(extension: string): string {
		const used = new Set<number>();
		const pattern = /^ppt\/embeddings\/oleObject(?<index>\d+)\.[^/]+$/iu;
		for (const path of Object.keys(this.zip.files)) {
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
		this.zip.file(partPath, parsed.bytes);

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
		ctx.slideRelationships.push({
			'@_Id': relationshipId,
			'@_Type':
				office && contentType === documentMimeType(partPath)
					? PACKAGE_RELATIONSHIP_TYPE
					: OLE_OBJECT_RELATIONSHIP_TYPE,
			'@_Target': `../embeddings/${partPath.slice(partPath.lastIndexOf('/') + 1)}`,
		});
		(this.pendingOleContentTypes ??= new Map()).set(partPath, contentType);
		const frame = this.createOleGraphicFrameXml(el, relationshipId);
		const graphic = frame['a:graphic'] as XmlObject;
		const graphicData = graphic['a:graphicData'] as XmlObject;
		const preview = el.previewImageData ? parseDataUrlToBytes(el.previewImageData) : undefined;
		if (preview?.extension === 'png') {
			this.writeOlePreviewImageSync(graphicData['p:oleObj'] as XmlObject, ctx, preview.bytes);
		}
		return frame;
	}

	/** Register every authored OLE payload in the OPC content-type manifest. */
	protected async ensureOleEmbeddingContentTypes(): Promise<void> {
		const pending = this.pendingOleContentTypes;
		this.pendingOleContentTypes = undefined;
		if (!pending || pending.size === 0) {
			return;
		}
		const xml = await this.zip.file('[Content_Types].xml')?.async('string');
		if (!xml) {
			return;
		}
		const data = this.parser.parse(xml) as XmlObject;
		const root = (data['Types'] ?? {}) as XmlObject;
		const overrides = Array.isArray(root['Override'])
			? (root['Override'] as XmlObject[])
			: root['Override']
				? [root['Override'] as XmlObject]
				: [];
		const existing = new Set(overrides.map((entry) => String(entry['@_PartName'] ?? '')));
		for (const [path, contentType] of pending) {
			const partName = `/${path}`;
			if (!existing.has(partName)) {
				overrides.push({ '@_PartName': partName, '@_ContentType': contentType });
			}
		}
		root['Override'] = overrides;
		data['Types'] = root;
		this.zip.file('[Content_Types].xml', this.builder.build(data));
	}
}
