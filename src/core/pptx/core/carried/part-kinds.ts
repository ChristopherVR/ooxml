/**
 * The parts an element may bring from another file, by the relationship that reaches them.
 *
 * Name, folder and content type of a carried part come from this table alone, never from the
 * carried text. A part of any other kind (a slide, a control, a macro project) is not carried.
 *
 * @module core/carried/part-kinds
 */
import { PACKAGE_IMAGE_CONTENT_TYPES } from '../../../opc/package-image';
import { normalizeNamespaceUri } from '../../../xml/strict-namespace-map';
import { OLE_FILE_TYPES } from '../utils/ole-utils';

export interface PartKind {
	/** Folder and name, before the number. */
	readonly stem: string;
	/** Content type by file extension. */
	readonly types: Readonly<Record<string, string>>;
	/** Local name of the root element of an XML part. */
	readonly root?: string | undefined;
	/** Its bytes can serve any number of elements. */
	readonly shared?: true | undefined;
}

const OPEN_XML = 'application/vnd.openxmlformats-officedocument.';

const xml = (stem: string, type: string, root: string, shared?: true): PartKind => ({
	stem,
	types: { xml: type },
	root,
	...(shared && { shared }),
});

const EMBEDDED_TYPES: Readonly<Record<string, string>> = {
	...OLE_FILE_TYPES,
	xlsx: `${OPEN_XML}spreadsheetml.sheet`,
	xltx: `${OPEN_XML}spreadsheetml.template`,
	xlsm: 'application/vnd.ms-excel.sheet.macroEnabled.12',
	xlsb: 'application/vnd.ms-excel.sheet.binary.macroEnabled.12',
	docx: `${OPEN_XML}wordprocessingml.document`,
	docm: 'application/vnd.ms-word.document.macroEnabled.12',
	pptx: `${OPEN_XML}presentationml.presentation`,
	pptm: 'application/vnd.ms-powerpoint.presentation.macroEnabled.12',
	sldx: `${OPEN_XML}presentationml.slide`,
	sldm: 'application/vnd.ms-powerpoint.slide.macroEnabled.12',
	vsdx: 'application/vnd.ms-visio.drawing',
	xls: 'application/vnd.ms-excel',
	doc: 'application/msword',
	ppt: 'application/vnd.ms-powerpoint',
	bin: `${OPEN_XML}oleObject`,
};

const IMAGE_TYPES: Readonly<Record<string, string>> = {
	...PACKAGE_IMAGE_CONTENT_TYPES,
	jfif: 'image/jpeg',
	dib: 'image/bmp',
	ico: 'image/x-icon',
	emz: 'image/x-emz',
	wmz: 'image/x-wmz',
	wdp: 'image/vnd.ms-photo',
	avif: 'image/avif',
	heic: 'image/heic',
};

const MEDIA_TYPES: Readonly<Record<string, string>> = {
	mp4: 'video/mp4',
	m4v: 'video/mp4',
	mov: 'video/quicktime',
	avi: 'video/x-msvideo',
	wmv: 'video/x-ms-wmv',
	mpg: 'video/mpeg',
	mpeg: 'video/mpeg',
	mkv: 'video/x-matroska',
	webm: 'video/webm',
	asf: 'video/x-ms-asf',
	'3gp': 'video/3gpp',
	mts: 'video/mp2t',
	m2ts: 'video/mp2t',
	ogv: 'video/ogg',
	mp3: 'audio/mpeg',
	m4a: 'audio/mp4',
	aac: 'audio/aac',
	wav: 'audio/wav',
	wma: 'audio/x-ms-wma',
	mid: 'audio/mid',
	midi: 'audio/mid',
	aif: 'audio/aiff',
	aifc: 'audio/aiff',
	aiff: 'audio/aiff',
	au: 'audio/basic',
	ogg: 'audio/ogg',
	opus: 'audio/ogg',
	flac: 'audio/flac',
};

const MEDIA: PartKind = { stem: 'ppt/media/media', types: MEDIA_TYPES, shared: true };
const INK = xml('ppt/ink/ink', 'application/inkml+xml', 'ink');
const CUSTOM_XML: PartKind = { stem: 'customXml/item', types: { xml: 'application/xml' } };

const KINDS: Readonly<Record<string, PartKind>> = {
	image: { stem: 'ppt/media/image', types: IMAGE_TYPES, shared: true },
	hdphoto: { stem: 'ppt/media/hdphoto', types: { wdp: 'image/vnd.ms-photo' }, shared: true },
	media: MEDIA,
	video: MEDIA,
	audio: MEDIA,
	model3d: { stem: 'ppt/media/model3d', types: { glb: 'model/gltf.binary' }, shared: true },
	chart: xml('ppt/charts/chart', `${OPEN_XML}drawingml.chart+xml`, 'chartSpace'),
	chartEx: xml('ppt/charts/chartEx', 'application/vnd.ms-office.chartex+xml', 'chartSpace'),
	chartStyle: xml('ppt/charts/style', 'application/vnd.ms-office.chartstyle+xml', 'chartStyle'),
	chartColorStyle: xml(
		'ppt/charts/colors',
		'application/vnd.ms-office.chartcolorstyle+xml',
		'colorStyle',
	),
	chartUserShapes: xml(
		'ppt/drawings/drawing',
		`${OPEN_XML}drawingml.chartshapes+xml`,
		'userShapes',
	),
	themeOverride: xml('ppt/theme/themeOverride', `${OPEN_XML}themeOverride+xml`, 'themeOverride'),
	package: { stem: 'ppt/embeddings/package', types: EMBEDDED_TYPES },
	oleObject: { stem: 'ppt/embeddings/oleObject', types: EMBEDDED_TYPES },
	diagramData: xml('ppt/diagrams/data', `${OPEN_XML}drawingml.diagramData+xml`, 'dataModel'),
	diagramLayout: xml('ppt/diagrams/layout', `${OPEN_XML}drawingml.diagramLayout+xml`, 'layoutDef'),
	diagramQuickStyle: xml(
		'ppt/diagrams/quickStyle',
		`${OPEN_XML}drawingml.diagramStyle+xml`,
		'styleDef',
	),
	diagramColors: xml('ppt/diagrams/colors', `${OPEN_XML}drawingml.diagramColors+xml`, 'colorsDef'),
	diagramDrawing: xml(
		'ppt/diagrams/drawing',
		'application/vnd.ms-office.drawingml.diagramDrawing+xml',
		'drawing',
	),
	customXml: CUSTOM_XML,
	customXmlProps: xml('customXml/itemProps', `${OPEN_XML}customXmlProperties+xml`, 'datastoreItem'),
	tags: xml('ppt/tags/tag', `${OPEN_XML}presentationml.tags+xml`, 'tagLst'),
};

/** Relationships that may lead out of the package. */
const LINKS: ReadonlySet<string> = new Set([
	'hyperlink',
	'image',
	'media',
	'video',
	'audio',
	'oleObject',
	'package',
]);

export const relationshipKind = (type: string): string => type.slice(type.lastIndexOf('/') + 1);

export const isEmbeddedFile = (type: string): boolean =>
	/^(?:package|oleObject)$/u.test(relationshipKind(type));

export const extensionOf = (part: string): string =>
	/\.([a-z0-9]{1,8})$/iu.exec(part)?.[1]?.toLowerCase() ?? '';

/** What a part reached by `type` is; `root` is the local name of an XML part's root element. */
export function partKind(type: string, part: string, root?: string): PartKind | undefined {
	const name = relationshipKind(type);
	const kind = Object.hasOwn(KINDS, name) ? KINDS[name]! : undefined;
	if (!kind || !Object.hasOwn(kind.types, extensionOf(part))) return undefined;
	if (kind === CUSTOM_XML && root === INK.root) return INK;
	return kind.root === undefined || root === undefined || kind.root === root ? kind : undefined;
}

const LAYOUT_KINDS: Readonly<Record<string, PartKind>> = {
	slideLayout: xml(
		'ppt/slideLayouts/slideLayout',
		`${OPEN_XML}presentationml.slideLayout+xml`,
		'sldLayout',
	),
	slideMaster: xml(
		'ppt/slideMasters/slideMaster',
		`${OPEN_XML}presentationml.slideMaster+xml`,
		'sldMaster',
	),
	theme: xml('ppt/theme/theme', `${OPEN_XML}theme+xml`, 'theme'),
};

/**
 * {@link partKind} for what a layout brings with its master and theme (`layout-chain.ts`). Embedded
 * files and data of other programs stay behind.
 */
export function layoutPartKind(type: string, part: string, root?: string): PartKind | undefined {
	const name = relationshipKind(type);
	const kind = Object.hasOwn(LAYOUT_KINDS, name) ? LAYOUT_KINDS[name]! : undefined;
	if (!kind)
		return isEmbeddedFile(type) || name === 'customXml' ? undefined : partKind(type, part, root);
	return extensionOf(part) === 'xml' && (root === undefined || root === kind.root)
		? kind
		: undefined;
}

export const mayLinkOut = (type: string): boolean => LINKS.has(relationshipKind(type));

/** Relationship types of Strict files as the ones every other package here uses. */
export const plainType = (type: string): string => normalizeNamespaceUri(type);
