// Word packages whose stories name parts of their own (pictures, charts, links in headers,
// notes and comments), for the comparison's carrying of related parts.
import JSZip from 'jszip';
import { PICTURE_NS, testPng } from './picture-package';

const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const PACKAGE_RELS = 'http://schemas.openxmlformats.org/package/2006/relationships';
const WML = 'application/vnd.openxmlformats-officedocument.wordprocessingml';
const NS = `${PICTURE_NS} xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"`;

/** A relationship of a story part: `rId`, type (last segment) and target. */
export type StoryRelationship = [id: string, type: string, target: string, external?: boolean];

/** A part of the package: its name, content type and XML, and the relationships it declares. */
export interface RelatedPart {
	name: string;
	contentType?: string;
	content: string | Uint8Array;
	relationships?: StoryRelationship[];
	/** The relationship from the main document to it, when it has one. */
	from?: { id: string; type: string };
}

const relationshipsXml = (items: readonly StoryRelationship[]) =>
	`<?xml version="1.0"?><Relationships xmlns="${PACKAGE_RELS}">${items
		.map(
			([id, type, target, external]) =>
				`<Relationship Id="${id}" Type="${type.includes('/') ? type : `${R}/${type}`}" Target="${target}"${external ? ' TargetMode="External"' : ''}/>`,
		)
		.join('')}</Relationships>`;

const relationshipsPart = (name: string) => name.replace(/([^/]+)$/, '_rels/$1.rels');

/** A picture run naming `id`, `cx` by `cy` EMU. */
export const pictureRun = (id: string, docPr = 1) =>
	`<w:r><w:drawing><wp:inline><wp:extent cx="381000" cy="285750"/><wp:docPr id="${docPr}" name="Picture ${docPr}"/>` +
	`<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic>` +
	`<pic:nvPicPr><pic:cNvPr id="${docPr}" name="Picture ${docPr}"/><pic:cNvPicPr/></pic:nvPicPr>` +
	`<pic:blipFill><a:blip r:embed="${id}"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>` +
	`<pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="381000" cy="285750"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr>` +
	`</pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>`;

/** A chart run naming the chart part `id`. */
export const chartRun = (id: string, docPr = 2) =>
	`<w:r><w:drawing><wp:inline><wp:extent cx="2857500" cy="1524000"/><wp:docPr id="${docPr}" name="Chart ${docPr}"/>` +
	`<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart">` +
	`<c:chart r:id="${id}"/></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>`;

/** A chart part with one bar series, its data in the embedded workbook `rId1`. */
export const chartPart = (name = 'word/charts/chart1.xml'): RelatedPart[] => [
	{
		name,
		contentType: 'application/vnd.openxmlformats-officedocument.drawingml.chart+xml',
		content:
			`<?xml version="1.0"?><c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="${R}">` +
			`<c:chart><c:plotArea><c:layout/><c:barChart><c:barDir val="col"/><c:grouping val="clustered"/>` +
			`<c:ser><c:idx val="0"/><c:order val="0"/><c:val><c:numLit><c:ptCount val="1"/><c:pt idx="0"><c:v>3</c:v></c:pt></c:numLit></c:val></c:ser>` +
			`<c:axId val="1"/><c:axId val="2"/></c:barChart></c:plotArea></c:chart>` +
			`<c:externalData r:id="rId1"><c:autoUpdate val="0"/></c:externalData></c:chartSpace>`,
		relationships: [['rId1', 'package', '../embeddings/Workbook1.xlsx']],
	},
	{
		name: 'word/embeddings/Workbook1.xlsx',
		contentType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
		content: new Uint8Array([80, 75, 5, 6, ...new Array<number>(18).fill(0)]),
	},
];

/** The test PNG as `name`. */
export const picturePart = (name = 'word/media/image1.png'): RelatedPart => ({
	name,
	content: testPng(),
});

/**
 * A package whose body is `body` (before `sectPr`, given whole), with `parts` beside it: each
 * part related from the document (`from`) or from another part.
 */
export async function relatedPackage(
	body: string,
	parts: readonly RelatedPart[] = [],
	sectPr = '<w:sectPr/>',
	/** Further relationships of the main document (links). */
	relationships: readonly StoryRelationship[] = [],
): Promise<Uint8Array> {
	const zip = new JSZip();
	const overrides = [
		`<Override PartName="/word/document.xml" ContentType="${WML}.document.main+xml"/>`,
	];
	const documentRelationships: StoryRelationship[] = [...relationships];
	for (const part of parts) {
		zip.file(part.name, part.content);
		if (part.contentType)
			overrides.push(`<Override PartName="/${part.name}" ContentType="${part.contentType}"/>`);
		if (part.relationships?.length)
			zip.file(relationshipsPart(part.name), relationshipsXml(part.relationships));
		if (part.from)
			documentRelationships.push([part.from.id, part.from.type, part.name.replace(/^word\//, '')]);
	}
	zip.file(
		'[Content_Types].xml',
		`<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="png" ContentType="image/png"/><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>${overrides.join('')}</Types>`,
	);
	zip.file('_rels/.rels', relationshipsXml([['rId1', 'officeDocument', 'word/document.xml']]));
	zip.file(
		'word/document.xml',
		`<?xml version="1.0"?><w:document ${NS}><w:body>${body}${sectPr}</w:body></w:document>`,
	);
	zip.file('word/_rels/document.xml.rels', relationshipsXml(documentRelationships));
	return zip.generateAsync({ type: 'uint8array' });
}

/** A story part (header, footer, notes, comments) of `root` holding `inner`. */
export const storyPart = (
	name: string,
	kind: 'header' | 'footer' | 'footnotes' | 'endnotes' | 'comments',
	root: string,
	inner: string,
	relationships: StoryRelationship[] = [],
	fromId = `rId${kind}`,
): RelatedPart => ({
	name,
	contentType: `${WML}.${kind}+xml`,
	content: `<?xml version="1.0"?><w:${root} ${NS}>${inner}</w:${root}>`,
	relationships,
	from: { id: fromId, type: kind },
});

/**
 * Every relationship id each XML part of a package names that its relationships part does not
 * declare, or that names a part the package lacks (empty when all resolve).
 */
export async function unresolvedRelationships(bytes: Uint8Array): Promise<string[]> {
	const zip = await JSZip.loadAsync(bytes);
	const missing: string[] = [];
	for (const name of Object.keys(zip.files)) {
		if (!/^word\/.*\.xml$/.test(name) || name.includes('_rels/')) continue;
		const xml = await zip.file(name)!.async('string');
		const rels = (await zip.file(relationshipsPart(name))?.async('string')) ?? '';
		for (const [, id] of xml.matchAll(/\sr:(?:id|embed|link|dm|lo|qs|cs)="([^"]+)"/g)) {
			const match = new RegExp(`Id="${id}"[^>]*Target="([^"]+)"([^>]*)`).exec(rels);
			if (!match) missing.push(`${name}: ${id}`);
			else if (!match[2]!.includes('External')) {
				const target = match[1]!.startsWith('/')
					? match[1]!.slice(1)
					: new URL(match[1]!, `http://x/${name}`).pathname.slice(1);
				if (!zip.file(target)) missing.push(`${name}: ${id} -> ${target}`);
			}
		}
	}
	return missing;
}
