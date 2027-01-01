import { openZip } from './zip-limits';
import { indexZipArchive, inflateZipEntry } from './zip-archive';
import { decodeXmlBytes } from '../xml/decode';
import { contentTypeForPart, parseContentTypes } from './content-types';
import { parseRelationshipsPart, relationshipsPartFor } from './relationships';
import { showsVba } from './vba-sign';
import { officeFileExtension } from './vba-content-types';
import { inspectVbaPackage, zipPackageReader } from './vba-part';

const OFFICE_PACKAGE_FORMATS = [
	{
		mainPart: 'word/document.xml',
		format: {
			extension: 'docx',
			type: 'word',
			progId: 'Word.Document.12',
			mime: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
		},
	},
	{
		mainPart: 'xl/workbook.xml',
		format: {
			extension: 'xlsx',
			type: 'excel',
			progId: 'Excel.Sheet.12',
			mime: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
		},
	},
	{
		mainPart: 'ppt/presentation.xml',
		format: {
			extension: 'pptx',
			type: 'powerpoint',
			progId: 'PowerPoint.Show.12',
			mime: 'application/vnd.openxmlformats-officedocument.presentationml.presentation',
		},
	},
	{
		mainPart: 'visio/document.xml',
		format: {
			extension: 'vsdx',
			type: 'visio',
			progId: 'Visio.Drawing.15',
			mime: 'application/vnd.ms-visio.drawing',
		},
	},
] as const;

export type EmbeddableOfficePackage = (typeof OFFICE_PACKAGE_FORMATS)[number]['format'];

export const MAX_LOCAL_OBJECT_BYTES = 32 * 1024 * 1024;

function findOfficePackageFormat(extension: string) {
	return OFFICE_PACKAGE_FORMATS.find(({ format }) => format.extension === extension.toLowerCase());
}

export function embeddableOfficePackageFormat(
	extension: string,
): EmbeddableOfficePackage | undefined {
	return findOfficePackageFormat(extension)?.format;
}

/**
 * A room must check a package before accepting it, inside a synchronous transaction. Read only
 * its bounded declarations, never any document content. Ambiguous packages stay with their owner.
 */
export function isShareableOfficePackage(bytes: Uint8Array, extension: string): boolean {
	const candidate = findOfficePackageFormat(extension);
	if (!candidate) return false;
	try {
		const zip = indexZipArchive(bytes, { maxInputBytes: MAX_LOCAL_OBJECT_BYTES });
		const { mainPart, format } = candidate;
		if (!zip?.entries.get(mainPart)?.uncompressedSize) return false;
		const xml = (name: string) => {
			const entry = zip.entries.get(name);
			return (
				entry &&
				decodeXmlBytes(
					inflateZipEntry(entry, {
						limits: { maxEntryBytes: 1_048_576 },
						verifyCrc: true,
					}),
				)
			);
		};
		const types = parseContentTypes(xml('[Content_Types].xml'));
		const mainType = contentTypeForPart(types, mainPart);
		if (officeFileExtension(mainType) !== format.extension) return false;
		const declaredTypes = [...types.defaults.values(), ...types.overrides.values()];
		if (declaredTypes.some((type) => /activeX|macroEnabled|macrosheet/iu.test(type))) return false;
		const root = xml('_rels/.rels');
		const rels = xml(relationshipsPartFor(mainPart));
		return (
			!!root &&
			!showsVba({
				mainPart,
				mainType,
				root: parseRelationshipsPart(root),
				relationships: rels === undefined ? [] : parseRelationshipsPart(rels),
				names: zip.order,
				declaredTypes,
			})
		);
	} catch {
		return false;
	}
}

/** Admit local native Office package data as an embedded object. */
export async function readEmbeddableOfficePackage(
	bytes: ArrayBuffer | Uint8Array,
	extension: string,
): Promise<EmbeddableOfficePackage> {
	const candidate = findOfficePackageFormat(extension);
	if (!candidate) throw new Error('Unsupported object type');
	const zip = await openZip(bytes, {
		label: 'Embedded Office object',
		maxInputBytes: MAX_LOCAL_OBJECT_BYTES,
	});
	if (!zip.file('[Content_Types].xml') || !zip.file(candidate.mainPart)) {
		throw new Error('The object does not match its file type');
	}
	const info = await inspectVbaPackage(zipPackageReader(zip), candidate.mainPart);
	const declared = officeFileExtension(info.mainContentType);
	if (info.hasMacros || info.suspicious || (declared && declared !== candidate.format.extension))
		throw new Error('The object has macros or does not match its file type');
	return candidate.format;
}
