import { openZip, type ZipLimits } from './zip-limits';
import { officePackageKind } from './office-file-kind';
import { inspectPackageSignatures } from './signature/package';

/** Limits for a host package and each embedded package opened inside it. */
const EMBEDDED_ZIP_LIMITS: ZipLimits = {
	label: 'Embedded',
	maxEntries: 20_000,
	maxInputBytes: 200 * 1024 * 1024,
	maxEntryBytes: 200 * 1024 * 1024,
	maxTotalBytes: 500 * 1024 * 1024,
};

/** Limits for the nested package itself (default 100 MiB). */
const NESTED_ZIP_LIMITS: ZipLimits = { label: 'Embedded' };

export interface EmbeddedPackage {
	path: string;
	name: string;
	kind: 'docx' | 'xlsx' | 'pptx' | 'vsdx' | 'unsupported';
	bytes: Uint8Array;
}

const nativePath = /^(word|ppt|xl|visio)\/embeddings\/[^/]+$/u;

/** Read a single attachment from the revision its editor will save into. */
export async function readEmbeddedPackage(
	bytes: Uint8Array,
	path: string,
): Promise<EmbeddedPackage> {
	if (!nativePath.test(path)) throw new Error('The embedded document has an unsupported path.');
	const zip = await openZip(bytes, EMBEDDED_ZIP_LIMITS);
	const file = zip.file(path);
	if (!file) throw new Error('The embedded document no longer exists.');
	return {
		path,
		name: path.slice(path.lastIndexOf('/') + 1),
		kind: officePackageKind(path) ?? 'unsupported',
		bytes: await file.async('uint8array'),
	};
}

/** Direct package parts only. CFB-wrapped OLE objects are deliberately not treated as ZIP files. */
export async function listEmbeddedPackages(bytes: Uint8Array): Promise<EmbeddedPackage[]> {
	const zip = await openZip(bytes, EMBEDDED_ZIP_LIMITS);
	const result: EmbeddedPackage[] = [];
	for (const file of Object.values(zip.files)) {
		if (file.dir || !nativePath.test(file.name)) continue;
		const kind = officePackageKind(file.name) ?? 'unsupported';
		result.push({
			path: file.name,
			name: file.name.split('/').pop()!,
			kind,
			bytes: await file.async('uint8array'),
		});
	}
	return result;
}

/** Replace an existing native embedded package without rebuilding its parent document model. */
export async function replaceEmbeddedPackage(
	parent: Uint8Array,
	path: string,
	child: Uint8Array,
): Promise<Uint8Array> {
	if (!nativePath.test(path) || !officePackageKind(path))
		throw new Error('Only native Office package embeddings can be saved back');
	const zip = await openZip(parent, EMBEDDED_ZIP_LIMITS);
	const entry = zip.file(path);
	if (!entry) throw new Error('The embedded document no longer exists');
	if ((await inspectPackageSignatures(zip)).hasSignatures)
		throw new Error(
			'Replacing the embedded file would invalidate the parent signature. Save a copy.',
		);
	const nested = await openZip(child, NESTED_ZIP_LIMITS);
	if (!nested.file('[Content_Types].xml'))
		throw new Error('The replacement is not an Office package');
	// The parent still declares the original package type. A macro-enabled
	// replacement needs its own file, not a mismatched embedded package.
	const { inspectVbaPackage, officeFileExtension, zipPackageReader } = await import('./vba');
	const previous = await openZip(await entry.async('uint8array'), NESTED_ZIP_LIMITS);
	if ((await inspectPackageSignatures(previous)).hasSignatures)
		throw new Error('The embedded file is signed. Download a separate copy to keep the original.');
	const before = await inspectVbaPackage(zipPackageReader(previous));
	const info = await inspectVbaPackage(zipPackageReader(nested));
	const extension = officeFileExtension(info.mainContentType);
	if (
		!extension ||
		extension !== officeFileExtension(before.mainContentType) ||
		!path.toLowerCase().endsWith(`.${extension}`)
	)
		throw new Error(
			'The embedded document changed format. Download a separate copy to keep your edits.',
		);
	const sheets = new Set(info.macroSheetParts);
	const related = new Set(info.relatedParts);
	if (
		before.suspicious ||
		info.suspicious ||
		(before.trusted && !info.trusted) ||
		before.relatedParts.some((name) => !related.has(name)) ||
		(before.signed && !info.signed) ||
		before.macroSheetParts.some((name) => !sheets.has(name))
	)
		throw new Error('The embedded file could lose macros or signatures. Download a separate copy.');
	if (before.signed) {
		const { preservedOfficeExtension } = await import('./vba-edit-apply');
		await preservedOfficeExtension(await entry.async('uint8array'), child, NESTED_ZIP_LIMITS);
	}
	zip.file(path, child);
	return zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
}
