import { sha256 } from '../../../digest/sha256';
import { PACKAGE_IMAGE_CONTENT_TYPES } from '../../../opc/package-image';
import type { ZipArchiveIndex } from '../../../opc/zip-archive';

const isPicturePart = (name: string) => {
	const extension = /\.([a-z0-9]+)$/iu.exec(name)?.[1]?.toLowerCase();
	return extension !== undefined && Object.hasOwn(PACKAGE_IMAGE_CONTENT_TYPES, extension);
};

/**
 * Identifies the pictures a package path can name: a digest of every picture part's name,
 * CRC-32 and size, as the ZIP central directory declares them. Everyone who opens the same
 * bytes computes the same value without reading any part. A save copies unchanged parts with
 * their stored CRC-32, so the value only changes when a picture part is added, removed or
 * rewritten with other bytes.
 */
export function packageFingerprint(archive: ZipArchiveIndex): string {
	let fingerprint = FINGERPRINTS.get(archive);
	if (fingerprint === undefined) {
		fingerprint = computePackageFingerprint(archive);
		FINGERPRINTS.set(archive, fingerprint);
	}
	return fingerprint;
}

/** Whether picture paths beside this fingerprint can be read from `archive`, not another package. */
export function canNamePartsOf(
	record: { readonly packageFingerprint?: string | undefined },
	archive: ZipArchiveIndex | undefined,
): boolean {
	const { packageFingerprint: named } = record;
	return !named || !archive || named === packageFingerprint(archive);
}

/** One digest per opened archive: a progressive load stamps every slide on its own. */
const FINGERPRINTS = new WeakMap<ZipArchiveIndex, string>();

function computePackageFingerprint(archive: ZipArchiveIndex): string {
	const parts = [...archive.entries.values()]
		.filter((entry) => !entry.directory && isPicturePart(entry.name))
		.map((entry) => [entry.name, entry.crc >>> 0, entry.uncompressedSize] as const)
		.sort(([a], [b]) => (a < b ? -1 : a > b ? 1 : 0));
	const digest = sha256(new TextEncoder().encode(JSON.stringify(parts)));
	return Array.from(digest.subarray(0, 16), (byte) => byte.toString(16).padStart(2, '0')).join('');
}

/**
 * Record the fingerprint of `archive` as `packageFingerprint` on every slide, which may later
 * take a layout picture from this package, and on every element and nested object in `slides`
 * that has a `...Path` field naming one of its picture parts. It is plain data, so copies, undo
 * snapshots, clones and JSON keep it, and an object taken to another package keeps the one it
 * came with.
 */
export function stampPackageFingerprint(slides: readonly object[], archive: ZipArchiveIndex): void {
	const fingerprint = packageFingerprint(archive);
	const seen = new WeakSet<object>();
	const visit = (value: unknown): void => {
		if (value === null || typeof value !== 'object' || seen.has(value)) return;
		seen.add(value);
		if (Array.isArray(value)) {
			for (const item of value) visit(item);
			return;
		}
		const prototype: unknown = Object.getPrototypeOf(value);
		if (prototype !== Object.prototype && prototype !== null) return;
		const record = value as Record<string, unknown>;
		for (const [key, child] of Object.entries(record)) {
			if (key.startsWith('raw')) continue;
			if (
				key.endsWith('Path') &&
				typeof child === 'string' &&
				isPicturePart(child) &&
				archive.entries.has(child)
			)
				record.packageFingerprint = fingerprint;
			else visit(child);
		}
	};
	for (const slide of slides) (slide as Record<string, unknown>).packageFingerprint = fingerprint;
	visit(slides);
}
