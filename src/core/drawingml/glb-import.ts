const GLB_MAGIC = 0x46546c67;
const JSON_CHUNK = 0x4e4f534a;
/**
 * Brackets, braces and commas in the JSON of a model, which follow the number of its values. Parsed,
 * each takes up to 32 bytes (empty objects, nested lists), so a file at this limit takes 128 MB and
 * half a second; without one, 32 MB of empty objects took three times that. A part of an assembly
 * has 18 to 65 of them, so a file of 32 MB with nothing but parts has about 1.8 million.
 */
const MAX_JSON_MARKS = 4_000_000;
const MARKS = new Set([0x2c, 0x5b, 0x7b]);

function isLargeJson(json: Uint8Array): boolean {
	let marks = 0;
	for (const byte of json) if (MARKS.has(byte) && ++marks > MAX_JSON_MARKS) return true;
	return false;
}

/** Why `isSelfContainedGlb` refuses a file; undefined when it takes it. */
export function glbProblem(bytes: Uint8Array): 'damaged' | 'too-large' | undefined {
	if (bytes.byteLength < 24) return 'damaged';
	const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
	if (
		view.getUint32(0, true) !== GLB_MAGIC ||
		view.getUint32(4, true) !== 2 ||
		view.getUint32(8, true) !== bytes.byteLength ||
		view.getUint32(16, true) !== JSON_CHUNK
	)
		return 'damaged';

	const jsonSize = view.getUint32(12, true);
	if (jsonSize % 4 || jsonSize > bytes.byteLength - 20) return 'damaged';
	for (let offset = 20 + jsonSize; offset < bytes.byteLength;) {
		if (offset + 8 > bytes.byteLength) return 'damaged';
		const size = view.getUint32(offset, true);
		if (size % 4 || size > bytes.byteLength - offset - 8) return 'damaged';
		offset += 8 + size;
	}
	const json = bytes.subarray(20, 20 + jsonSize);
	if (isLargeJson(json)) return 'too-large';
	try {
		const manifest: unknown = JSON.parse(new TextDecoder('utf-8', { fatal: true }).decode(json));
		if (!manifest || typeof manifest !== 'object' || !('asset' in manifest)) return 'damaged';
		const asset = manifest.asset;
		if (!asset || typeof asset !== 'object' || !('version' in asset) || asset.version !== '2.0') {
			return 'damaged';
		}
		// Check nested extensions too, including URI keys written as JSON escapes.
		const nodes: unknown[] = [manifest];
		while (nodes.length > 0) {
			const node = nodes.pop();
			if (!node || typeof node !== 'object') continue;
			if (Object.hasOwn(node, 'uri')) return 'damaged';
			for (const value of Object.values(node)) {
				if (value && typeof value === 'object') nodes.push(value);
			}
		}
		return undefined;
	} catch {
		return 'damaged';
	}
}

/** Recognise a GLB 2.0 whose textures and buffers do not depend on other files. */
export const isSelfContainedGlb = (bytes: Uint8Array): boolean => !glbProblem(bytes);
