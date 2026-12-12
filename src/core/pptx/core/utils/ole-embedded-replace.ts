/**
 * Write back an edited OLE embedded payload: the inverse of
 * `unwrapOleEmbedding` (`ole-embedded-extract.ts`).
 *
 * `unwrapOleEmbedding` recovers the real inner file from whatever container
 * PowerPoint used to store it (a plain modern file, an `Ole10Native`-wrapped
 * generic "Package", or a legacy OLE2 document format like `.xls`/`.doc`
 * where the whole compound file IS the payload). This module re-wraps an
 * edited payload back into that SAME container shape, so replacing the
 * bytes of `ppt/embeddings/oleObjectN.*` with the result keeps the part
 * openable the same way it was before the edit.
 *
 * @module ole-embedded-replace
 */
import { buildCompoundFile, listCompoundFile } from '@christophervr/ole2/ole2-tree-write';
import { sameBytes } from '../../../opc/diff-packages';
import {
	isOle2CompoundFile,
	decodeOle10Native,
	NATIVE_DOCUMENT_STREAMS,
	OLE10_NATIVE_STREAM_NAMES,
} from './ole-embedded-extract';

/** Encode an ASCII string with a trailing NUL terminator. */
function asciiZ(value: string): Uint8Array {
	const bytes = new Uint8Array(value.length + 1);
	for (let i = 0; i < value.length; i++) {
		bytes[i] = value.charCodeAt(i) & 0xff;
	}
	bytes[value.length] = 0;
	return bytes;
}

/**
 * Build a fresh `Ole10Native` stream (MS-OLEDS SS2.3.1) wrapping `data` under
 * `fileName`. Mirrors the layout `decodeOle10Native` reads: 4-byte total
 * size, 2-byte flags, NUL-terminated label + source path, 4 unknown bytes, a
 * 4-byte temp-path length + temp path, a 4-byte native-data size, then the
 * native data itself.
 */
export function encodeOle10Native(fileName: string, data: Uint8Array): Uint8Array {
	const label = asciiZ(fileName);
	const sourcePath = asciiZ(fileName);
	const tempPath = asciiZ(fileName);
	const unknown = new Uint8Array(4);

	const bodyLength =
		2 /* flags */ +
		label.length +
		sourcePath.length +
		unknown.length +
		4 /* temp path length field */ +
		tempPath.length +
		4 /* native size field */ +
		data.length;

	const out = new Uint8Array(4 + bodyLength);
	const view = new DataView(out.buffer);
	view.setUint32(0, bodyLength, true);
	view.setUint16(4, 0x0002, true);
	let cursor = 6;
	out.set(label, cursor);
	cursor += label.length;
	out.set(sourcePath, cursor);
	cursor += sourcePath.length;
	out.set(unknown, cursor);
	cursor += unknown.length;
	view.setUint32(cursor, tempPath.length, true);
	cursor += 4;
	out.set(tempPath, cursor);
	cursor += tempPath.length;
	view.setUint32(cursor, data.length, true);
	cursor += 4;
	out.set(data, cursor);
	return out;
}

/** Options for {@link replaceOleEmbedding}. */
export interface ReplaceOleEmbeddingOptions {
	/** File name to record when re-wrapping a generic Package. */
	fileName?: string | undefined;
	/** A writer must not replace an unreadable wrapper with bare payload bytes. */
	strict?: boolean;
}

function nativeData(stream: Uint8Array, data: Uint8Array, fileName?: string): Uint8Array {
	const existing = decodeOle10Native(stream);
	if (!existing) throw new Error('The embedded file header cannot be read.');
	if (sameBytes(existing.data, data) && (!fileName || fileName === existing.fileName))
		return stream;
	const start = existing.data.byteOffset - stream.byteOffset;
	const oldEnd = start + existing.data.length;
	const fields = new DataView(stream.buffer, stream.byteOffset, stream.byteLength);
	const length = fields.getUint32(0, true);
	const delta = data.length - existing.data.length;
	if (
		length + 4 > stream.length ||
		length + 4 < oldEnd ||
		length + delta > 0xffffffff ||
		fields.getUint32(start - 4, true) !== existing.data.length
	)
		throw new Error('The embedded file has inconsistent size information.');
	if (fileName && fileName !== existing.fileName) return encodeOle10Native(fileName, data);
	// Preserve the paths, original flags and any trailing Unicode metadata.
	const result = new Uint8Array(stream.length + delta);
	result.set(stream.subarray(0, start));
	result.set(data, start);
	result.set(stream.subarray(oldEnd), start + data.length);
	const next = new DataView(result.buffer);
	next.setUint32(0, length + delta, true);
	next.setUint32(start - 4, data.length, true);
	return result;
}

/**
 * A native document is its own payload. For a Package replace only the
 * root payload stream. A same-named descendant can be a different embedded
 * file altogether. Retain all storage paths, class IDs and stream metadata.
 * Standalone callers retain the historical best-effort fallback unless strict.
 */
export function replaceOleEmbedding(
	originalBytes: Uint8Array,
	newPayloadBytes: Uint8Array,
	options: ReplaceOleEmbeddingOptions = {},
): Uint8Array {
	if (!isOle2CompoundFile(originalBytes)) return newPayloadBytes;
	try {
		const { nodes, options: layout } = listCompoundFile(originalBytes, { strict: true });
		const root = new Map<string, number>();
		for (const [index, node] of nodes.entries()) {
			if (node.path.length !== 1 || !node.data) continue;
			const name = node.path[0]!.toUpperCase();
			if (root.has(name)) throw new Error('Ambiguous embedded file stream.');
			root.set(name, index);
		}
		if (NATIVE_DOCUMENT_STREAMS.some((name) => root.has(name.toUpperCase())))
			return newPayloadBytes;
		const names = OLE10_NATIVE_STREAM_NAMES.map((name) => name.toUpperCase()).filter((name) =>
			root.has(name),
		);
		if (names.length > 1) throw new Error('Ambiguous embedded file payload.');
		const index = root.get(names[0] ?? 'CONTENTS');
		if (index === undefined) return newPayloadBytes;
		const node = nodes[index]!;
		const original = node.data!;
		const data = names.length
			? nativeData(original, newPayloadBytes, options.fileName)
			: newPayloadBytes;
		if (sameBytes(original, data)) return originalBytes;
		nodes[index] = { ...node, data };
		return buildCompoundFile(nodes, layout);
	} catch (error) {
		if (options.strict) throw error;
		return newPayloadBytes;
	}
}
