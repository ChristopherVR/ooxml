import { sha256 } from '../../digest/sha256';

/** SHA-256 of `bytes` as lower-case hex: the identity of a media part. */
export function contentHash(bytes: Uint8Array): string {
	let out = '';
	for (const byte of sha256(bytes)) out += byte.toString(16).padStart(2, '0');
	return out;
}
