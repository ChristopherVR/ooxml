export const maxArchiveFiles = 100;
export const maxArchiveBytes = 128 * 1024 * 1024;
const deviceName = /^(?:con|prn|aux|nul|clock\$|conin\$|conout\$|(?:com|lpt)\d)(?: *\.|$)/iu;

/** Keep one portable filename, without directories, device names or encoded separators. */
export function portableStem(name, fallback) {
	const leaf = name.normalize('NFKC').split(/[\\/]/u).at(-1);
	const clean = leaf.replace(/[<>:"|?*%#\p{Cc}\p{Cf}\p{Cs}]+/gu, '_').replace(/\s+/gu, ' ');
	// Reserve room for a collision suffix and extension. Streaming drops an unfinished UTF-8 character.
	const bytes = new TextEncoder().encode(clean).subarray(0, 240);
	const stem = new TextDecoder().decode(bytes, { stream: true }).replace(/^[ .]+|[ .]+$/gu, '');
	return deviceName.test(stem) ? '_' + stem : stem || fallback;
}

/** Fold case on both sides of mappings such as sharp S and compare composed characters. */
export const nameKey = (name) => name.toLowerCase().toUpperCase().normalize('NFC');

export function entryName(name, used) {
	const dot = name.lastIndexOf('.');
	const stem = portableStem(name.slice(0, dot), 'Document');
	const extension = name.slice(dot);
	for (let n = 1; ; n++) {
		const candidate = stem + (n === 1 ? '' : ` (${n})`) + extension;
		const key = nameKey(candidate);
		if (used.has(key)) continue;
		used.add(key);
		return candidate;
	}
}
