/** The longest name a table column can have. */
const MAX_HEADER = 255;

/** Unique header names: blanks become `ColumnN`, repeats get a number suffix (`Name2`). */
export function uniqueHeaders(texts: string[], fixed?: ReadonlySet<number>): string[] {
	const used = new Set<string>();
	for (const i of fixed ?? []) used.add((texts[i] ?? '').toLowerCase());
	const suffix = new Map<string, number>();
	return texts.map((text, i) => {
		if (fixed?.has(i)) return text;
		const base = text.trim() || `Column${i + 1}`;
		const key = base.toLowerCase();
		if (!used.has(key)) {
			used.add(key);
			return base;
		}
		for (let n = suffix.get(key) ?? 2; ; n++) {
			const candidate = `${base.slice(0, MAX_HEADER - String(n).length)}${n}`;
			if (!used.has(candidate.toLowerCase())) {
				used.add(candidate.toLowerCase());
				suffix.set(key, n + 1);
				return candidate;
			}
		}
	});
}
