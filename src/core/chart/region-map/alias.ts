/**
 * Region-label -> region-code alias lookup for the regionMap chart kind.
 *
 * Split out of `chart-waterfall-map.ts` (which re-exports `resolveRegionCode`)
 * to keep that file's two unrelated chart kinds (waterfall, regionMap) each
 * under the repo's per-file line budget.
 *
 * @module chart-region-map-alias
 */

/**
 * Mapping from common category label strings (country names, ISO codes) to
 * internal region keys.  Case-insensitive lookup.
 * Mirrors `REGION_ALIAS_MAP` from React's `chart-map.tsx`.
 */
const REGION_ALIAS_MAP: Record<string, string> = {
	us: 'US',
	usa: 'US',
	'united states': 'US',
	'united states of america': 'US',
	ca: 'CA',
	can: 'CA',
	canada: 'CA',
	br: 'BR',
	bra: 'BR',
	brazil: 'BR',
	gb: 'GB',
	gbr: 'GB',
	uk: 'GB',
	'united kingdom': 'GB',
	fr: 'FR',
	fra: 'FR',
	france: 'FR',
	de: 'DE',
	deu: 'DE',
	germany: 'DE',
	it: 'IT',
	ita: 'IT',
	italy: 'IT',
	es: 'ES',
	esp: 'ES',
	spain: 'ES',
	ru: 'RU',
	rus: 'RU',
	russia: 'RU',
	cn: 'CN',
	chn: 'CN',
	china: 'CN',
	in: 'IN',
	ind: 'IN',
	india: 'IN',
	jp: 'JP',
	jpn: 'JP',
	japan: 'JP',
	kr: 'KR',
	kor: 'KR',
	'south korea': 'KR',
	korea: 'KR',
	au: 'AU',
	aus: 'AU',
	australia: 'AU',
	mx: 'MX',
	mex: 'MX',
	mexico: 'MX',
	id: 'ID',
	idn: 'ID',
	indonesia: 'ID',
	tr: 'TR',
	tur: 'TR',
	turkey: 'TR',
	sa: 'SA',
	sau: 'SA',
	'saudi arabia': 'SA',
	za: 'ZA',
	zaf: 'ZA',
	'south africa': 'ZA',
	ar: 'AR',
	arg: 'AR',
	argentina: 'AR',
	ng: 'NG',
	nga: 'NG',
	nigeria: 'NG',
	eg: 'EG',
	egy: 'EG',
	egypt: 'EG',
};

/** Region names per culture. The culture comes from the file, so the store is bounded. */
const localNames = new Map<string, ReadonlyMap<string, string>>();
const MAX_CULTURES = 16;

/**
 * `name` in lower case, by the general rules and by those of `culture`: a Turkish capital I with a
 * dot is an `i` only by the second, and a file may have been typed by either.
 */
function foldedNames(name: string, culture: string): readonly string[] {
	const text = name.normalize('NFC');
	return [text.toLowerCase(), text.toLocaleLowerCase(culture)];
}

/** The runtime's own names (CLDR) of the known regions in `culture`; empty for a bad culture tag. */
function regionNamesIn(culture: string): ReadonlyMap<string, string> {
	const stored = localNames.get(culture);
	if (stored) return stored;
	const names = new Map<string, string>();
	try {
		// Without the check, a language the runtime has no names in answers in the user's own.
		if (Intl.DisplayNames.supportedLocalesOf([culture]).length === 0) return names;
		const display = new Intl.DisplayNames([culture], { type: 'region' });
		for (const code of new Set(Object.values(REGION_ALIAS_MAP))) {
			const name = display.of(code);
			if (name) for (const key of foldedNames(name, culture)) names.set(key, code);
		}
	} catch {
		// Not a language tag: only the built-in names apply.
	}
	if (localNames.size >= MAX_CULTURES) localNames.clear();
	localNames.set(culture, names);
	return names;
}

/**
 * Resolve a category label to a region key (case-insensitive): an ISO code, an English name, or
 * the region's name in `culture`, the language the chart was authored in (`cx:geography`).
 */
export function resolveRegionCode(label: string, culture?: string): string | undefined {
	const normalized = label.trim().normalize('NFC').toLowerCase();
	// Own entries only, so a `constructor` category label is not a region.
	if (Object.hasOwn(REGION_ALIAS_MAP, normalized)) return REGION_ALIAS_MAP[normalized];
	if (!culture) return undefined;
	const names = regionNamesIn(culture);
	if (names.size === 0) return undefined;
	for (const key of foldedNames(label.trim(), culture)) {
		const code = names.get(key);
		if (code) return code;
	}
	return undefined;
}
