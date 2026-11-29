const familyKey = (family: string) =>
	family
		.trim()
		.replace(/^['"]|['"]$/g, '')
		.toLowerCase();

/** Word shears the registered bold face if that family has no bold italic face. */
export function usesSyntheticItalic(
	family: string | undefined,
	bold: boolean | undefined,
	italic: boolean | undefined,
	faces: Iterable<Pick<FontFace, 'family' | 'weight' | 'style'>> | undefined = typeof document ===
	'undefined'
		? undefined
		: document.fonts,
): boolean {
	if (!family || !bold || !italic || !faces?.[Symbol.iterator]) return false;
	const name = familyKey(family.split(',')[0] ?? family);
	let boldNormal = false;
	let boldItalic = false;
	for (const face of faces) {
		if (familyKey(face.family) !== name) continue;
		const weights = face.weight
			.trim()
			.split(/\s+/)
			.map((value) => (value === 'bold' ? 700 : Number(value)));
		if (!weights.length || weights[0]! > 700 || weights.at(-1)! < 700 || weights.some(Number.isNaN))
			continue;
		if (face.style === 'normal') boldNormal = true;
		else if (/^(italic|oblique)\b/.test(face.style)) boldItalic = true;
	}
	return boldNormal && !boldItalic;
}
