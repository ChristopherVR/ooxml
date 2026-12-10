/** Accepts structurally safe BCP 47 language tags, the only form an editor or the DOM takes. */
export function isValidLanguageTag(value: string): boolean {
	if (value.length > 255) return false;
	if (/^x(?:-[A-Za-z0-9]{1,8})+$/i.test(value)) return true;
	return /^(?:[A-Za-z]{2,8})(?:-[A-Za-z0-9]{1,8})*$/.test(value);
}

/**
 * Accepts what Word writes in `w:lang` (ST_Lang): a BCP 47 tag ({@link isValidLanguageTag}), a
 * Windows locale name with its sort order (`es-ES_tradnl`, `de-DE_phoneb`) or a hexadecimal
 * language id (`0409`). The model keeps these so a document round-trips; only a BCP 47 tag is
 * offered to the editor's language commands or written as an HTML `lang` attribute.
 */
export function isWordLanguageId(value: string): boolean {
	if (value.length > 255) return false;
	if (/^[0-9A-Fa-f]{4}$/.test(value)) return true;
	const [tag = '', sort, ...rest] = value.split('_');
	return (
		!rest.length && isValidLanguageTag(tag) && (sort === undefined || /^[A-Za-z]{1,8}$/.test(sort))
	);
}
