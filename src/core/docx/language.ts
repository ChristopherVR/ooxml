/**
 * Accepts structurally safe BCP 47 language tags for Word language metadata, and the two other
 * forms Word writes in `w:lang` (ST_Lang): a Windows locale name with its sort order
 * (`es-ES_tradnl`, `de-DE_phoneb`) and a hexadecimal language id (`0409`).
 */
export function isValidLanguageTag(value: string): boolean {
	if (value.length > 255) return false;
	if (/^[0-9A-Fa-f]{4}$/.test(value)) return true;
	if (/^x(?:-[A-Za-z0-9]{1,8})+$/i.test(value)) return true;
	return /^(?:[A-Za-z]{2,8})(?:-[A-Za-z0-9]{1,8})*(?:_[A-Za-z]{1,8})?$/.test(value);
}
