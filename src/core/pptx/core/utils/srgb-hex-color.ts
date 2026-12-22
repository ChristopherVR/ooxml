const CHANNELS =
	/^rgba?\(\s*(?<r>\d{1,3})(?:\.\d+)?[\s,]+(?<g>\d{1,3})(?:\.\d+)?[\s,]+(?<b>\d{1,3})(?:\.\d+)?\s*(?:[,/]\s*(?<a>[\d.]+)%?\s*)?\)$/iu;

/**
 * `value` as the six hex digits `a:srgbClr/@val` takes, without `#`: a hex colour or a CSS
 * `rgb()` one. Anything else, and a fully transparent colour, is `undefined`: writing it would
 * make the file invalid. The case of a hex colour is kept as given.
 */
export function srgbHexColor(value: string | undefined): string | undefined {
	const raw = String(value ?? '')
		.trim()
		.replace(/^#/u, '');
	if (/^[\da-f]{6}(?:[\da-f]{2})?$/iu.test(raw)) {
		return raw.slice(0, 6);
	}
	if (/^[\da-f]{3}$/iu.test(raw)) {
		return raw.replace(/./gu, '$&$&');
	}
	const { r, g, b, a } = CHANNELS.exec(raw)?.groups ?? {};
	if (r === undefined || g === undefined || b === undefined || Number(a ?? 1) === 0) {
		return undefined;
	}
	return [r, g, b]
		.map((channel) => Math.min(255, Number(channel)).toString(16).padStart(2, '0'))
		.join('')
		.toUpperCase();
}
