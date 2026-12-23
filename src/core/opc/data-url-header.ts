/** The header of a `data:` URL. `mime` is lower case and has no parameters. */
export interface DataUrlHeader {
	readonly mime: string;
	readonly base64: boolean;
}

/** Parse the common data URL framing without scanning or interpreting the payload. */
export function readDataUrlHeader(
	url: unknown,
	validMime: (value: string) => boolean,
	validParameter: (value: string) => boolean,
	maxHeader = Infinity,
): DataUrlHeader | undefined {
	if (typeof url !== 'string' || url.slice(0, 5).toLowerCase() !== 'data:') return undefined;
	const comma = url.indexOf(',', 5);
	if (comma < 0 || comma > maxHeader) return undefined;
	const parts = url.slice(5, comma).split(';');
	// Browsers take spaces before the encoding: `data:image/png; base64,`.
	const encoding = parts.length > 1 ? parts.at(-1)?.replace(/^ +/u, '') : undefined;
	const base64 = encoding?.toLowerCase() === 'base64';
	if (base64) parts.pop();
	const [type = '', ...parameters] = parts;
	if (type !== type.trim() || (type !== '' && !validMime(type))) return undefined;
	if (!parameters.every(validParameter)) return undefined;
	return { mime: type.toLowerCase() || 'text/plain', base64 };
}

// The MIME parser for web data URLs uses HTTP token code points, not the narrower
// resource-policy alphabet. Opaque package attachments need not be renderable resources.
const MIME_TOKEN = "[A-Za-z0-9!#$%&'*+.^_`|~-]+";
const MIME = new RegExp(`^${MIME_TOKEN}/${MIME_TOKEN}$`, 'u');
const PARAMETER = new RegExp(`^${MIME_TOKEN}(?:=(?:${MIME_TOKEN}|"[^"\\\\]*"))?$`, 'u');

/** Read a standalone byte source without applying the room's resource policy or header cap. */
export function parseDataUrlHeaderForBytes(url: string): DataUrlHeader | undefined {
	return readDataUrlHeader(
		url,
		(type) => MIME.test(type),
		(parameter) => PARAMETER.test(parameter),
	);
}
