// Text from an untrusted source (a host directory, a collaborator, a file) that ends up in an XML
// part or a visible label: the characters XML 1.0 cannot carry, and the ones that make a name
// read differently from what it is. DOM-free. The patterns are built from escaped strings so no
// formatter rewrites the escapes into raw (invisible) characters.

const LONE_SURROGATE = new RegExp(
	'[\uD800-\uDBFF](?![\uDC00-\uDFFF])|(?<![\uD800-\uDBFF])[\uDC00-\uDFFF]',
	'gu',
);
const INVALID_XML = new RegExp('[\u0000-\u0008\u000B\u000C\u000E-\u001F\uFFFE\uFFFF]', 'gu');
// C0 and C1 controls, line and paragraph separators, bidi embeddings, overrides and isolates.
const UNSAFE_LABEL = new RegExp(
	'[\u0000-\u001F\u007F-\u009F\u2028\u2029\u202A-\u202E\u2066-\u2069\uFFFE\uFFFF]',
	'gu',
);

/** Text XML 1.0 can carry: invalid characters and lone surrogates removed; tab and line breaks stay. */
export function stripInvalidXmlChars(text: string): string {
	return text.replace(INVALID_XML, '').replace(LONE_SURROGATE, '');
}

/** A one-line label (a person's name or account id): controls, line breaks and bidi overrides removed. */
export function stripUnsafeLabel(text: string): string {
	return text.replace(UNSAFE_LABEL, '').replace(LONE_SURROGATE, '');
}
