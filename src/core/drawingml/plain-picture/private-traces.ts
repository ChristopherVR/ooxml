// What a file says about the device and the documents it comes from: folders, file names, authors.
// What is copied for another window must say none of it. What is known to be about the file alone is
// taken out (`index.ts` and `plain-workbook.ts`); everything else is only looked at
// here, and a trace that is left means that it does not leave the page.

/** A folder or file of a device or a network: `C:\x`, `file:`, `\\server\share`, `/Users/x`. */
const PATH =
	/(?:^|[^a-z0-9])(?:[a-z]:[\\/](?!\/)|file:[\\/]|\\\\[^\\/\s]+[\\/]|~[\\/]|\/(?:users|home|volumes|mnt|tmp|var)\/)/iu;
/** The same among bytes that are no text, where a few of them look like the start of one. */
const PATH_IN_BYTES =
	/(?:[a-z]:[\\/]|file:\/\/|\\\\[\w.-]{2,}\\|\/(?:users|home|volumes)\/)[\w .()%-]{2,}[\\/.][\w .()%-]{2,}/iu;

/** A cell of another workbook in a formula: `[Plan.xlsx]Sheet1!A1`. */
const OTHER_WORKBOOK = /\[[^[\]]{1,255}\.(?:xl\w{1,3}|csv|ods)\][^[\]!<>"]{0,64}!/iu;

/** Whether a link leads to the web or to a mail address. Any other can name a document. */
export const isTransferLink = (target: string): boolean =>
	/^(?:https?:\/\/|mailto:)[^\\]+$/iu.test(target);

const decodePercent = (text: string): string =>
	text.replace(/%([0-9a-f]{2})/giu, (_all, code: string) =>
		String.fromCharCode(Number.parseInt(code, 16)),
	);

/** `text` of markup with the characters that it has as numbers. */
export const withoutReferences = (text: string): string =>
	text.replace(/&#(x[0-9a-f]+|\d+);/giu, (_all, code: string) => {
		const point = Number(code.startsWith('x') || code.startsWith('X') ? `0${code}` : code);
		return point < 0x110000 ? String.fromCodePoint(point) : '';
	});

/**
 * Whether `text` names a place on a device, also as part of an address or of markup, or another
 * workbook.
 */
export function namesPath(text: string): boolean {
	const plain = withoutReferences(text);
	if (OTHER_WORKBOOK.test(plain)) return true;
	return PATH.test(plain) || (plain.includes('%') && PATH.test(decodePercent(plain)));
}

/** {@link namesPath} for bytes, as text of one or of two bytes for each character. */
export function bytesNamePath(bytes: Uint8Array): boolean {
	const text = new TextDecoder('latin1').decode(bytes);
	// oxlint-disable-next-line no-control-regex -- text of two bytes for each character
	return PATH_IN_BYTES.test(text) || PATH_IN_BYTES.test(text.replace(/\0/gu, ''));
}
