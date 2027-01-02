/**
 * The formulas that another program put on the clipboard as MathML. What makes equations of them
 * is loaded only when there is one.
 *
 * @module files/clipboard-math
 */
import { loadMathmlReader, type MathmlReader } from 'ooxml-core/math';

/** HTML with the reader of the `<math>` elements in it. */
export interface ClipboardMath {
	html: string;
	text: string;
	math?: MathmlReader;
}

const MATH_START = /<(?:[a-z][\w.-]{0,31}:)?math[\s>]/i;
const LONE_MATH =
	/^\s*(?:<\?xml[^>]{0,256}\?>\s*)?(<((?:[a-z][\w.-]{0,31}:)?math)[\s>][^]*<\/\2\s*>)\s*$/i;

/** Text that is one `<math>` element and nothing else, as its source is copied; else empty. */
function loneMath(text: string): string {
	const markup = LONE_MATH.exec(text)?.[1] ?? '';
	// Two elements side by side start and end alike.
	return MATH_START.test(markup.slice(5)) ? '' : markup;
}

/**
 * The clipboard as HTML whose formulas can be read, or `undefined` when it has none. Without the
 * reader, which can fail to load offline, the plain text says what the formulas do.
 */
export function readClipboardMath(
	html: string,
	text: string,
	mathml = '',
): Promise<ClipboardMath> | undefined {
	const source = MATH_START.test(html) ? html : loneMath(mathml) || loneMath(text);
	if (!source) return undefined;
	return loadMathmlReader().then(
		(math) => ({ html: source, text, math }),
		// HTML read without it says nothing where a formula is.
		() => ({ html: text ? '' : html, text }),
	);
}

/** `readClipboardMath` of a paste event, whose data has to be read at once. */
export function clipboardMath(
	data: DataTransfer | null,
	html: string,
	text: string,
	textOnly = false,
): Promise<ClipboardMath> | undefined {
	return data && !textOnly
		? readClipboardMath(html, text, data.getData('application/mathml+xml'))
		: undefined;
}
