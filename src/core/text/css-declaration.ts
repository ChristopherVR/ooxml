/**
 * One value for one declaration of a style written as text (a `style` attribute, a `<style>`
 * element, `cssText`). Setting a property through the CSSOM keeps a value inside its property;
 * text does not, so a surface that joins declarations itself asks here first.
 */

const TOKEN = /[;{}"'()[\]\\]|\/\*/gu;

/** The index after the string that starts before `at`, or -1 when it does not end. */
function afterString(value: string, at: number, quote: string): number {
	let from = at;
	for (;;) {
		const end = value.indexOf(quote, from);
		const line = value.indexOf('\n', from);
		if (end < 0 || (line >= 0 && line < end)) return -1;
		const escape = value.indexOf('\\', from);
		if (escape < 0 || escape > end) return end + 1;
		from = escape + 2;
	}
}

/**
 * `value` when it is the value of one declaration and nothing more: every string and bracket in it
 * closes, no comment opens, and no `;`, `{` or `}` ends the declaration early. Otherwise
 * `undefined`. The inside of a string is skipped, not read, so an embedded picture is cheap.
 */
export function cssDeclarationValue(value: string): string | undefined {
	const token = new RegExp(TOKEN);
	let depth = 0;
	for (let found = token.exec(value); found; found = token.exec(value)) {
		const text = found[0];
		if (text === '"' || text === "'") {
			const end = afterString(value, token.lastIndex, text);
			if (end < 0) return undefined;
			token.lastIndex = end;
		} else if (text === '(' || text === '[') depth++;
		else if (text === ')' || text === ']') {
			if (--depth < 0) return undefined;
		} else if (text === '\\') token.lastIndex++;
		// Inside brackets a `;` belongs to the value: `url(data:image/png;base64,...)`.
		else if (text !== ';' || depth === 0) return undefined;
	}
	return depth === 0 ? value : undefined;
}
