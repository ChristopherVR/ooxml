/**
 * The Macros dialog's Create and Delete as code edits: a new empty `Sub` at the end of a module,
 * and a `Sub` removed with its lines. Pure functions over code text (CRLF line ends).
 */

/** The code with an empty `Sub name()` added at its end, and the 1-based line of its body. */
export function appendSub(code: string, name: string): { code: string; line: number } {
	const body = code.replace(/(\r\n)+$/, '');
	const lead = body ? `${body}\r\n\r\n` : '';
	const next = `${lead}Sub ${name}()\r\n\r\nEnd Sub\r\n`;
	return { code: next, line: lead.split('\r\n').length + 1 };
}

const END_SUB = /^\s*End\s+Sub\b/i;

/**
 * The code without the procedure declared at `line` (1-based): through its `End Sub`, and the
 * blank line after it. Unchanged when no `End Sub` follows.
 */
export function removeSub(code: string, line: number): string {
	const lines = code.split('\r\n');
	const start = line - 1;
	if (start < 0 || start >= lines.length) return code;
	let end = start;
	while (end < lines.length && !END_SUB.test(lines[end] ?? '')) end++;
	if (end >= lines.length) return code;
	if (end + 1 < lines.length && (lines[end + 1] ?? '').trim() === '' && end + 2 < lines.length)
		end++;
	lines.splice(start, end - start + 1);
	return lines.join('\r\n');
}
