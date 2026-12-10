// Canonical modern DOCX implementation; legacy CFB codecs live in ole2.
// Links made by fields: a HYPERLINK field (as Word writes table of contents entries and many
// pasted or converted links, `w:fldChar` and `w:instrText`) and a REF, PAGEREF or NOTEREF field
// with `\h` link like a `w:hyperlink` does, so the editor follows, edits and removes them too.
import type { Node as ProseMirrorNode } from 'prosemirror-model';
import type { HyperlinkInfo } from '../model';
import { fieldHyperlink } from '../hyperlink';
import { editorFields, type EditorField } from './editor-fields';

/** A field whose result is a link, and where it goes. */
export interface FieldLink {
	field: EditorField;
	link: HyperlinkInfo;
}

/**
 * The innermost linking field whose result holds `pos` (either edge counts, as a caret at the
 * end of a link is on it), or undefined. `fields` may be passed when already computed.
 */
export function fieldLinkAt(
	doc: ProseMirrorNode,
	pos: number,
	fields: readonly EditorField[] = editorFields(doc),
): FieldLink | undefined {
	let found: FieldLink | undefined;
	for (const field of fields) {
		const result = field.result;
		if (!result || result.from > pos || pos > result.to || result.from === result.to) continue;
		const link = fieldHyperlink(field.instr);
		// Later fields that hold `pos` are nested in earlier ones: the last is the innermost.
		if (link) found = { field, link };
	}
	return found;
}

/** A quoted field argument: a backslash or quote inside it is escaped with a backslash. */
const quote = (value: string) => `"${value.replace(/[\\"]/g, (char) => `\\${char}`)}"`;

/** A HYPERLINK field instruction for `link`, as Word writes one. */
export function hyperlinkInstruction(link: HyperlinkInfo): string {
	const parts = ['HYPERLINK'];
	if (link.href) parts.push(quote(link.href));
	if (link.anchor) parts.push('\\l', quote(link.anchor));
	if (link.tooltip) parts.push('\\o', quote(link.tooltip));
	return ` ${parts.join(' ')} `;
}
