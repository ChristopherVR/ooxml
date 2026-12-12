import { parseDeclarations } from './css';
import type { HtmlToken } from './html-tokens';
import { elementEnd } from './word-list-scan';

export type ClipboardNoteKind = 'footnote' | 'endnote';
type Open = Extract<HtmlToken, { kind: 'open' }>;

export interface ClipboardNoteReference {
	id: string;
	format: string;
}

function key(value: string | undefined, kind: ClipboardNoteKind): string | undefined {
	const id = value?.trim().replace(/^#?_?/, '').toLowerCase();
	return id && (kind === 'footnote' ? /^ftn\d+$/ : /^edn\d+$/).test(id) ? id : undefined;
}

export function noteBodyId(token: Open): string | undefined {
	if (token.name !== 'div') return undefined;
	const kind = parseDeclarations(token.attrs.get('style')).get('mso-element');
	if (kind !== 'footnote' && kind !== 'endnote') return undefined;
	return key(token.attrs.get('id'), kind);
}

export function noteReference(token: Open) {
	if (token.name !== 'a') return;
	const css = parseDeclarations(token.attrs.get('style'));
	for (const kind of ['footnote', 'endnote'] as const) {
		const id = key(css.get(`mso-${kind}-id`) ?? token.attrs.get('href'), kind);
		if (id && !/^#_?(?:ftn|edn)ref\d+$/i.test(token.attrs.get('href') ?? '')) return { kind, id };
	}
}

/** Word can put the note list outside StartFragment. Only take a complete, uniquely
 * identified story and strip its link back to the body before parsing its paragraphs. */
export function noteBodies(tokens: readonly HtmlToken[]): Map<string, HtmlToken[]> {
	const bodies = new Map<string, HtmlToken[]>();
	const seen = new Set<string>();
	for (let i = 0; i < tokens.length; i++) {
		const token = tokens[i]!;
		if (token.kind !== 'open') continue;
		const id = noteBodyId(token);
		if (!id) continue;
		const end = elementEnd(tokens, i);
		const close = tokens[end - 1];
		if (close?.kind !== 'close' || close.name !== 'div') continue;
		const body = tokens.slice(i + 1, end - 1);
		i = end - 1;
		if (seen.has(id)) {
			bodies.delete(id);
			continue;
		}
		seen.add(id);
		if (
			body.some(
				(t) =>
					t.kind === 'open' && ['img', 'v:imagedata', 'table', 'object', 'iframe'].includes(t.name),
			)
		)
			continue;
		const backlink = body.findIndex(
			(t) =>
				t.kind === 'open' &&
				t.name === 'a' &&
				(t.attrs.get('name')?.toLowerCase() === '_' + id ||
					t.attrs.get('href')?.toLowerCase() === '#_' + id.replace(/\d+$/, 'ref$&')),
		);
		if (backlink >= 0) {
			const after = elementEnd(body, backlink);
			if (body[after - 1]?.kind !== 'close') continue;
			body.splice(backlink, after - backlink);
		}
		bodies.set(id, body);
	}
	return bodies;
}
