// Canonical modern DOCX implementation; legacy CFB codecs live in ole2.
// Resolves w:hyperlink targets (relationship-based external links, or w:anchor internal links)
// simple, non-field-code HYPERLINK fields (w:fldSimple), and the target of a field that links.
import type { HyperlinkInfo } from './model';
import type { Relationship } from './package-parts';
import { getR, getW, type XmlElement } from './xml';
import { hyperlinkPolicy } from '../opc/safe-href';
import { fieldTokens } from './field-instruction';

/** Schemes Word follows on Ctrl+click beyond the shared http, https and mailto set. */
export const WORD_EXTRA_LINK_SCHEMES: readonly string[] = ['tel', 'ftp'];

/**
 * True for an external link target the editor may write and follow on a user gesture (http,
 * https, mailto, tel and ftp), after the shared policy rejects script and disguised schemes.
 */
export function isWordNavigableHref(href: unknown): href is string {
	return (
		typeof href === 'string' &&
		hyperlinkPolicy(href, { additionalOpenSchemes: WORD_EXTRA_LINK_SCHEMES }).open
	);
}

/** Resolves a `w:hyperlink` element's target using the document's relationship map. */
export function resolveHyperlink(
	element: XmlElement,
	rels: ReadonlyMap<string, Relationship>,
): HyperlinkInfo {
	const info: HyperlinkInfo = {};
	const relId = getR(element, 'id');
	if (relId) {
		const rel = rels.get(relId);
		if (rel && rel.mode === 'External') info.href = rel.target;
		else info.relationshipId = relId;
	}
	const anchor = getW(element, 'anchor');
	if (anchor) info.anchor = anchor;
	const tooltip = getW(element, 'tooltip');
	if (tooltip) info.tooltip = tooltip;
	return info;
}

/** Parses a literal `HYPERLINK "target"` (optionally `\l anchor`) instruction from `w:fldSimple/@w:instr`. */
export function parseSimpleHyperlinkField(instr: string): HyperlinkInfo | undefined {
	const match = /^\s*HYPERLINK\s+"([^"]*)"(?:\s+\\l\s+"([^"]*)")?/i.exec(instr);
	if (!match) return undefined;
	const [, target, anchor] = match;
	if (anchor) return { anchor };
	if (target) return { href: target };
	return undefined;
}

/**
 * Where a field's result links to, as Word follows it: a HYPERLINK field (ECMA-376 Part 1,
 * 17.16.5.25) goes to its target and `\l` location, with `\o` as its ScreenTip; a REF, PAGEREF or
 * NOTEREF field with `\h` goes to its bookmark. Undefined for any other field. The target is not
 * checked here: callers apply `isWordNavigableHref` before following it.
 */
export function fieldHyperlink(instr: string): HyperlinkInfo | undefined {
	const tokens = fieldTokens(instr);
	const kind = tokens[0]?.kind === 'text' ? tokens[0].value.toUpperCase() : '';
	if (kind === 'HYPERLINK') {
		const info: HyperlinkInfo = {};
		for (let index = 1; index < tokens.length; index++) {
			const token = tokens[index]!;
			if (token.kind === 'text') {
				info.href ??= token.value;
				continue;
			}
			// \l location, \o ScreenTip and \t target frame take an argument; \m and \n do not.
			if (!['l', 'o', 't'].includes(token.value)) continue;
			const next = tokens[index + 1];
			if (next?.kind !== 'text') continue;
			index++;
			if (token.value === 'l') info.anchor = next.value;
			else if (token.value === 'o') info.tooltip = next.value;
		}
		if (!info.href) delete info.href;
		return info.href !== undefined || info.anchor !== undefined ? info : undefined;
	}
	if (kind !== 'REF' && kind !== 'PAGEREF' && kind !== 'NOTEREF') return undefined;
	const bookmark = tokens[1];
	const linked = tokens.some((token) => token.kind === 'switch' && token.value === 'h');
	return linked && bookmark?.kind === 'text' && bookmark.value
		? { anchor: bookmark.value }
		: undefined;
}
