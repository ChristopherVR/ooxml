import type { LayoutParagraph } from './input';
import type { TextMeasurer } from './measure';
import type { ParagraphLayoutResult } from './paragraph-layout';
import type { LayoutFragment } from './result';
import type { TokenPosition } from './text-breaks';

interface ObjEntry {
	result: ParagraphLayoutResult;
	warnings: string[];
}

interface ParaObjCache {
	byWidth: Map<number, ObjEntry>;
	byToken?: Map<string, ObjEntry>;
	/** Layouts around wrapped objects, by width, start, position and the exclusions met. */
	byWrap?: Map<string, ObjEntry>;
}

interface IdEntry {
	paragraph: LayoutParagraph;
	signature?: string;
	result: ParagraphLayoutResult;
	warnings: string[];
}

interface CacheState {
	byObject: WeakMap<LayoutParagraph, ParaObjCache>;
	byId: Map<string, IdEntry>;
	readOnly: boolean;
	objectOnly: boolean;
}

export interface ParagraphCacheOptions {
	/** When true, results are treated as read-only so `copyLayout` is skipped. */
	readOnly?: boolean;
	/** When true, only cache by `LayoutParagraph` object identity (no id/signature fallback). */
	objectOnly?: boolean;
}

// Only explicit layout sessions (or single-call float convergence passes) opt in.
const sessions = new WeakMap<TextMeasurer, CacheState>();

export function hasParagraphCache(measurer: TextMeasurer): boolean {
	return sessions.has(measurer);
}

export function registerParagraphCache(
	measurer: TextMeasurer,
	options: ParagraphCacheOptions = {},
): void {
	sessions.set(measurer, {
		byObject: new WeakMap(),
		byId: new Map(),
		readOnly: Boolean(options.readOnly),
		objectOnly: Boolean(options.objectOnly),
	});
}

/**
 * `measurer`, or a wrapper caching each paragraph's layout per width by object identity, for
 * repeated layouts of the same blocks within one call (float passes, column balancing trials).
 */
export function withParagraphCache(measurer: TextMeasurer): TextMeasurer {
	if (hasParagraphCache(measurer)) return measurer;
	const wrapped: TextMeasurer = {
		...(measurer.handlesGlyphFallback ? { handlesGlyphFallback: true } : {}),
		widthOf: (text, font) => measurer.widthOf(text, font),
		lineHeightOf: (font) => measurer.lineHeightOf(font),
		...(measurer.ascentOf ? { ascentOf: measurer.ascentOf.bind(measurer) } : {}),
	};
	registerParagraphCache(wrapped, { readOnly: true, objectOnly: true });
	return wrapped;
}

function copyFragment(fragment: LayoutFragment): LayoutFragment {
	const copy = { ...fragment };
	// A font fallback is flat; an inline object can carry nested data. Both are rare, so copying
	// just them is far cheaper than cloning the whole paragraph whenever one appears.
	if (fragment.fontFallback) copy.fontFallback = { ...fragment.fontFallback };
	if (fragment.object) copy.object = structuredClone(fragment.object);
	return copy;
}

/** A copy whose lines, fragments, break sets, frame, inline objects and fallbacks may be changed. */
function copyLayout(result: ParagraphLayoutResult): ParagraphLayoutResult {
	const copy: ParagraphLayoutResult = {
		...result,
		lines: result.lines.map((line) => ({ ...line, fragments: line.fragments.map(copyFragment) })),
		pageBreakAfterLine: new Set(result.pageBreakAfterLine),
		columnBreakAfterLine: new Set(result.columnBreakAfterLine),
	};
	if (result.frame) copy.frame = structuredClone(result.frame);
	return copy;
}

function storeObjEntry(
	state: CacheState,
	paragraph: LayoutParagraph,
	contentWidthPx: number,
	tokenKey: string | undefined,
	entry: ObjEntry,
): void {
	let perPara = state.byObject.get(paragraph);
	if (!perPara) {
		perPara = { byWidth: new Map() };
		state.byObject.set(paragraph, perPara);
	}
	if (tokenKey === undefined) {
		perPara.byWidth.set(contentWidthPx, entry);
	} else {
		if (!perPara.byToken) perPara.byToken = new Map();
		perPara.byToken.set(tokenKey, entry);
	}
}

export function cachedParagraphLayout(
	measurer: TextMeasurer,
	paragraph: LayoutParagraph,
	contentWidthPx: number,
	startToken: TokenPosition,
	note: (message: string) => void,
	compute: (note: (message: string) => void) => ParagraphLayoutResult,
): ParagraphLayoutResult {
	const state = sessions.get(measurer);
	if (!state) return compute(note);

	const tokenKey =
		startToken === 0
			? undefined
			: typeof startToken === 'number'
				? `${contentWidthPx}:${startToken}`
				: `${contentWidthPx}:${startToken.index}:${startToken.offset}`;

	// Tier 1: O(1) lookup by LayoutParagraph object identity (zero JSON.stringify).
	const perPara = state.byObject.get(paragraph);
	const objHit =
		tokenKey === undefined ? perPara?.byWidth.get(contentWidthPx) : perPara?.byToken?.get(tokenKey);
	if (objHit) {
		for (let i = 0; i < objHit.warnings.length; i++) note(objHit.warnings[i]!);
		return state.readOnly ? objHit.result : copyLayout(objHit.result);
	}

	// Tier 2: fallback by paragraph id + width + startToken for newly constructed identical objects.
	let idKey: string | undefined;
	let signature: string | undefined;
	if (!state.objectOnly) {
		idKey =
			tokenKey === undefined
				? `${paragraph.id}\0${contentWidthPx}`
				: `${paragraph.id}\0${tokenKey}`;
		const idHit = state.byId.get(idKey);
		if (idHit) {
			if (idHit.signature === undefined) idHit.signature = JSON.stringify(idHit.paragraph);
			signature = JSON.stringify(paragraph);
			if (idHit.signature === signature) {
				storeObjEntry(state, paragraph, contentWidthPx, tokenKey, {
					result: idHit.result,
					warnings: idHit.warnings,
				});
				for (let i = 0; i < idHit.warnings.length; i++) note(idHit.warnings[i]!);
				return state.readOnly ? idHit.result : copyLayout(idHit.result);
			}
		}
	}

	const warnings: string[] = [];
	const result = compute((warning) => {
		warnings.push(warning);
		note(warning);
	});
	const stored = state.readOnly ? result : copyLayout(result);
	const entry: ObjEntry = { result: stored, warnings };
	storeObjEntry(state, paragraph, contentWidthPx, tokenKey, entry);

	if (!state.objectOnly && idKey !== undefined) {
		if (!state.byId.has(idKey) && state.byId.size >= 4000) {
			state.byId.delete(state.byId.keys().next().value!);
		}
		state.byId.set(idKey, {
			paragraph,
			...(signature !== undefined ? { signature } : {}),
			result: stored,
			warnings,
		});
	}
	return result;
}

/**
 * A paragraph laid out around wrapped objects, cached by `key` (which must hold everything but the
 * paragraph that the layout depends on). Column balancing trials repeat the same layouts.
 */
export function cachedWrappedLayout(
	measurer: TextMeasurer,
	paragraph: LayoutParagraph,
	key: () => string,
	note: (message: string) => void,
	compute: (note: (message: string) => void) => ParagraphLayoutResult,
): ParagraphLayoutResult {
	const state = sessions.get(measurer);
	if (!state) return compute(note);
	let perPara = state.byObject.get(paragraph);
	if (!perPara) {
		perPara = { byWidth: new Map() };
		state.byObject.set(paragraph, perPara);
	}
	perPara.byWrap ??= new Map();
	const wrapKey = key();
	const hit = perPara.byWrap.get(wrapKey);
	if (hit) {
		for (const warning of hit.warnings) note(warning);
		return state.readOnly ? hit.result : copyLayout(hit.result);
	}
	const warnings: string[] = [];
	const result = compute((warning) => {
		warnings.push(warning);
		note(warning);
	});
	perPara.byWrap.set(wrapKey, { result: state.readOnly ? result : copyLayout(result), warnings });
	return result;
}
