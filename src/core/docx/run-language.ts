import type { TextRun } from './model';
import { resolveRunFormatting, type RunFormattingContext } from './run-formatting';
import type { RunFormatting, RunStyleCatalog } from './run-style-model';
import { cachedResolver, chainResolver, defaultStyleId } from './style-inheritance';

type ScriptLanguage = 'eastAsiaLanguage' | 'bidiLanguage';
type Resolver = (id: string | undefined) => { language?: string } | undefined;

const languageResolvers: Record<ScriptLanguage, WeakMap<object, Resolver>> = {
	eastAsiaLanguage: new WeakMap(),
	bidiLanguage: new WeakMap(),
};

/** A script language of a run through the style hierarchy (see `resolveEastAsiaLanguage`). */
function resolveScriptLanguage(
	key: ScriptLanguage,
	run: TextRun,
	context: RunFormattingContext,
): string | undefined {
	if (run[key] !== undefined) return run[key];
	const catalog = context.runCatalog;
	if (!catalog) return undefined;
	// The nearest style of the chain that names a language.
	const resolve = cachedResolver(languageResolvers[key], catalog.styles, () =>
		chainResolver<RunStyleCatalog['styles'][string], { language?: string }>(
			catalog.styles,
			(style) => (style[key] === undefined ? undefined : { language: style[key] }),
			(_resolved, nearer) => nearer,
			{},
		),
	);
	const chainLanguage = (styleId: string | undefined) => resolve(styleId || undefined)?.language;
	const paragraphStyle =
		context.paragraphStyleId ||
		(context.paragraphCatalog ? defaultStyleId(context.paragraphCatalog.styles) : undefined);
	return (
		chainLanguage(run.style) ??
		chainLanguage(paragraphStyle) ??
		(key === 'eastAsiaLanguage'
			? catalog.docDefaultsEastAsiaLanguage
			: catalog.docDefaultsBidiLanguage)
	);
}

/**
 * The East Asian language of a run (`w:lang/@w:eastAsia`) through the style hierarchy: direct,
 * then the character style chain, the paragraph style chain and the document defaults. Like the
 * rest of run formatting this is a display projection; nothing is flattened into the run.
 */
export const resolveEastAsiaLanguage = (
	run: TextRun,
	context: RunFormattingContext = {},
): string | undefined => resolveScriptLanguage('eastAsiaLanguage', run, context);

/** The complex-script language of a run (`w:lang/@w:bidi`), resolved as the East Asian one. */
export const resolveBidiLanguage = (
	run: TextRun,
	context: RunFormattingContext = {},
): string | undefined => resolveScriptLanguage('bidiLanguage', run, context);

/**
 * The language whose names and formats a field result in `run` takes, as Word 16 shows DATE,
 * TIME and the `\@` pictures of the other date fields: a run marked as complex script
 * (`w:rtl` or `w:cs`) takes its `w:lang/@w:bidi` language, Arabic (Saudi Arabia) when none is
 * named; any other run its `w:lang/@w:val`, styles and defaults included. Word 16 does not use
 * the `w:eastAsia` language here, not even with `w:hint="eastAsia"` or East Asian text in the
 * picture (measured with Japanese, Chinese and Korean). `formatting` is the run's resolved
 * formatting when the caller has it.
 */
export function fieldResultLanguage(
	run: TextRun,
	context: RunFormattingContext = {},
	formatting: RunFormatting = resolveRunFormatting(run, context),
): string | undefined {
	if (run.rtl || formatting.forceComplexScript) return resolveBidiLanguage(run, context) ?? 'ar-SA';
	return formatting.language;
}
