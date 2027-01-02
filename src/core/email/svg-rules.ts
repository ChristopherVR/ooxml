// Whether the style sheet of a mail body has rules that are not applied and may change how a part of
// a drawing looks. A mask drawn without them could hide text, so it is then left out. Loaded with
// the masks and patterns (`svg-servers`). The reader of style sheets is handed to it: importing it
// would split what every reader of mail loads.

import { readNestedStyleRules } from '../text/css-nested-rules';

/** What reads style sheets, from `text/css-rules` and `html-style`. */
export type StyleReader = Pick<
	typeof import('../text/css-rules'),
	'parseDeclarations' | 'readStyleRules' | 'styleSheets'
> &
	Pick<typeof import('./html-style'), 'simpleSelector'>;

/** As many as are applied (`MAX_CSS_RULES`). */
const MAX_RULES = 2000;

/** Properties that only drawings have. */
const PAINTS = /^(?:fill|stroke|stop-|mask|clip-)/;
/** Properties that hide, move or colour a part of a drawing, and any other element. */
const SHOWS = /^(?:color|display|visibility|opacity|transform|filter|overflow)$/;
const DRAWN =
	/^(?:svg|g|use|symbol|mask|pattern|rect|circle|ellipse|line|polyline|polygon|path|text|tspan|image)$/i;

/** Whether a selector that is not simple can match a part of a drawing in a printed message. */
function reachesDrawings(selector: string): boolean {
	if (selector.includes('[')) return true;
	if (/:(?:hover|active|focus)/i.test(selector)) return false;
	const tag = /^[a-z][\w-]*/i.exec(selector.split(/[\s>+~]+/).at(-1) ?? '')?.[0];
	return !tag || DRAWN.test(tag);
}

/** Whether a rule may change how a part of a drawing looks, by those of its selectors that `counts`. */
function repaints(
	{ selector, declarations }: { selector: string; declarations: ReadonlyMap<string, string> },
	counts: (selector: string) => boolean = () => true,
): boolean {
	// The names are read once, however many selectors they are for.
	const names = [...declarations.keys()];
	const paints = names.some((name) => PAINTS.test(name));
	if (!paints && !names.some((name) => SHOWS.test(name))) return false;
	return selector
		.split(',')
		.map((text) => text.trim())
		.some((text) => counts(text) && (paints || reachesDrawings(text)));
}

/** A media query for what paper is not. */
const OFF_PAPER =
	/^(?:(?:only )?(?:screen|speech|tv|tty|handheld|projection|aural|braille|embossed)|not print)\b/i;

/** Whether a printed message never uses the rules in this block; the steps of an animation are none. */
const neverPrinted = (condition: string): boolean =>
	/^@(?:-\w+-)?keyframes\b/i.test(condition) ||
	(/^@media /i.test(condition) &&
		condition
			.slice('@media '.length)
			.split(',')
			.every((query) => OFF_PAPER.test(query.trim())));

/** Whether a rule of the `<style>` blocks of `html` that is not applied may repaint a drawing. */
export function skippedRulesRepaint(html: string, styles: StyleReader): boolean {
	const rules = styles.readStyleRules(html, MAX_RULES);
	const nested = readNestedStyleRules(
		styles.styleSheets(html),
		MAX_RULES,
		styles.parseDeclarations,
	);
	return (
		// Rules past the bound are not read.
		rules.length >= MAX_RULES ||
		nested.length >= MAX_RULES ||
		nested.some((rule) => !rule.conditions.some(neverPrinted) && repaints(rule)) ||
		rules.some(
			(rule) =>
				!rule.selector.startsWith('@') && repaints(rule, (text) => !styles.simpleSelector(text)),
		)
	);
}
